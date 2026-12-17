"""Read real case inputs, locate source evidence and recover original images."""
import argparse
import hashlib
import io
import json
import math
import os
from pathlib import Path
import posixpath
import re
import shutil
import struct
import subprocess
import sys
from urllib.parse import unquote
from xml.etree import ElementTree as ET
from zipfile import ZipFile


TEXT = set("txt md markdown csv tsv json jsonl ndjson xml html htm rst tex bib yaml yml log dat".split())
IMAGES = set("png jpg jpeg gif bmp tif tiff svg webp emf wmf".split())
PNG = b"\x89PNG\r\n\x1a\n"


def digest(path):
    h = hashlib.sha256()
    with path.open("rb") as f:
        for chunk in iter(lambda: f.read(1024 * 1024), b""):
            h.update(chunk)
    return h.hexdigest()


def save_json(path, value):
    path.write_text(json.dumps(value, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")


def link(path):
    return path.is_symlink() or bool(getattr(path.lstat(), "st_file_attributes", 0) & 0x400)


def source(root, name):
    root = root.resolve(strict=True)
    if Path(name).anchor or ".." in Path(name).parts:
        raise ValueError("Expected a relative path inside the input directory")
    f = root / name
    if (not f.is_file() or root not in f.resolve().parents
            or any(link(p) for p in (f, *f.parents) if root in p.parents)):
        raise ValueError("Missing, linked or out-of-tree input: " + name)
    return f


def destination(root, out):
    if root.resolve() in out.resolve().parents or out.resolve() == root.resolve():
        raise ValueError("Write outside the input directory")
    if out.is_symlink():
        raise ValueError("Refusing symlink output")
    out.parent.mkdir(parents=True, exist_ok=True)


def run(argv):
    p = subprocess.run(argv, stdout=subprocess.PIPE, stderr=subprocess.PIPE, timeout=60)
    warning = p.stderr.decode("utf-8", "replace").strip()[:500]
    if p.returncode:
        raise ValueError(warning or f"{argv[0]} exited {p.returncode}")
    return p.stdout, warning


def pdf_units(path, record):
    failures = []
    if shutil.which("pdftotext"):
        try:
            data, warning = run(["pdftotext", "-layout", "-enc", "UTF-8", str(path), "-"])
            pages = data.decode("utf-8").replace("\r\n", "\n").split("\f")
            if pages and not pages[-1].strip():
                pages.pop()
            if not pages:
                raise ValueError("no pages returned")
            if warning:
                record["issues"].append("pdftotext: " + warning)
            return "pdftotext", pages
        except Exception as exc:
            failures.append(f"pdftotext: {exc}")
    for engine in ("fitz", "pypdf", "pypdfium2"):
        try:
            if engine == "fitz":
                import fitz
                with fitz.open(path) as doc:
                    return engine, [page.get_text("text", sort=True) for page in doc]
            if engine == "pypdf":
                import pypdf
                with path.open("rb") as stream:
                    return engine, [page.extract_text() or "" for page in pypdf.PdfReader(stream).pages]
            import pypdfium2 as pdfium
            with pdfium.PdfDocument(str(path)) as doc:
                return engine, [page.get_textpage().get_text_bounded() for page in doc]
        except Exception as exc:
            failures.append(f"{engine}: {exc}")
    raise RuntimeError("No PDF text engine succeeded. " + " | ".join(failures))


def tag(node):
    return node.tag.rsplit("}", 1)[-1]


def attr(node, local):
    return next((v for k, v in node.attrib.items() if k.endswith("}" + local)), None)


def content(node):
    pieces = []
    for element in node.iter():
        t = tag(element)
        if t == "t":
            pieces.append(element.text or "")
        elif t in ("tab", "br", "cr"):
            pieces.append("\t" if t == "tab" else "\n")
    return "".join(pieces)


def document(archive, name):
    # XML and relationship targets stay inside the archive. Never follow external links.
    blob = archive.read(name)
    if b"<!DOCTYPE" in blob:
        raise ValueError("Unexpected document type in OOXML")
    return ET.fromstring(blob)


def relationships(archive, part):
    folder, basename = posixpath.split(part)
    rel = posixpath.join(folder, "_rels", basename + ".rels")
    if rel not in archive.namelist():
        return {}
    return {
        x.get("Id"): posixpath.normpath(posixpath.join(folder, unquote(x.get("Target")))).lstrip("/")
        for x in document(archive, rel) if x.get("TargetMode", "").lower() != "external"
    }


def word(archive, rec):
    part = "word/document.xml"
    body = document(archive, part).find("{*}body")
    for item in body:
        if tag(item) == "p":
            add_block(rec, content(item), archive, part, item)
        elif tag(item) == "tbl":
            for row in item.findall("{*}tr"):
                text = "\t".join(" ".join(content(p) for p in c.findall(".//{*}p"))
                                 for c in row.findall("{*}tc"))
                add_block(rec, text, archive, part, row)
        elif tag(item) != "sectPr":
            add_block(rec, content(item), archive, part, item)


def add_block(rec, text, archive, part, item):
    key = "b" + str(len(rec["units"]) + 1)
    rec["units"][key] = text
    if any(tag(e) == "blip" for e in item.iter()):
        locate_media(rec, key, item, relationships(archive, part))


def locate_media(rec, key, item, rels):
    for e in item.iter():
        if tag(e) == "blip":
            image = rels.get(attr(e, "embed"))
            if image in rec["media"] and key not in rec["media"][image]:
                rec["media"][image].append(key)


def slides(archive, rec):
    part = "ppt/presentation.xml"
    rels = relationships(archive, part)
    for i, sid in enumerate(document(archive, part).findall("{*}sldIdLst/{*}sldId"), 1):
        slide = rels[attr(sid, "id")]
        node = document(archive, slide)
        links = relationships(archive, slide)
        rec["units"][f"s{i}"] = "\n".join(content(p) for p in node.findall(".//{*}p"))
        locate_media(rec, f"s{i}", node, links)
        for target in links.values():
            if target.startswith("ppt/notesSlides/"):
                root = document(archive, target)
                notes = []
                for shape in root.findall(".//{*}sp"):
                    ph = shape.find(".//{*}ph")
                    if ph is None or ph.get("type") == "body":
                        notes.extend(content(p) for p in shape.findall(".//{*}p"))
                rec["units"][f"n{i}"] = "\n".join(notes)


def workbook(archive, rec):
    part = "xl/workbook.xml"
    rels = relationships(archive, part)
    strings = []
    if "xl/sharedStrings.xml" in archive.namelist():
        strings = [content(s) for s in document(archive, "xl/sharedStrings.xml")]
    for sheet in document(archive, part).findall("{*}sheets/{*}sheet"):
        name, path = sheet.get("name"), rels[attr(sheet, "id")]
        root = document(archive, path)
        for n, row in enumerate(root.findall("{*}sheetData/{*}row"), 1):
            cells = []
            for cell in row.findall("{*}c"):
                t = cell.get("t")
                value = cell.findtext("{*}v", "")
                formula = cell.find("{*}f")
                if t == "s":
                    value = strings[int(value)]
                elif t == "inlineStr":
                    value = content(cell)
                if formula is not None:
                    value = f"[formula={formula.text or '?'}; cache={value or '?'}]"
                cells.append(cell.get("r", "?") + "=" + value)
            rec["units"][f"{name}!{row.get('r', n)}"] = "\t".join(cells)
        for target in relationships(archive, path).values():
            if target.startswith("xl/drawings/") and target.endswith(".xml"):
                locate_media(rec, name, document(archive, target), relationships(archive, target))


def media_parts(archive):
    return {name: [] for name in archive.namelist()
            if re.fullmatch(r"(word|xl|ppt)/media/[^/]+", name)
            and Path(name).suffix.lower()[1:] in IMAGES}


def json_units(value, out, key=""):
    """Index scalars by RFC 6901 pointer, retaining physical lines as well."""
    if isinstance(value, dict):
        for name, child in value.items():
            json_units(child, out, key+"/"+name.replace("~","~0").replace("/","~1"))
    elif isinstance(value, list):
        for i, child in enumerate(value):
            json_units(child, out, key+"/"+str(i))
    elif value is not None:
        out["#"+key] = str(value)


def extract(path, rec):
    kind, units, warnings = rec["kind"], rec["units"], rec["issues"]
    if kind == "pdf":
        rec["engine"], pages = pdf_units(path, rec)
        for i, text in enumerate(pages, 1):
            units[f"p{i}"] = text.rstrip()
            if not text.strip() or "\ufffd" in text:
                warnings.append(f"p{i}: empty or broken text layer. Inspect original page")
    elif kind in TEXT:
        data = path.read_bytes()
        enc = "utf-16" if data.startswith((b"\xff\xfe", b"\xfe\xff")) else "utf-8-sig"
        try:
            text = data.decode(enc)
        except UnicodeDecodeError:
            enc = "gb18030"
            text = data.decode(enc)
            warnings.append("Guessed gb18030. Check source encoding")
        rec["engine"] = enc
        for i, line in enumerate(io.StringIO(text, newline=None), 1):
            units[f"L{i}"] = line.rstrip("\n")
        if kind == "json":
            json_units(json.loads(text,parse_float=str), units)
    elif kind in ("pptx", "potx", "xlsx", "docx"):
        rec["engine"] = "OOXML"
        with ZipFile(path) as archive:
            rec["media"] = media_parts(archive)
            {"docx": word, "pptx": slides, "potx": slides, "xlsx": workbook}[kind](archive, rec)
            units.update((part, "") for part in rec["media"])
    elif kind in IMAGES:
        rec["engine"] = "visual"
        units["image"] = ""
        warnings.append("Inspect image directly. No numerical series inferred")
    else:
        warnings.append("No parser for this file type. Inspect the original")
    if not units and not warnings:
        warnings.append("No text units extracted")


def index_sources(root: Path, work: Path) -> dict:
    root, work = Path(root).resolve(strict=True), Path(work).resolve()
    if not root.is_dir():
        raise NotADirectoryError(root)
    for name in ("sources.json", "inventory.json"):
        destination(root, work / name)
    files, issues = {}, []
    for folder, dirs, names in os.walk(root, onerror=lambda exc: issues.append(str(exc))):
        base = Path(folder)
        keep = []
        for sub in sorted(dirs):
            p = base / sub
            if link(p) or root not in p.resolve().parents:
                issues.append(f"Skipped linked directory: {p.relative_to(root)}")
            else:
                keep.append(sub)
        dirs[:] = keep
        for name in sorted(names):
            key = (base / name).relative_to(root).as_posix()
            try:
                path = source(root, key)
                rec = {"sha256": digest(path), "size": path.stat().st_size,
                       "kind": path.suffix.lower()[1:], "units": {}, "issues": [], "engine": None}
            except (OSError, ValueError) as exc:
                issues.append(f"Skipped {key}: {exc}")
                continue
            files[key] = rec
            try:
                extract(path, rec)
            except Exception as exc:
                rec["issues"].append(f"Extraction incomplete: {type(exc).__name__}: {str(exc)[:800]}")
    result = {"files": files, "issues": issues}
    summary = {"files": {}, "issues": issues}
    for key, rec in files.items():
        units = {k: v for k, v in rec["units"].items() if k not in rec.get("media", {})}
        info = {k: v for k, v in rec.items() if k != "units"}
        info["count"] = len(units)
        info["first"] = next(iter(units), None)
        info["last"] = next(reversed(units), None)
        if rec["kind"] == "xlsx":
            info["sheets"] = sorted({k.rsplit("!", 1)[0] for k in units})
        summary["files"][key] = info
    save_json(work / "sources.json", result)
    save_json(work / "inventory.json", summary)
    return result


def dimensions(data):
    if not data.startswith(PNG) or len(data) < 32:
        raise ValueError("Expected PNG output")
    return struct.unpack(">II", data[16:24])


def pixels(box, size):
    w, h = size
    x, y, right, bottom = box
    return math.floor(x*w), math.floor(y*h), math.ceil(right*w), math.ceil(bottom*h)


def raster(path, page, box, dpi):
    failures = []
    if shutil.which("pdftoppm"):
        try:
            argv = ["pdftoppm", "-f", str(page), "-l", str(page), "-singlefile",
                    "-cropbox", "-r", str(dpi), "-png"]
            data, warning = run([*argv, str(path)])
            w, h = dimensions(data)
            x, y, r, b = pixels(box, (w, h))
            if (x, y, r, b) != (0, 0, w, h):
                data, warning2 = run([*argv, "-x", str(x), "-y", str(y), "-W", str(r-x),
                                      "-H", str(b-y), str(path)])
                if dimensions(data) != (r-x, b-y):
                    raise ValueError("Unexpected region dimensions")
                warning = warning or warning2
            return data, "pdftoppm", warning
        except Exception as exc:
            failures.append(str(exc))
    try:
        import fitz
        with fitz.open(path) as doc:
            p = doc[page - 1]
            bounds = p.rect
            clip = fitz.Rect(box[0]*bounds.width, box[1]*bounds.height,
                             box[2]*bounds.width, box[3]*bounds.height)
            pix = p.get_pixmap(matrix=fitz.Matrix(dpi/72, dpi/72), clip=clip)
            return pix.tobytes("png"), "fitz", ""
    except Exception as exc:
        failures.append(str(exc))
    try:
        import pypdfium2 as pdfium
        with pdfium.PdfDocument(str(path)) as doc:
            bmp = doc[page - 1].render(scale=dpi/72)
            image = bmp.to_pil()
            stream = io.BytesIO()
            image.crop(pixels(box, image.size)).save(stream, "PNG")
            return stream.getvalue(), "pypdfium2 + Pillow", ""
    except Exception as exc:
        failures.append(str(exc))
    raise ValueError("PDF rendering failed: " + " | ".join(failures))


def export_image(args):
    p = source(args.root, args.file)
    out = args.out
    sidecar = Path(str(out) + ".json")
    for dest in (out, sidecar):
        destination(args.root, dest)
        if dest.exists():
            raise ValueError("Choose a fresh output path: " + str(dest))
    info = {"file": p.relative_to(args.root.resolve()).as_posix(), "sha256": digest(p)}
    if args.command == "crop":
        x, y, r, b = args.box
        if not (0 <= x < r <= 1 and 0 <= y < b <= 1 and args.page >= 1 and args.dpi > 0):
            raise ValueError("Use positive page and dpi, normalized ordered box coordinates")
        if p.suffix.lower() != ".pdf" or out.suffix.lower() != ".png":
            raise ValueError("Expected PDF input and PNG output")
        data, engine, warning = raster(p, args.page, args.box, args.dpi)
        info.update(unit=f"p{args.page}", box=args.box, dpi=args.dpi,
                    engine=engine, warning=warning, size_px=dimensions(data))
    else:
        with ZipFile(p) as archive:
            if (args.part not in media_parts(archive)
                    or out.suffix.lower() != Path(args.part).suffix.lower()):
                raise ValueError("Use an indexed image part and the original extension")
            data = archive.read(args.part)
        info.update(unit=args.part, engine="OOXML")
    info["image_sha256"] = hashlib.sha256(data).hexdigest()
    out.write_bytes(data)
    save_json(sidecar, info)
    print(json.dumps(info, ensure_ascii=False))


def main():
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(encoding="utf-8")
    parser = argparse.ArgumentParser(description=__doc__)
    sub = parser.add_subparsers(dest="command", required=True)
    index = sub.add_parser("index")
    index.add_argument("root", type=Path)
    index.add_argument("work", type=Path)
    read = sub.add_parser("read")
    read.add_argument("work", type=Path)
    read.add_argument("file")
    read.add_argument("units", nargs="*")
    read.add_argument("--find", default="")
    read.add_argument("--max-chars", type=int, default=12000, help="0 for no limit")
    for command in ("crop", "media"):
        cmd = sub.add_parser(command)
        cmd.add_argument("root", type=Path)
        cmd.add_argument("file")
        if command == "crop":
            cmd.add_argument("page", type=int)
            cmd.add_argument("--box", type=float, nargs=4, default=[0, 0, 1, 1])
            cmd.add_argument("--dpi", type=int, default=180)
        else:
            cmd.add_argument("part")
        cmd.add_argument("out", type=Path)
    args = parser.parse_args()
    if args.command == "index":
        result = index_sources(args.root, args.work)
        print(len(result["files"]), "files indexed. Inspect", args.work / "inventory.json")
    elif args.command == "read":
        rec = json.loads((args.work / "sources.json").read_text("utf-8"))["files"][args.file]
        units = rec["units"]
        print(json.dumps(rec["issues"], ensure_ascii=False))
        left = args.max_chars
        for key in args.units or units:
            if args.find.casefold() not in units[key].casefold():
                continue
            line = f"[{key}] {units[key]}"
            if args.max_chars and len(line) > left:
                print(line[:max(0, left)])
                print(f"Truncated at {key}. Repeat with specific unit(s) or --max-chars 0")
                break
            print(line)
            left -= len(line) + 1
    else:
        export_image(args)


if __name__ == "__main__":
    try:
        main()
    except Exception as error:
        sys.exit(f"{type(error).__name__}: {error}")
