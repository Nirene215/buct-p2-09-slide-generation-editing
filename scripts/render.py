"""Offline Office export and independent checks of the resulting PDF and PNGs."""
import hashlib
import math
import os
import posixpath
import re
import shutil
import struct
import subprocess
import tempfile
import time
import unicodedata
from collections import Counter
from importlib.util import find_spec
from pathlib import Path
from xml.etree import ElementTree as ET
from zipfile import ZipFile


class RenderError(Exception):
    """Only emit internally constructed diagnostics, never raw process output."""


def _diagnosis(exc):
    if isinstance(exc, RenderError):
        return str(exc)
    if isinstance(exc, subprocess.TimeoutExpired):
        return "timeout"
    if isinstance(exc, OSError) and exc.errno:
        return f"{type(exc).__name__} (errno {exc.errno})"
    return type(exc).__name__


def _discover():
    tools = {}
    for name in ("soffice", "libreoffice", "pdfinfo", "pdffonts", "pdftotext",
                 "pdftoppm", "pdftocairo", "fc-list"):
        exe = shutil.which(name)
        if exe:
            tools[name] = str(Path(exe).absolute())
    if os.name == "nt":
        candidates = [Path(os.environ[k])/"LibreOffice/program/soffice.exe"
                      for k in ("ProgramFiles", "ProgramFiles(x86)") if k in os.environ]
    else:
        candidates = [Path(p) for p in (
            "/usr/lib/libreoffice/program/soffice", "/usr/local/bin/soffice",
            "/usr/bin/soffice", "/usr/bin/libreoffice", "/snap/bin/libreoffice",
            "/Applications/LibreOffice.app/Contents/MacOS/soffice")]
        candidates.extend(sorted(Path("/opt").glob("libreoffice*/program/soffice")))
    for path in candidates:
        if path.is_file() and os.access(path, os.X_OK):
            name = path.stem
            tools.setdefault(name, str(path))
    for name in ("fitz", "pypdf", "pypdfium2", "PIL"):
        if find_spec(name):
            tools[{"fitz": "PyMuPDF", "PIL": "Pillow"}.get(name, name)] = True
    return tools


def _run(tools, key, args, cwd, seconds=20):
    proc = subprocess.run([tools[key], *args], cwd=cwd, stdout=subprocess.PIPE,
                          stderr=subprocess.DEVNULL, timeout=seconds,
                          env={**os.environ, "LC_MESSAGES": "C"})
    if proc.returncode:
        raise RenderError(f"{key} exit {proc.returncode}")
    return proc.stdout.decode("utf-8", "replace")


def _convert(tools, pptx, base, report):
    tried = set()
    deadline = time.monotonic() + 100
    for key in ("soffice", "libreoffice"):
        if key not in tools or Path(tools[key]).resolve() in tried:
            continue
        tried.add(Path(tools[key]).resolve())
        work = base/key
        work.mkdir()
        try:
            # Isolate both the Office process and export path from prior attempts.
            _run(tools, key, ["-env:UserInstallation=" + (work/"profile").as_uri(),
                             "--headless", "--norestore", "--nodefault", "--nofirststartwizard",
                             "--convert-to", "pdf:impress_pdf_Export", "--outdir", str(work),
                             str(pptx)], work, max(1, deadline-time.monotonic()))
            source = work / (pptx.stem + ".pdf")
            if not source.is_file() or source.stat().st_size == 0:
                raise RenderError("empty or absent output")
            report["renderer"] = key
            return source
        except Exception as exc:
            report["warnings"].append(f"{key} export: {_diagnosis(exc)}")
        if time.monotonic() >= deadline:
            break
    reason = "Office export failed" if tried else "No LibreOffice executable found"
    raise RenderError(reason + ". Use --pdf with a real export of this revision if available.")


def _export(pptx, out, pdf, tools, report):
    if any((out/n).exists() or (out/n).is_symlink() for n in ("preview.pdf", "pages")):
        raise RenderError("Use a fresh directory: preview.pdf or pages already exists")
    out.mkdir(parents=True, exist_ok=True)
    with tempfile.TemporaryDirectory(dir=out) as tmp:
        if pdf is None:
            source = _convert(tools, pptx, Path(tmp), report)
        else:
            report["renderer"] = "external PDF"
            report["warnings"].append("Confirm external PDF was exported from this exact deck revision.")
            source = Path(pdf)
            if not source.is_file():
                raise RenderError("External PDF missing")
        data = source.read_bytes()
        if b"%PDF-" not in data[:1024] or b"%%EOF" not in data[-1024:]:
            raise RenderError("PDF missing header or EOF")
        with (out/"preview.pdf").open("xb") as f:
            f.write(data)
        report.update(pdf="preview.pdf", pdf_sha256=hashlib.sha256(data).hexdigest())


_HAN = re.compile(r"[\u3400-\u9fff\uf900-\ufaff\U00020000-\U0002ffff]")


def _inspect_deck(pptx, expected, tools, report):
    if not pptx.is_file():
        raise RenderError("Editable source missing")
    report["deck_sha256"] = hashlib.sha256(pptx.read_bytes()).hexdigest()
    check = report["font_check"]
    check["han_text"] = any(_HAN.search(s) for lines in expected for s in lines)
    with ZipFile(pptx) as z:
        root = ET.fromstring(z.read("ppt/presentation.xml"))
        size = root.find("{*}sldSz")
        if size is not None:
            report["slide_size_emu"] = [int(size.get(k)) for k in ("cx", "cy")]
        slide_ids = root.findall("{*}sldIdLst/{*}sldId")
        if len(slide_ids) != len(expected):
            report["issues"].append("PPTX slide count differs from the expected page list")
        links = {n.get("Id"): posixpath.normpath(posixpath.join("ppt", n.get("Target"))).lstrip("/")
                 for n in ET.fromstring(z.read("ppt/_rels/presentation.xml.rels"))}
        # Theme files may list many unused scripts. Compare direct run fonts only.
        names = set()
        report["slide_pictures"] = []
        for slide in slide_ids:
            rid = next(v for k,v in slide.attrib.items() if k.endswith("}id"))
            content = ET.fromstring(z.read(links[rid]))
            report["slide_pictures"].append(len(content.findall(".//{*}pic/{*}blipFill/{*}blip")))
            for run in content.iterfind(".//{*}r"):
                text = run.findtext("{*}t") or ""
                for tag, used in (("ea", _HAN.search(text)), ("latin", re.search("[a-zA-Z]", text))):
                    node = run.find("{*}rPr/{*}" + tag)
                    if used and node is not None:
                        names.add(node.get("typeface", ""))
        check["explicit_fonts"] = sorted(n for n in names if n and not n.startswith("+"))
    if check["han_text"] and "fc-list" in tools and os.name != "nt":
        try:
            families = _run(tools, "fc-list", [":lang=zh", "family"], pptx.parent, 5)
            check["host_zh_fonts_found"] = bool(families.strip())
            if not check["host_zh_fonts_found"]:
                report["warnings"].append("No zh fonts reported by fontconfig on this host; verify Han glyphs.")
        except Exception as exc:
            report["warnings"].append("Font inventory unavailable: " + _diagnosis(exc))


def _fonts(names):
    return sorted({re.sub(r"^[A-Z]{6}\+", "", n.lstrip("/")) for n in names if n})


def _font_risk(report):
    check = report["font_check"]
    if report["unembedded_fonts"]:
        report["warnings"].append("PDF has unembedded fonts; check substitution on the target display.")
    if report["fonts"] is None:
        report["warnings"].append("PDF font names unavailable; font substitution cannot be assessed.")
        return

    def norm(s):
        return re.sub(r"[\W_]", "", s.casefold())

    actual = [norm(f) for f in report["fonts"]]
    unmatched = [f for f in check["explicit_fonts"] if not any(norm(f) in name for name in actual)]
    check["explicit_fonts_not_seen"] = unmatched
    if unmatched:
        report["warnings"].append("Some run font names differ from PDF names. Check aliases and substitutions.")
    if check["han_text"] and not actual:
        report["warnings"].append("Han text expected without identifiable PDF fonts. Inspect glyphs.")


def _clean(value):
    # Preserve scientific distinctions, e.g. signs, superscripts and Greek case.
    return re.sub(r"[\u00ad\u200b\ufeff]", "", unicodedata.normalize("NFC", value))


def _missing(text, expected):
    positions = [i for i, c in enumerate(text) if not c.isspace()]
    compact = "".join(text[i] for i in positions)
    missing = []
    for fragment, count in Counter(expected).items():
        key = "".join(_clean(fragment).split())
        if not key:
            continue
        for m in re.finditer(re.escape(key), compact):
            start, end = positions[m.start()], positions[m.end()-1] + 1
            if key[0].isdigit() and re.search(r"(?:[+\-−\d]|\d[.,])$", text[max(0,start-2):start]):
                continue
            if key[-1].isdigit() and re.match(r"[.,]?\d", text[end:end+2]):
                continue
            count -= 1
            if not count:
                break
        missing.extend([fragment] * count)
    return missing


def _poppler_info(out, tools, report):
    for tool in ("pdfinfo", "pdffonts"):
        if tool not in tools:
            continue
        try:
            data = _run(tools, tool, ["preview.pdf"], out)
            if tool == "pdfinfo":
                match = re.search(r"^Pages:\s+(\d+)", data, re.M)
                if match:
                    report["actual_pages"] = int(match[1])
            else:
                lines = data.splitlines()
                width = len(lines[1].split()[0])
                pairs = [(line[:width].strip(), line[width:].split()[-5]) for line in lines[2:]
                         if len(line[width:].split()) >= 5]
                report.update(fonts=_fonts(k for k, _ in pairs),
                              unembedded_fonts=_fonts(k for k, v in pairs if v == "no"))
        except Exception as exc:
            report["warnings"].append(f"{tool}: {_diagnosis(exc)}")


def _extract(out, tools, report, tool):
    path = out/"preview.pdf"
    if tool == "pdftotext":
        data = _run(tools, tool, ["-raw", "-enc", "UTF-8", "preview.pdf", "-"], out)
        pages = data.split("\f")
        if not pages[-1].strip():
            pages.pop()
        return pages
    if tool == "PyMuPDF":
        import fitz
        with fitz.open(str(path)) as doc:
            if report["fonts"] is None:
                report["fonts"] = _fonts(f[3] for p in doc for f in p.get_fonts())
            return [p.get_text() for p in doc]
    if tool == "pypdf":
        from pypdf import PdfReader
        reader = PdfReader(path)
        if report["fonts"] is None:
            names = []
            for p in reader.pages:
                resources = p.get("/Resources")
                fonts = resources.get_object().get("/Font") if resources else None
                if fonts:
                    names.extend(f.get_object().get("/BaseFont") for f in fonts.get_object().values())
            report["fonts"] = _fonts(names)
        return [p.extract_text() or "" for p in reader.pages]
    import pypdfium2
    result = []
    with pypdfium2.PdfDocument(path) as doc:
        for page in doc:
            text = page.get_textpage()
            result.append(text.get_text_bounded())
            text.close()
            page.close()
    return result


def _read_pdf(out, tools, expected, report):
    _poppler_info(out, tools, report)
    best, minimum = [], None
    for key in ("pdftotext", "PyMuPDF", "pypdf", "pypdfium2"):
        if key not in tools:
            continue
        try:
            texts = [_clean(s) for s in _extract(out, tools, report, key)]
            if not texts or report["actual_pages"] not in (None, len(texts)):
                report["warnings"].append(f"{key}: extraction page count inconsistent")
                continue
            defects = sum(len(_missing(s, lines)) + int("\ufffd" in s)
                          for s, lines in zip(texts, expected))
            report["extraction_checks"][key] = defects
            # Keep one coherent extraction, never stitch a text match from different engines.
            if minimum is None or defects < minimum:
                best, minimum = texts, defects
                report.update(text_tool=key, actual_pages=len(texts))
            if not defects:
                break
        except Exception as exc:
            report["warnings"].append(f"{key} text: {_diagnosis(exc)}")
    if not best:
        report["issues"].append("PDF text could not be checked")
    elif len(set(report["extraction_checks"].values())) > 1:
        report["warnings"].append("Text readers disagree. Check the affected slides visually.")
    return best


def _raster(out, target, tools, key):
    if key in ("pdftoppm", "pdftocairo"):
        prefix = target.relative_to(out).as_posix()+"/p"
        _run(tools, key, ["-scale-to", "1600", "-png", "preview.pdf", prefix], out, 75)
    elif key == "PyMuPDF":
        import fitz
        with fitz.open(str(out/"preview.pdf")) as doc:
            for i, page in enumerate(doc, 1):
                scale = 1600 / max(page.rect.width, page.rect.height)
                page.get_pixmap(matrix=fitz.Matrix(scale, scale)).save(str(target/f"p-{i}.png"))
    else:
        import pypdfium2
        with pypdfium2.PdfDocument(out/"preview.pdf") as doc:
            for i, page in enumerate(doc, 1):
                bitmap = page.render(scale=1600/max(page.get_size()))
                bitmap.to_pil().save(target/f"p-{i}.png")
                bitmap.close()
                page.close()


def _png_info(path, tools):
    data = path.read_bytes()
    if len(data) < 45 or not data.startswith(b"\x89PNG\r\n\x1a\n") or data[-8:-4] != b"IEND":
        raise RenderError("incomplete PNG")
    px = list(struct.unpack(">II", data[16:24]))
    if min(px) <= 0 or max(px) > 2000:
        raise RenderError("unexpected raster dimensions")
    flat = None
    if "Pillow" in tools:
        from PIL import Image
        with Image.open(path) as image:
            flat = all(lo == hi for lo, hi in image.convert("RGB").getextrema())
    return dict(px=px, png_sha256=hashlib.sha256(data).hexdigest(), uniform_pixels=flat)


def _geometry(out, tools, key):
    path = out/"preview.pdf"
    if key == "PyMuPDF":
        import fitz
        with fitz.open(str(path)) as doc:
            for page in doc:
                yield tuple(page.rect), [v[:4] for v in page.get_text("words")], len(page.get_image_info())
    elif key == "pypdfium2":
        import pypdfium2 as pdfium
        with pdfium.PdfDocument(path) as doc:
            for page in doc:
                text = page.get_textpage()
                rects = [text.get_rect(i) for i in range(text.count_rects())]
                images = sum(1 for obj in page.get_objects(filter=[pdfium.raw.FPDF_PAGEOBJ_IMAGE]))
                yield page.get_bbox(), rects, images
                text.close()
                page.close()
    else:
        data = _run(tools, "pdftotext", ["-bbox", "-enc", "UTF-8", "preview.pdf", "-"], out)
        for page in ET.fromstring(data).iterfind(".//{*}page"):
            boxes = [tuple(float(word.get(k)) for k in ("xMin", "yMin", "xMax", "yMax"))
                     for word in page.findall(".//{*}word")]
            yield (0, 0, float(page.get("width")), float(page.get("height"))), boxes, None


def _box_risks(bounds, rects):
    left, top, right, bottom = bounds
    spans = sorted((x,y,a,b) for x,y,a,b in rects if a>x and b>y and
                   all(math.isfinite(n) for n in (x,y,a,b)))
    outside = sum(x < left-1 or y < top-1 or a > right+1 or b > bottom+1 for x,y,a,b in spans)
    overlaps = 0
    # Bound comparisons on atypically dense pages. This is a review cue only.
    for i, (x,y,a,b) in enumerate(spans):
        for u,v,c,d in spans[i+1:i+65]:
            if u >= a:
                break
            shared = (min(a,c)-u) * max(0, min(b,d)-max(y,v))
            if shared > .60 * min((a-x)*(b-y), (c-u)*(d-v)):
                overlaps += 1
    return dict(text_rectangles=len(spans), outside_page=outside, possible_overlaps=overlaps)


def _geometry_check(out, tools, report):
    for key in ("PyMuPDF", "pypdfium2", "pdftotext"):
        if key not in tools:
            continue
        try:
            readings = [(_box_risks(box, rects), images) for box, rects, images in _geometry(out, tools, key)]
            if not readings:
                continue
            report["geometry_tool"] = key
            for page, (metrics, images) in zip(report["pages"], readings):
                num = page["page"]
                page.update(geometry=metrics, pdf_images=images)
                if metrics["outside_page"] or metrics["possible_overlaps"]:
                    report["warnings"].append(f"Page {num}: inspect PDF text bounds and possible overlap.")
                if images == 0 and num <= len(report["slide_pictures"]) and report["slide_pictures"][num-1]:
                    report["warnings"].append(f"Page {num}: verify source pictures, no PDF raster image detected.")
            return
        except Exception as exc:
            report["warnings"].append(f"{key} PDF bounds: {_diagnosis(exc)}")
    report["warnings"].append("PDF text bounds unavailable. Inspect overlap and clipping in the previews.")


def _rasterize(out, tools, report):
    count = report["actual_pages"] or report["expected_pages"]
    target = set(range(1, count+1))
    best = {}
    (out/"pages").mkdir()
    with tempfile.TemporaryDirectory(dir=out) as tmp:
        for tool in ("pdftoppm", "pdftocairo", "PyMuPDF", "pypdfium2"):
            if tool not in tools or (tool == "pypdfium2" and "Pillow" not in tools):
                continue
            work = Path(tmp)/tool
            work.mkdir()
            try:
                _raster(out, work, tools, tool)
            except Exception as exc:
                report["warnings"].append(f"{tool} rasterization: {_diagnosis(exc)}")
            found = {}
            for path in sorted(work.glob("p-*.png")):
                try:
                    found[int(path.stem[2:])] = (path, _png_info(path, tools))
                except Exception as exc:
                    report["warnings"].append(f"{tool} image check: {_diagnosis(exc)}")
            if found and (found.keys() == target or len(found) > len(best)):
                best = found
                report["rasterizer"] = tool
            if best.keys() == target:
                break
            report["warnings"].append(f"{tool} produced {len(found)} complete PNG pages, expected {count}.")
        pngs = {}
        for i, (path, details) in sorted(best.items()):
            dest = out/"pages"/f"p-{i}.png"
            path.rename(dest)
            pngs[i] = dict(png=dest.relative_to(out).as_posix(), **details)
    return pngs


def _check_pages(pngs, expected, texts, report):
    issues = report["issues"]
    count = report["actual_pages"]
    if count is None:
        issues.append("PDF page count not independently checked")
    elif count != len(expected):
        issues.append(f"PDF has {count} pages, expected {len(expected)}")
    if not pngs:
        issues.append("No complete PNG pages")
    elif count is not None and len(pngs) != count:
        issues.append("PNG count differs from PDF page count")
    width, height = report.get("slide_size_emu", [0, 0])
    for i in range(1, max(count or 0, len(expected), max(pngs, default=0))+1):
        item = dict(page=i, png=None, px=None, missing_text=None, matched_fragments=None)
        lines = expected[i-1] if i <= len(expected) else []
        item["expected_fragments"] = len(lines)
        if i not in pngs:
            issues.append(f"Page {i}: PNG missing")
        else:
            item.update(pngs[i])
            w, h = item["px"]
            if width and height and abs((w/h)/(width/height)-1) > .01:
                issues.append(f"Page {i}: preview aspect ratio differs from PPTX")
            has_picture = i <= len(report["slide_pictures"]) and report["slide_pictures"][i-1]
            if item["uniform_pixels"] and (lines or has_picture):
                issues.append(f"Page {i}: blank raster despite expected text or image")
        if i <= len(texts):
            text = texts[i-1]
            if "\ufffd" in text:
                issues.append(f"Page {i}: replacement character in extracted PDF text")
            if i <= len(expected):
                missing = _missing(text, lines)
                item.update(missing_text=missing, matched_fragments=len(lines)-len(missing))
                if missing:
                    issues.append(f"Page {i}: {len(missing)} expected text fragments not matched in PDF")
        report["pages"].append(item)


def render_deck(pptx, out, expected, pdf=None):
    """Match expected visible fragments in playback order. Use a fresh directory.

    Optional pdf must be an actual export. A pass still requires visual review of
    labels, fonts, math, overlap, footer, figure crop and external PDF provenance.
    """
    started = time.monotonic()
    report = dict(status="failed", issues=[], warnings=[], pdf=None, pages=[],
                  expected_pages=len(expected), actual_pages=None, renderer=None,
                  fonts=None, unembedded_fonts=None, available_tools=[], extraction_checks={},
                  font_check={"explicit_fonts": [], "host_zh_fonts_found": None})
    try:
        tools = _discover()
        report["available_tools"] = sorted(tools)
        out, pptx = Path(out).resolve(), Path(pptx).resolve()
        _inspect_deck(pptx, expected, tools, report)
        _export(pptx, out, pdf, tools, report)
        texts = _read_pdf(out, tools, expected, report)
        pngs = _rasterize(out, tools, report)
        _check_pages(pngs, expected, texts, report)
        _font_risk(report)
        _geometry_check(out, tools, report)
    except Exception as exc:
        report["issues"].append(_diagnosis(exc))
    if report["pdf"]:
        report["status"] = "partial" if report["issues"] else "ok"
    report["elapsed_seconds"] = round(time.monotonic()-started, 3)
    return report
