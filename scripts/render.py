"""Export the actual PPTX, inspect its PDF and rasterize each page. Offline."""
import hashlib
import os
import re
import shutil
import struct
import subprocess
import tempfile
import unicodedata
from collections import Counter
from pathlib import Path


def _run(cmd, cwd, seconds=40):
    proc = subprocess.run(cmd, cwd=cwd, stdout=subprocess.PIPE, stderr=subprocess.PIPE,
                          timeout=seconds, env={**os.environ, "LC_MESSAGES": "C"})
    if proc.returncode:
        raise RuntimeError(f"{Path(cmd[0]).name} exit {proc.returncode}: "
                           + proc.stderr.decode("utf-8", "replace")[-500:])
    return proc.stdout.decode("utf-8", "replace")


def _export(pptx, out, pdf, report):
    if not pptx.is_file():
        raise FileNotFoundError(pptx)
    if (out/"preview.pdf").exists() or (out/"pages").exists():
        raise FileExistsError("Use a new version directory: preview.pdf or pages already exists")
    out.mkdir(parents=True, exist_ok=True)
    with tempfile.TemporaryDirectory(dir=out) as tmp:
        base = Path(tmp)
        if pdf is None:
            office = shutil.which("soffice") or shutil.which("libreoffice")
            if not office:
                raise RuntimeError("LibreOffice missing: no PDF export performed")
            report["renderer"] = Path(office).name
            # Per-export profile avoids redirecting the job to an existing GUI session.
            log = _run([office, "-env:UserInstallation=" + (base/"profile").as_uri(),
                        "--headless", "--norestore", "--nodefault", "--nofirststartwizard",
                        "--convert-to", "pdf:impress_pdf_Export", "--outdir", str(base),
                        str(pptx)], base, 100)
            source = base / (pptx.stem + ".pdf")
            if not source.is_file():
                raise RuntimeError("Office produced no PDF. " + log[-500:])
        else:
            report["renderer"] = "external PDF (link to PPTX not independently verified)"
            source = Path(pdf)
        data = source.read_bytes()
        if b"%PDF-" not in data[:1024] or b"%%EOF" not in data[-1024:]:
            raise ValueError("PDF missing header or EOF")
        with (out/"preview.pdf").open("xb") as f:
            f.write(data)
        report.update(pdf="preview.pdf", pdf_sha256=hashlib.sha256(data).hexdigest())


def _fonts(names):
    return sorted({re.sub(r"^[A-Z]{6}\+", "", n.lstrip("/")) for n in names if n})


def _poppler(out, report):
    if shutil.which("pdfinfo"):
        s = _run(["pdfinfo", "preview.pdf"], out)
        m = re.search(r"^Pages:\s+(\d+)", s, re.M)
        if m:
            report["actual_pages"] = int(m[1])
    if shutil.which("pdffonts"):
        lines = _run(["pdffonts", "preview.pdf"], out).splitlines()
        # Name column may contain spaces. Use the dashed separator for its width.
        width = len(lines[1].split()[0])
        pairs = [(line[:width].strip(), line[width:].split()[-5]) for line in lines[2:]
                 if len(line[width:].split()) >= 5]
        report.update(fonts=_fonts(k for k, _ in pairs),
                      unembedded_fonts=_fonts(k for k, v in pairs if v == "no"))
    if shutil.which("pdftotext"):
        s = _run(["pdftotext", "-raw", "-enc", "UTF-8", "preview.pdf", "-"], out)
        pages = s.split("\f")
        if not pages[-1].strip():
            pages.pop()
        report["text_tool"] = "pdftotext"
        return pages


def _read_pdf(out, report):
    errors = []
    try:
        texts = _poppler(out, report)
        if texts and report["actual_pages"] in (None, len(texts)):
            report["actual_pages"] = len(texts)
            return texts
    except Exception as e:
        errors.append(str(e))
    try:
        import fitz
        with fitz.open(str(out/"preview.pdf")) as doc:
            report["actual_pages"] = len(doc)
            if report["fonts"] is None:
                report["fonts"] = _fonts(f[3] for p in doc for f in p.get_fonts())
            report["text_tool"] = "PyMuPDF"
            return [p.get_text() for p in doc]
    except Exception as e:
        errors.append(str(e))
    try:
        from pypdf import PdfReader
        reader = PdfReader(out/"preview.pdf")
        report["actual_pages"] = len(reader.pages)
        if report["fonts"] is None:
            names = []
            for p in reader.pages:
                resources = p.get("/Resources")
                fonts = resources.get_object().get("/Font") if resources else None
                if fonts:
                    names.extend(f.get_object().get("/BaseFont") for f in fonts.get_object().values())
            report["fonts"] = _fonts(names)
        report["text_tool"] = "pypdf"
        return [p.extract_text() or "" for p in reader.pages]
    except Exception as e:
        errors.append(str(e))
    report["issues"].append("PDF text inspection unavailable: " + " / ".join(errors))
    return []


def _rasterize(out, report):
    errors = []
    pages = out/"pages"
    pages.mkdir()
    if shutil.which("pdftoppm"):
        try:
            _run(["pdftoppm", "-scale-to", "1600", "-png", "preview.pdf", "pages/p"], out, 100)
            if any(pages.glob("p-*.png")):
                report["rasterizer"] = "pdftoppm"
                return
        except Exception as e:
            errors.append(str(e))
    try:
        import fitz
        with fitz.open(str(out/"preview.pdf")) as doc:
            for i, page in enumerate(doc, 1):
                scale = 1600 / max(page.rect.width, page.rect.height)
                page.get_pixmap(matrix=fitz.Matrix(scale, scale)).save(str(pages/f"fitz-{i}.png"))
        report["rasterizer"] = "PyMuPDF"
        return
    except Exception as e:
        errors.append(str(e))
    try:
        import pypdfium2
        with pypdfium2.PdfDocument(out/"preview.pdf") as doc:
            for i, page in enumerate(doc, 1):
                bitmap = page.render(scale=1600/max(page.get_size()))
                bitmap.to_pil().save(pages/f"ium-{i}.png")
                bitmap.close()
                page.close()
        report["rasterizer"] = "pypdfium2"
        return
    except Exception as e:
        errors.append(str(e))
    report["issues"].append("PNG export failed: " + " / ".join(errors))


def _clean(value):
    # Preserve scientific distinctions, e.g. minus signs, superscripts and Greek case.
    return re.sub(r"[\u00ad\u200b\ufeff]", "", unicodedata.normalize("NFC", value))


def _missing(text, expected):
    # Keep original offsets to tell a neighboring column from a decimal continuation.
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


def _check_pages(out, expected, texts, report):
    issues = report["issues"]
    pngs = {}
    for path in (out/"pages").glob("*-*.png"):
        with path.open("rb") as f:
            data = f.read(24)
            if len(data) == 24 and data.startswith(b"\x89PNG\r\n\x1a\n"):
                f.seek(-8, 2)
                if f.read(4) == b"IEND":
                    pngs[int(path.stem.split("-")[-1])] = (
                        path.relative_to(out).as_posix(), list(struct.unpack(">II", data[16:24])))
    count = report["actual_pages"]
    if count is None:
        issues.append("PDF page count not independently checked")
    elif count != len(expected):
        issues.append(f"PDF has {count} pages, expected {len(expected)}")
    if not pngs:
        issues.append("No complete PNG pages")
    for i in range(1, max(count or 0, len(expected), max(pngs, default=0))+1):
        png, px = pngs.get(i, (None, None))
        if png is None:
            issues.append(f"Page {i}: PNG missing")
        missing = None
        if i <= len(texts):
            text = _clean(texts[i-1])
            if "\ufffd" in text:
                issues.append(f"Page {i}: replacement character in extracted PDF text")
            if i <= len(expected):
                missing = _missing(text, expected[i-1])
                if missing:
                    issues.append(f"Page {i}: {len(missing)} expected text fragments not matched in PDF")
        report["pages"].append(dict(page=i, png=png, px=px, missing_text=missing))


def render_deck(pptx, out, expected, pdf=None):
    """expected is a list of visible text fragments per slide, in playback order.

    Use a fresh output directory for each run. Optional pdf is a real external
    export. Technical checks do not establish legibility, image fit or accuracy.
    """
    report = dict(status="failed", issues=[], pdf=None, pages=[], expected_pages=len(expected),
                  actual_pages=None, renderer=None, fonts=None, unembedded_fonts=None)
    out = Path(out).resolve()
    try:
        _export(Path(pptx).resolve(), out, pdf, report)
        texts = _read_pdf(out, report)
        _rasterize(out, report)
        _check_pages(out, expected, texts, report)
        if report["unembedded_fonts"]:
            report["issues"].append("PDF includes unembedded fonts; check substitutions")
    except Exception as e:
        report["issues"].append(f"{type(e).__name__}: {e}")
    if report["pdf"]:
        report["status"] = "partial" if report["issues"] else "ok"
    return report
