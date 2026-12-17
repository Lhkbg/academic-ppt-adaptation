#!/usr/bin/env python3
"""PDF / DOCX text extraction and PPTX->PDF->PNG rendering helpers."""
from __future__ import annotations

import re
import shutil
import tempfile
import uuid
import zlib
from contextlib import contextmanager
from pathlib import Path

from common import ensure_dir, find_pdf_tool, find_soffice, normalize_ws, now_iso, run_cmd, write_text

try:
    import fitz  # PyMuPDF, optional
except Exception:  # pragma: no cover
    fitz = None


@contextmanager
def _temp_in(base: Path):
    """Temporary directory next to the output (works under restrictive sandboxes)."""
    base = Path(base)
    base.mkdir(parents=True, exist_ok=True)
    d = base / f".render_tmp_{uuid.uuid4().hex[:8]}"
    d.mkdir(parents=True, exist_ok=True)
    try:
        yield d
    finally:
        shutil.rmtree(d, ignore_errors=True)


def pdf_tool_info() -> dict:
    return {"pymupdf": bool(fitz), "pdftotext": find_pdf_tool("pdftotext"), "pdftoppm": find_pdf_tool("pdftoppm")}


def _clean_pdf_pages(text: str) -> list[str]:
    pages = text.split("\f")
    if pages and not pages[-1].strip():
        pages = pages[:-1]
    return pages


def pdf_page_texts(pdf) -> list[str]:
    """Page texts, using PyMuPDF when present, else Poppler's pdftotext."""
    pdf = str(pdf)
    if fitz is not None:
        try:
            with fitz.open(pdf) as doc:
                return [page.get_text("text") for page in doc]
        except Exception:
            pass
    exe = find_pdf_tool("pdftotext")
    if not exe:
        raise RuntimeError("Neither PyMuPDF nor pdftotext is available for PDF text extraction")
    rec = run_cmd([exe, "-layout", "-enc", "UTF-8", pdf, "-"], timeout=180, max_output=50_000_000)
    if rec["returncode"] != 0:
        raise RuntimeError(f"pdftotext failed: {rec['stderr']}")
    pages = _clean_pdf_pages(rec["stdout"])
    return pages if pages else [""]


def pdf_page_count(pdf) -> int:
    pdf = str(pdf)
    if fitz is not None:
        try:
            with fitz.open(pdf) as doc:
                return doc.page_count
        except Exception:
            pass
    return len(pdf_page_texts(pdf))


def extract_pdf_pages(pdf) -> dict:
    """Return {'page_count', 'pages': [{page, width, height, text, blocks}], 'method'}."""
    pdf = str(pdf)
    if fitz is not None:
        try:
            pages = []
            with fitz.open(pdf) as doc:
                for i, page in enumerate(doc, 1):
                    rect = page.rect
                    blocks = []
                    for b in page.get_text("blocks"):
                        if len(b) >= 5 and b[6] == 0 and str(b[4]).strip():
                            blocks.append({"text": str(b[4]).strip(),
                                           "bbox": [round(float(b[0]), 2), round(float(b[1]), 2),
                                                    round(float(b[2]), 2), round(float(b[3]), 2)]})
                    pages.append({"page": i, "width": round(float(rect.width), 2),
                                  "height": round(float(rect.height), 2),
                                  "text": page.get_text("text"), "blocks": blocks})
            return {"page_count": len(pages), "pages": pages, "method": "pymupdf"}
        except Exception:
            pass
    pages_text = pdf_page_texts(pdf)
    pages = []
    for i, text in enumerate(pages_text, 1):
        blocks = []
        for para in re.split(r"\n\s*\n", text):
            para = para.strip()
            if para:
                blocks.append({"text": para, "bbox": None})
        pages.append({"page": i, "width": None, "height": None, "text": text, "blocks": blocks})
    return {"page_count": len(pages), "pages": pages, "method": "pdftotext"}


def extract_docx_pages(docx) -> dict:
    from docx import Document
    doc = Document(str(docx))
    pages: list[list[str]] = [[]]
    for para in doc.paragraphs:
        # explicit page breaks inside runs
        xml = para._p.xml if hasattr(para, "_p") else ""
        if 'w:type="page"' in xml and pages[-1]:
            pages.append([])
        if para.text.strip():
            pages[-1].append(para.text.strip())
    for table in doc.tables:
        rows = []
        for row in table.rows:
            rows.append(" | ".join(c.text.strip() for c in row.cells))
        if rows:
            pages[-1].append("\n".join(rows))
    out = []
    for i, lines in enumerate(pages, 1):
        text = "\n\n".join(lines)
        blocks = [{"text": p, "bbox": None} for p in lines]
        out.append({"page": i, "width": None, "height": None, "text": text, "blocks": blocks})
    return {"page_count": len(out), "pages": out, "method": "python-docx"}


def pdf_word_boxes(pdf) -> list[dict]:
    """Return per-page text lines with point coordinates via pdftotext -bbox-layout."""
    exe = find_pdf_tool("pdftotext")
    if not exe:
        return []
    rec = run_cmd([exe, "-bbox-layout", "-enc", "UTF-8", str(pdf), "-"], timeout=180, max_output=50_000_000)
    if rec["returncode"] != 0 or not rec["stdout"].strip():
        return []
    try:
        from lxml import etree
        root = etree.fromstring(rec["stdout"].encode("utf-8"), parser=etree.XMLParser(recover=True))
    except Exception:
        return []

    def local(tag):
        return etree.QName(tag).localname if isinstance(tag, str) else ""

    pages = []
    for pi, pg in enumerate([el for el in root.iter() if local(el.tag) == "page"], 1):
        W = float(pg.get("width") or 0)
        H = float(pg.get("height") or 0)
        lines = []
        for ln in [el for el in pg.iter() if local(el.tag) == "line"]:
            words = ["".join(w.itertext()).strip() for w in ln if local(w.tag) == "word"]
            txt = normalize_ws(" ".join(w for w in words if w))
            if not txt:
                continue
            lines.append({"text": txt, "x0": float(ln.get("xMin") or 0), "y0": float(ln.get("yMin") or 0),
                          "x1": float(ln.get("xMax") or 0), "y1": float(ln.get("yMax") or 0)})
        pages.append({"page": pi, "width": W, "height": H, "lines": lines})
    return pages


def _trim_white(im, threshold: int = 246, pad: int = 8):
    """Trim near-white borders from a rendered crop (best effort)."""
    try:
        from PIL import ImageChops
        gray = im.convert("L")
        # mask of non-white pixels
        mask = gray.point(lambda p: 255 if p < threshold else 0)
        bbox = mask.getbbox()
        if not bbox:
            return im
        l, t, r, b = bbox
        l = max(0, l - pad); t = max(0, t - pad); r = min(im.width, r + pad); b = min(im.height, b + pad)
        return im.crop((l, t, r, b))
    except Exception:
        return im


def render_page_region(pdf, page: int, bbox_pt: dict, out_path, page_size_pt: tuple[float, float] | None = None,
                       dpi: int = 180) -> Path:
    """Render a rectangular region (points) of a PDF page to PNG (trimming white margins)."""
    out_path = Path(out_path)
    out_path.parent.mkdir(parents=True, exist_ok=True)
    with _temp_in(out_path.parent) as td:
        full = Path(td) / "full.png"
        render_page_png(pdf, page, full, dpi=dpi)
        from PIL import Image
        with Image.open(full) as im:
            im.load()
            if page_size_pt and page_size_pt[0] and page_size_pt[1]:
                sx = im.width / float(page_size_pt[0])
                sy = im.height / float(page_size_pt[1])
            else:
                sx = sy = dpi / 72.0
            x0 = max(0, int(round(bbox_pt["x0"] * sx)))
            y0 = max(0, int(round(bbox_pt["y0"] * sy)))
            x1 = min(im.width, int(round(bbox_pt["x1"] * sx)))
            y1 = min(im.height, int(round(bbox_pt["y1"] * sy)))
            if x1 - x0 < 20 or y1 - y0 < 20:
                raise RuntimeError("region too small")
            crop = im.crop((x0, y0, x1, y1)).convert("RGB")
            crop = _trim_white(crop)
            extrema = crop.convert("L").getextrema()
            if extrema[0] == extrema[1]:
                raise RuntimeError("blank region")
            crop.save(out_path, "PNG")
    return out_path


def extract_document(path) -> dict:
    p = Path(path)
    if p.suffix.lower() == ".pdf":
        return extract_pdf_pages(p)
    if p.suffix.lower() == ".docx":
        return extract_docx_pages(p)
    raise ValueError(f"unsupported paper format: {p.suffix}")


def render_page_png(pdf, page: int, out_path, dpi: int = 120) -> Path:
    """Render one 1-based PDF page to a PNG file."""
    out_path = Path(out_path)
    out_path.parent.mkdir(parents=True, exist_ok=True)
    if fitz is not None:
        try:
            with fitz.open(str(pdf)) as doc:
                pix = doc[page - 1].get_pixmap(dpi=dpi)
                pix.save(str(out_path))
                return out_path
        except Exception:
            pass
    exe = find_pdf_tool("pdftoppm")
    if not exe:
        raise RuntimeError("No PDF renderer (PyMuPDF/pdftoppm) available")
    with _temp_in(out_path.parent) as td:
        prefix = Path(td) / "page"
        rec = run_cmd([exe, "-f", str(page), "-l", str(page), "-singlefile", "-png", "-r", str(dpi), str(pdf), str(prefix)], timeout=120)
        if rec["returncode"] != 0 or not prefix.with_suffix(".png").exists():
            raise RuntimeError(f"pdftoppm failed for page {page}: {rec['stderr']}")
        shutil.copyfile(prefix.with_suffix(".png"), out_path)
    return out_path


def render_pdf_pages(pdf, out_dir, dpi: int = 144, prefix: str = "slide") -> list[Path]:
    """Render all PDF pages to slide_001.png ... in out_dir."""
    out_dir = ensure_dir(out_dir)
    for old in out_dir.glob(f"{prefix}_*.png"):
        try:
            old.unlink()
        except OSError:
            pass
    if fitz is not None:
        try:
            paths = []
            with fitz.open(str(pdf)) as doc:
                for i, page in enumerate(doc, 1):
                    dst = out_dir / f"{prefix}_{i:03d}.png"
                    page.get_pixmap(dpi=dpi).save(str(dst))
                    paths.append(dst)
            return paths
        except Exception:
            pass
    exe = find_pdf_tool("pdftoppm")
    if not exe:
        raise RuntimeError("No PDF renderer (PyMuPDF/pdftoppm) available")
    with _temp_in(out_dir) as td:
        p = Path(td) / "page"
        rec = run_cmd([exe, "-png", "-r", str(dpi), str(pdf), str(p)], timeout=600)
        if rec["returncode"] != 0:
            raise RuntimeError(f"pdftoppm failed: {rec['stderr']}")
        files = sorted(Path(td).glob("page-*.png"), key=lambda x: int(re.search(r"-(\d+)\.png$", x.name).group(1)))
        paths = []
        for i, src in enumerate(files, 1):
            dst = out_dir / f"{prefix}_{i:03d}.png"
            shutil.copyfile(src, dst)
            paths.append(dst)
    return paths


def _pdf_raw_decompressed(pdf) -> bytes:
    """Best-effort raw PDF content for heuristics (inflates FlateDecode streams)."""
    raw = Path(pdf).read_bytes()
    chunks = [raw]
    for m in re.finditer(rb"stream\r?\n", raw):
        start = m.end()
        end = raw.find(b"endstream", start)
        if end == -1:
            continue
        data = raw[start:end].rstrip(b"\r\n")
        try:
            chunks.append(zlib.decompress(data))
        except Exception:
            pass
    return b"\n".join(chunks)


def pdf_font_names(pdf) -> list[str]:
    if fitz is not None:
        try:
            names = set()
            with fitz.open(str(pdf)) as doc:
                for page in doc:
                    for f in page.get_fonts(full=True):
                        base = f[3]
                        if base:
                            names.add(re.sub(r"^[A-Z]{6}\+", "", base))
            return sorted(names)
        except Exception:
            pass
    raw = _pdf_raw_decompressed(pdf)
    names = set()
    for m in re.finditer(rb"/BaseFont\s*/([^\s/<>\[\]()]+)", raw):
        name = m.group(1).decode("latin-1", "ignore")
        names.add(re.sub(r"^[A-Z]{6}\+", "", name))
    return sorted(names)


def pdf_image_count(pdf) -> dict:
    if fitz is not None:
        try:
            with fitz.open(str(pdf)) as doc:
                placements = sum(len(page.get_images(full=True)) for page in doc)
                unique = set()
                for page in doc:
                    for img in page.get_images(full=True):
                        unique.add(img[0])
            return {"count": placements, "unique": len(unique), "method": "pymupdf-placements"}
        except Exception:
            pass
    raw = _pdf_raw_decompressed(pdf)
    n = len(re.findall(rb"/Subtype\s*/Image\b", raw))
    return {"count": n, "unique": None, "method": "pdf-heuristic-regex"}


def pdf_has_embedded_fonts(pdf) -> dict:
    raw = _pdf_raw_decompressed(pdf)
    return {"font_file_objects": len(re.findall(rb"/FontFile[23]?\b", raw)),
            "font_descriptors": len(re.findall(rb"/Type\s*/FontDescriptor\b", raw)),
            "method": "heuristic-regex"}


# ---------------------------------------------------------------------------
# PPTX -> PDF
# ---------------------------------------------------------------------------


def _powerpoint_export(pptx: str, pdf: str, timeout: int = 240) -> dict:
    ps = f"""
$ErrorActionPreference = 'Stop'
$pptx = '{pptx.replace("'", "''")}'
$pdf = '{pdf.replace("'", "''")}'
$ppt = $null
$pres = $null
try {{
    $ppt = New-Object -ComObject PowerPoint.Application
    try {{ $ppt.DisplayAlerts = 1 }} catch {{}}  # ppAlertsNone
    $pres = $ppt.Presentations.Open($pptx, $true, $false, $true)
    try {{
        $pres.SaveAs($pdf, 32)
    }} catch {{
        # Fallback for builds where SaveAs PDF is unavailable
        $pres.ExportAsFixedFormat($pdf, 2)
    }}
    $pres.Close()
    $pres = $null
    Write-Output 'EXPORT_OK'
}} catch {{
    Write-Error $_.Exception.Message
    exit 1
}} finally {{
    if ($pres) {{ try {{ $pres.Close() }} catch {{}} }}
    if ($pres) {{ try {{ [System.Runtime.InteropServices.Marshal]::ReleaseComObject($pres) | Out-Null }} catch {{}} }}
    if ($ppt) {{
        try {{ if ($ppt.Presentations.Count -eq 0) {{ $ppt.Quit() }} }} catch {{}}
        try {{ [System.Runtime.InteropServices.Marshal]::ReleaseComObject($ppt) | Out-Null }} catch {{}}
    }}
}}
"""
    with _temp_in(Path(pdf).parent) as td:
        script = Path(td) / "export.ps1"
        write_text(script, ps)
        rec = run_cmd(["powershell.exe", "-NoProfile", "-NonInteractive", "-ExecutionPolicy", "Bypass",
                       "-File", str(script)], timeout=timeout)
    rec["backend"] = "powerpoint-com"
    return rec


def export_pptx_to_pdf(pptx, pdf, backend: str = "auto", timeout: int = 300) -> dict:
    """Export PPTX to PDF using LibreOffice or (Windows fallback) PowerPoint COM."""
    pptx = str(Path(pptx).resolve())
    pdf = str(Path(pdf).resolve())
    Path(pdf).parent.mkdir(parents=True, exist_ok=True)
    if Path(pdf).exists():
        try:
            Path(pdf).unlink()
        except OSError:
            pass
    order = []
    if backend in ("auto", "libreoffice"):
        order.append("libreoffice")
    if backend in ("auto", "powerpoint") and (sys_platform_is_windows()):
        order.append("powerpoint")
    errors = []
    for be in order:
        if be == "libreoffice":
            exe = find_soffice()
            if not exe:
                errors.append("libreoffice not found")
                continue
            with _temp_in(Path(pdf).parent) as td:
                # Private user profile: works when HOME is read-only/absent and avoids lock
                # contention between concurrent LibreOffice conversions in shared sandboxes.
                profile_uri = (Path(td) / "lo_profile").resolve().as_uri()
                rec = run_cmd([exe, "-env:UserInstallation=" + profile_uri, "--headless", "--norestore",
                               "--convert-to", "pdf", "--outdir", td, pptx], timeout=timeout)
                out = Path(td) / (Path(pptx).stem + ".pdf")
                if rec["returncode"] == 0 and out.exists():
                    shutil.copyfile(out, pdf)
                    rec["backend"] = "libreoffice"
                    rec["pdf"] = pdf
                    return rec
                errors.append(f"libreoffice failed: {rec.get('stderr','')[-500:]}")
        elif be == "powerpoint":
            rec = _powerpoint_export(pptx, pdf, timeout=timeout)
            if rec["returncode"] == 0 and Path(pdf).exists() and Path(pdf).stat().st_size > 500:
                rec["pdf"] = pdf
                return rec
            errors.append(f"powerpoint COM failed: {rec.get('stderr','')[-800:]}")
    return {"returncode": 1, "backend": "none", "still_running": False,
            "stderr": "; ".join(errors) or f"no export backend available (requested={backend})",
            "cmd": [], "started": now_iso(), "finished": now_iso()}


def sys_platform_is_windows() -> bool:
    import platform
    return platform.system() == "Windows"
