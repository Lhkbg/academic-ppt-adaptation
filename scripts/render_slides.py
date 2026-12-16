#!/usr/bin/env python3
"""Stage 5 - Export PPTX to PDF and render PDF pages to PNG."""
from __future__ import annotations

import argparse
import sys
from pathlib import Path

SCRIPT_DIR = Path(__file__).resolve().parent
if str(SCRIPT_DIR) not in sys.path:
    sys.path.insert(0, str(SCRIPT_DIR))

from common import ensure_dir, now_iso, sha256_file, write_json
from pdf_tools import export_pptx_to_pdf, pdf_page_count, pdf_tool_info, render_pdf_pages


def render_deck(pptx, pdf, png_dir, dpi=144, backend="auto", timeout=300, report_path=None) -> dict:
    pptx = Path(pptx).resolve()
    pdf = Path(pdf).resolve()
    png_dir = ensure_dir(Path(png_dir).resolve())
    manifest = {
        "generated_at": now_iso(), "pptx": str(pptx), "pptx_sha256": sha256_file(pptx) if pptx.exists() else None,
        "pdf": str(pdf), "pdf_requested": True, "png_dir": str(png_dir), "dpi": dpi,
        "backend": backend, "tools": pdf_tool_info(), "status": "pending", "errors": [],
        "export": None, "pdf_page_count": None, "pngs": [],
    }
    if backend == "none":
        manifest["status"] = "skipped"
        manifest["pdf_requested"] = False
        manifest["errors"].append("rendering disabled (backend=none)")
    else:
        exp = export_pptx_to_pdf(str(pptx), str(pdf), backend=backend, timeout=timeout)
        manifest["export"] = exp
        if exp.get("returncode") != 0 or not pdf.exists() or pdf.stat().st_size < 500:
            manifest["status"] = "failed"
            manifest["errors"].append(exp.get("stderr") or "PDF export failed")
        else:
            manifest["pdf"] = str(pdf)
            manifest["pdf_sha256"] = sha256_file(pdf)
            manifest["pdf_bytes"] = pdf.stat().st_size
            try:
                manifest["pdf_page_count"] = pdf_page_count(pdf)
                paths = render_pdf_pages(pdf, png_dir, dpi=dpi)
                recs = []
                for p in paths:
                    rec = {"path": str(p), "name": p.name, "bytes": p.stat().st_size}
                    try:
                        from PIL import Image
                        with Image.open(p) as im:
                            rec["width_px"], rec["height_px"] = im.size
                    except Exception:
                        pass
                    recs.append(rec)
                manifest["pngs"] = recs
                manifest["status"] = "success" if recs else "failed"
                if not recs:
                    manifest["errors"].append("PDF rendered but no PNG pages produced")
            except Exception as exc:
                manifest["status"] = "failed"
                manifest["errors"].append(f"render failed: {exc}")
    if report_path:
        write_json(report_path, manifest)
    return manifest


def main(argv=None) -> int:
    ap = argparse.ArgumentParser(description="Export PPTX to PDF and render PNG pages.")
    ap.add_argument("--pptx", required=True)
    ap.add_argument("--pdf", help="output PDF path (default: same dir as pptx, .pdf)")
    ap.add_argument("--png-dir", required=True)
    ap.add_argument("--dpi", type=int, default=144)
    ap.add_argument("--backend", default="auto", choices=["auto", "libreoffice", "powerpoint", "none"])
    ap.add_argument("--timeout", type=int, default=300)
    ap.add_argument("--report", help="render manifest JSON path")
    args = ap.parse_args(argv)
    pdf = args.pdf or str(Path(args.pptx).with_suffix(".pdf"))
    m = render_deck(args.pptx, pdf, args.png_dir, args.dpi, args.backend, args.timeout, args.report)
    print(f"render_slides: status={m['status']} pages={m.get('pdf_page_count')} pngs={len(m.get('pngs', []))} "
          f"backend={(m.get('export') or {}).get('backend')}")
    if m["status"] == "failed":
        for e in m["errors"]:
            print("error:", e, file=sys.stderr)
        return 1
    return 0 if m["status"] == "success" else 0


if __name__ == "__main__":
    raise SystemExit(main())
