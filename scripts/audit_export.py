#!/usr/bin/env python3
"""QA - Export parity audit (PDF page count, fonts, images, notes, rendered text/layout)."""
from __future__ import annotations

import argparse
import re
import sys
from pathlib import Path

SCRIPT_DIR = Path(__file__).resolve().parent
if str(SCRIPT_DIR) not in sys.path:
    sys.path.insert(0, str(SCRIPT_DIR))

from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE

from common import ensure_dir, normalize_match_text, normalize_ws, now_iso, read_json, validate_instance, write_json
from pdf_tools import (pdf_font_names, pdf_has_embedded_fonts, pdf_image_count, pdf_page_count,
                       pdf_page_texts)
from ppt_utils import (iter_shapes, run_style, shape_text, slide_all_text, slide_notes_text,
                       slide_title_text, theme_fonts)


def _summary(checks):
    passed = sum(1 for c in checks if c["status"] == "pass")
    failed = sum(1 for c in checks if c["status"] == "fail")
    warns = sum(1 for c in checks if c["status"] == "warn")
    skipped = sum(1 for c in checks if c["status"] == "skipped")
    critical = sum(1 for c in checks if c["status"] in ("fail", "warn") and c.get("severity") == "critical")
    critical_skipped = sum(1 for c in checks if c["status"] == "skipped" and c.get("severity") in ("critical", "major"))
    if any(c["status"] == "fail" for c in checks):
        status = "fail"
    elif warns or critical_skipped:
        status = "warn"
    elif skipped and passed == 0:
        status = "skipped"
    else:
        status = "pass"
    return {"total": len(checks), "passed": passed, "failed": failed, "warnings": warns,
            "skipped": skipped, "critical": critical, "status": status}


_FONT_ALIASES = {
    "arialmt": "arial", "arialboldmt": "arial", "arialitalicmt": "arial", "arialbi": "arial",
    "timesnewromanpsmt": "timesnewroman", "timesnewromanps-boldmt": "timesnewroman",
    "calibril": "calibri", "calibrib": "calibri", "calibrii": "calibri", "calibriz": "calibri",
    "cambrial": "cambria", "cambriab": "cambria", "cambriai": "cambria",
    "simsun": "simsun", "nsimsun": "simsun", "microsoftyahei": "microsoftyahei",
    "microsoftyaheiui": "microsoftyahei", "dengxian": "dengxian", "simhei": "simhei",
}


def _font_key(name: str) -> str:
    n = re.sub(r"^[A-Z]{6}\+", "", str(name or ""))
    n = re.sub(r"[^a-z0-9]", "", n.lower())
    n = re.sub(r"(psmt|mt|ps|regular|bold|italic|oblique)$", "", n)
    return _FONT_ALIASES.get(n, n)


def _tokens(text: str) -> list[str]:
    return [t.lower() for t in re.findall(r"[A-Za-z]{2,}|\d+(?:\.\d+)?%?|[\u4e00-\u9fff]", text or "")]


def _overlap(deck_text: str, pdf_text: str) -> float:
    dt = _tokens(deck_text)
    if not dt:
        return 1.0
    pt = set(_tokens(pdf_text))
    hit = sum(1 for t in dt if t in pt)
    return hit / len(dt)


def audit_export(deck_path, pdf_path, render_manifest_path, profile_path, plan_path=None,
                 build_manifest_path=None, config_path=None) -> dict:
    prs = Presentation(str(deck_path))
    profile = read_json(profile_path) or {}
    render_manifest = read_json(render_manifest_path) if render_manifest_path and Path(render_manifest_path).exists() else {}
    config = read_json(config_path, {}) if config_path else {}
    checks = []

    def add(cid, name, status, severity, message, details=None):
        checks.append({"id": cid, "name": name, "status": status, "severity": severity,
                       "message": message, "details": details or {}})

    slides = list(prs.slides)
    n_slides = len(slides)
    pdf_path = Path(pdf_path) if pdf_path else None
    pdf_ok = bool(pdf_path and pdf_path.exists() and pdf_path.stat().st_size > 500)

    # X0 export availability
    if not pdf_ok:
        st = (render_manifest or {}).get("status")
        if st == "skipped":
            add("X0", "PDF export produced", "skipped", "critical", "PDF export was skipped (render backend disabled)")
        else:
            add("X0", "PDF export produced", "fail", "critical",
                f"PDF missing or empty: {pdf_path}", {"render_status": st, "errors": (render_manifest or {}).get("errors")})
    else:
        add("X0", "PDF export produced", "pass", "critical", f"PDF exists ({pdf_path.stat().st_size} bytes)")

    pdf_pages = []
    pdf_texts = []
    if pdf_ok:
        try:
            pdf_pages = pdf_page_count(pdf_path)
            pdf_texts = pdf_page_texts(pdf_path)
            if len(pdf_texts) < pdf_pages:
                pdf_texts += [""] * (pdf_pages - len(pdf_texts))
            # X1
            if pdf_pages == n_slides:
                add("X1", "PDF page count equals slide count", "pass", "critical", f"{n_slides} pages")
            else:
                add("X1", "PDF page count equals slide count", "fail", "critical",
                    f"PPTX has {n_slides} slides but PDF has {pdf_pages} pages")
        except Exception as exc:
            add("X1", "PDF page count equals slide count", "fail", "critical", f"cannot read PDF: {exc}")
    else:
        add("X1", "PDF page count equals slide count", "skipped", "critical", "PDF unavailable")

    # X2 fonts: only require fonts that this deck actually needs.
    # Theme EA fonts are only required when the deck contains CJK text; otherwise the
    # Latin theme font is the only theme font used by Latin slides.
    deck_has_cjk = any(re.search(r"[\u3400-\u9fff]", slide_all_text(s)) for s in slides)
    declared = set()
    tf = theme_fonts(profile)
    for key in ("mj-lt", "mn-lt"):
        if tf.get(key):
            declared.add(tf[key])
    if deck_has_cjk:
        for key in ("mj-ea", "mn-ea"):
            if tf.get(key):
                declared.add(tf[key])
    for slide in slides:
        for shp, _ in iter_shapes(slide.shapes):
            if not getattr(shp, "has_text_frame", False):
                continue
            for p in shp.text_frame.paragraphs:
                for r in p.runs:
                    st = run_style(r, p, shp, slide, profile)
                    txt = r.text or ""
                    if st.get("latin") and re.search(r"[A-Za-z0-9]", txt):
                        declared.add(st["latin"])
                    if st.get("ea") and re.search(r"[\u3400-\u9fff]", txt):
                        declared.add(st["ea"])
    pdf_fonts = pdf_font_names(pdf_path) if pdf_ok else []
    declared_norm = {_font_key(f): f for f in declared if f}
    pdf_norm = {_font_key(f): f for f in pdf_fonts if f}
    matched = sorted(declared_norm[k] for k in declared_norm if k in pdf_norm)
    missing = sorted(declared_norm[k] for k in declared_norm if k not in pdf_norm)
    substitutions = [{"declared_font": f, "pdf_font_candidates": sorted(pdf_norm.values()),
                      "status": "no_matching_pdf_font_found; possible substitution or missing font"} for f in missing]
    font_details = {"declared_fonts": sorted(f for f in declared if f), "pdf_fonts": pdf_fonts,
                    "matched": matched, "missing": missing, "substitutions": substitutions}
    if not pdf_ok:
        add("X2", "Declared fonts are present in the PDF", "skipped", "major", "PDF unavailable")
    elif not pdf_fonts:
        add("X2", "Declared fonts are present in the PDF", "warn", "major",
            "Could not extract PDF font names (heuristic parser found none)", font_details)
    elif missing:
        add("X2", "Declared fonts are present in the PDF", "warn", "major",
            f"{len(missing)} declared font(s) not found in PDF font list: {missing}", font_details)
    else:
        add("X2", "Declared fonts are present in the PDF", "pass", "major",
            f"All {len(declared_norm)} declared font families found in PDF", font_details)

    # X6 embedded fonts heuristic
    if pdf_ok:
        emb = pdf_has_embedded_fonts(pdf_path)
        if emb["font_file_objects"] > 0:
            add("X6", "PDF embeds font programs (heuristic)", "pass", "minor",
                f"{emb['font_file_objects']} FontFile object(s) detected", emb)
        else:
            add("X6", "PDF embeds font programs (heuristic)", "warn", "minor",
                "No /FontFile objects detected in decompressed PDF streams; embedding not confirmed", emb)
    else:
        add("X6", "PDF embeds font programs (heuristic)", "skipped", "minor", "PDF unavailable")

    # X3 images
    pptx_pics = 0
    for slide in slides:
        for shp, _ in iter_shapes(slide.shapes):
            if shp.shape_type == MSO_SHAPE_TYPE.PICTURE:
                pptx_pics += 1
    if pdf_ok:
        try:
            img = pdf_image_count(pdf_path)
            count = img["count"]
            if count < pptx_pics:
                add("X3", "Images survive export", "fail", "major",
                    f"PDF has fewer image placements ({count}) than PPTX pictures ({pptx_pics})",
                    {"pptx_pictures": pptx_pics, **img})
            else:
                add("X3", "Images survive export", "pass", "major",
                    f"PPTX pictures={pptx_pics}, PDF image placements={count}", {"pptx_pictures": pptx_pics, **img})
        except Exception as exc:
            add("X3", "Images survive export", "warn", "major", f"image comparison failed: {exc}")
    else:
        add("X3", "Images survive export", "skipped", "major", "PDF unavailable")

    # X4 notes (verified in PPTX structure, not in PDF)
    notes_missing, notes_mismatch, notes_texts = [], [], []
    for i, slide in enumerate(slides, 1):
        nt = normalize_ws(slide_notes_text(slide))
        notes_texts.append(nt)
        if not nt:
            notes_missing.append(i)
        try:
            if not slide.has_notes_slide:
                notes_missing.append(i)
        except Exception:
            pass
    if plan_path and Path(plan_path).exists():
        plan = read_json(plan_path) or {}
        for i, spec in enumerate(plan.get("slides", [])[:n_slides], 1):
            pn = normalize_ws((spec.get("speaker_notes") or {}).get("script", ""))
            if pn and normalize_match_text(pn)[:80] not in normalize_match_text(notes_texts[i - 1]):
                notes_mismatch.append({"slide": i, "plan": pn[:80], "deck": notes_texts[i - 1][:80]})
    if notes_missing:
        add("X4", "Speaker notes are present and bound to the right slide (PPTX structure)", "fail", "major",
            f"Notes missing on slides {sorted(set(notes_missing))}")
    elif notes_mismatch:
        add("X4", "Speaker notes are present and bound to the right slide (PPTX structure)", "warn", "minor",
            f"{len(notes_mismatch)} note(s) differ from the plan", notes_mismatch[:10])
    else:
        add("X4", "Speaker notes are present and bound to the right slide (PPTX structure)", "pass", "major",
            f"All {n_slides} slides have notes bound in the PPTX (PDF export does not include notes by default)")

    # X5 text/layout parity per page
    page_issues, png_issues, parity_rows = [], [], []
    if pdf_ok and pdf_pages == n_slides and pdf_texts:
        for i, slide in enumerate(slides, 1):
            deck_text = slide_all_text(slide)
            title = normalize_ws(slide_title_text(slide))
            page_text = pdf_texts[i - 1] if i - 1 < len(pdf_texts) else ""
            ov = _overlap(deck_text, page_text)
            title_found = True
            if title:
                tt = _tokens(title)
                pt = set(_tokens(page_text))
                title_found = all(t in pt for t in tt) if tt else True
            parity_rows.append({"page": i, "title": title, "title_found_in_pdf": title_found,
                                "text_overlap": round(ov, 3)})
            if not title_found:
                page_issues.append({"page": i, "issue": "title_missing_in_pdf", "title": title})
            elif ov < 0.6:
                page_issues.append({"page": i, "issue": "low_text_overlap", "overlap": round(ov, 3)})
        if page_issues:
            add("X5", "PDF text matches PPTX slides page by page", "fail", "major",
                f"{len(page_issues)} page(s) show missing title or low text overlap", page_issues[:20])
        else:
            add("X5", "PDF text matches PPTX slides page by page", "pass", "major",
                f"All {n_slides} pages contain their slide titles and >=60% text overlap")
    else:
        add("X5", "PDF text matches PPTX slides page by page", "skipped", "major",
            "PDF unavailable or page count mismatch")

    # X5b rendered PNGs
    if render_manifest:
        pngs = render_manifest.get("pngs") or []
        if render_manifest.get("status") == "success":
            if len(pngs) != n_slides:
                png_issues.append({"issue": "png_count_mismatch", "pngs": len(pngs), "slides": n_slides})
            slide_aspect = (int(prs.slide_width) / int(prs.slide_height)) if prs.slide_height else None
            for rec in pngs:
                p = Path(rec.get("path", ""))
                if not p.exists() or p.stat().st_size < 1000:
                    png_issues.append({"page": rec.get("name"), "issue": "missing_or_tiny_png"})
                    continue
                w, h = rec.get("width_px"), rec.get("height_px")
                if w and h and slide_aspect and abs((w / h) / slide_aspect - 1) > 0.02:
                    png_issues.append({"page": rec.get("name"), "issue": "aspect_mismatch",
                                       "png_aspect": round(w / h, 3), "slide_aspect": round(slide_aspect, 3)})
                try:
                    from PIL import Image, ImageStat
                    with Image.open(p) as im:
                        stat = ImageStat.Stat(im.convert("L"))
                        if stat.stddev and stat.stddev[0] < 1.0:
                            png_issues.append({"page": rec.get("name"), "issue": "blank_page"})
                except Exception:
                    pass
            if png_issues:
                add("X5b", "All PDF pages were rendered to valid PNGs", "warn", "major",
                    f"{len(png_issues)} rendered page issue(s)", png_issues[:20])
            else:
                add("X5b", "All PDF pages were rendered to valid PNGs", "pass", "major",
                    f"{len(pngs)} PNG pages rendered at {render_manifest.get('dpi', '?')} DPI")
        elif render_manifest.get("status") == "skipped":
            add("X5b", "All PDF pages were rendered to valid PNGs", "skipped", "major", "Rendering skipped")
        else:
            add("X5b", "All PDF pages were rendered to valid PNGs", "fail", "major",
                "Render step failed", {"errors": render_manifest.get("errors")})
    else:
        add("X5b", "All PDF pages were rendered to valid PNGs", "skipped", "major", "No render manifest supplied")

    audit = {
        "audit": "export", "deck": str(Path(deck_path).resolve()),
        "pdf": str(pdf_path) if pdf_path else None,
        "summary": _summary(checks), "checks": checks,
        "metrics": {"slides": n_slides, "pdf_pages": pdf_pages if pdf_ok else None,
                    "pptx_pictures": pptx_pics, "pdf_fonts": pdf_fonts,
                    "declared_fonts": sorted(f for f in declared if f),
                    "font_missing": missing, "page_parity": parity_rows,
                    "rendered_pngs": len(render_manifest.get("pngs", [])) if render_manifest else 0},
        "substitutions": substitutions,
    }
    return audit


def main(argv=None) -> int:
    ap = argparse.ArgumentParser(description="Audit export parity between PPTX, PDF and rendered PNGs.")
    ap.add_argument("--pptx", required=True)
    ap.add_argument("--pdf")
    ap.add_argument("--render-manifest")
    ap.add_argument("--profile", required=True)
    ap.add_argument("--plan")
    ap.add_argument("--build-manifest")
    ap.add_argument("--config")
    ap.add_argument("--output", required=True)
    args = ap.parse_args(argv)
    audit = audit_export(args.pptx, args.pdf, args.render_manifest, args.profile, args.plan,
                         args.build_manifest, args.config)
    errs = validate_instance(audit, "audit.schema.json")
    if errs:
        audit["schema_errors"] = errs
    write_json(args.output, audit)
    s = audit["summary"]
    print(f"audit_export: status={s['status']} checks={s['total']} passed={s['passed']} failed={s['failed']} warnings={s['warnings']}")
    return 0 if s["status"] in ("pass", "warn", "skipped") else 1


if __name__ == "__main__":
    raise SystemExit(main())
