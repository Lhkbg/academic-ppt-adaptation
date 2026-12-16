#!/usr/bin/env python3
"""QA - Layout audit: bounds, text overflow (real font measurement), overlaps, images, margins."""
from __future__ import annotations

import argparse
import sys
from pathlib import Path

SCRIPT_DIR = Path(__file__).resolve().parent
if str(SCRIPT_DIR) not in sys.path:
    sys.path.insert(0, str(SCRIPT_DIR))

from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE

from common import ensure_dir, now_iso, read_json, validate_instance, write_json
from font_tools import FontMeasurer, FontResolver
from ppt_utils import (box_inches, estimate_text_frame_height, is_placeholder, iter_shapes,
                       ph_type_name, picture_aspect, rect_area, rect_intersection, run_style,
                       shape_box_emu, shape_text, slide_title_shape)

EMU_PER_INCH = 914400


def _summary(checks):
    passed = sum(1 for c in checks if c["status"] == "pass")
    failed = sum(1 for c in checks if c["status"] == "fail")
    warns = sum(1 for c in checks if c["status"] == "warn")
    skipped = sum(1 for c in checks if c["status"] == "skipped")
    critical = sum(1 for c in checks if c["status"] in ("fail", "warn") and c.get("severity") == "critical")
    if any(c["status"] == "fail" for c in checks):
        status = "fail"
    elif warns:
        status = "warn"
    else:
        status = "pass"
    return {"total": len(checks), "passed": passed, "failed": failed, "warnings": warns,
            "skipped": skipped, "critical": critical, "status": status}


def _is_footer_shape(shp) -> bool:
    try:
        if is_placeholder(shp):
            return ph_type_name(shp.placeholder_format.type) in ("DATE", "FOOTER", "SLIDE_NUMBER", "HEADER")
    except Exception:
        pass
    return False


def _is_title_shape(shp, slide) -> bool:
    t = slide_title_shape(slide)
    if t is None:
        return False
    try:
        return shp.element is t.element
    except Exception:
        return False


def _shape_kind(shp) -> str:
    if shp.shape_type == MSO_SHAPE_TYPE.PICTURE:
        return "picture"
    if getattr(shp, "has_table", False) and shp.has_table:
        return "table"
    if getattr(shp, "has_chart", False) and shp.has_chart:
        return "chart"
    if shape_text(shp).strip():
        return "text"
    return "decorative"


def audit_layout(deck_path, profile_path, config_path=None, build_manifest_path=None) -> dict:
    prs = Presentation(str(deck_path))
    profile = read_json(profile_path) or {}
    config = read_json(config_path, {}) if config_path else {}
    build_manifest = read_json(build_manifest_path) if build_manifest_path and Path(build_manifest_path).exists() else {}
    limits = config.get("limits") or {}
    defaults = profile.get("config_defaults") or {}
    min_body = float(limits.get("min_body_pt", defaults.get("min_body_pt", 16.0)))
    min_title = float(limits.get("min_title_pt", defaults.get("min_title_pt", 24.0)))
    min_fig_w = float(limits.get("min_figure_width_in", defaults.get("min_figure_width_in", 3.5)))
    min_dpi = float(limits.get("min_figure_dpi", defaults.get("min_figure_dpi", 96.0)))
    overlap_limit = float(limits.get("overlap_area_ratio", defaults.get("overlap_area_ratio", 0.15)))
    tol = float(defaults.get("boundary_tolerance_in", 0.02))
    safe = profile.get("safe_area") or {"left": 0.5, "top": 0.5, "right": 12.833, "bottom": 7.0}
    slide_w = int(prs.slide_width) / EMU_PER_INCH
    slide_h = int(prs.slide_height) / EMU_PER_INCH

    resolver = FontResolver()
    measurer = FontMeasurer(resolver)
    checks = []
    out_of_bounds, overflow, overlaps, safe_issues, aspect_issues, small_images, low_dpi = [], [], [], [], [], [], []
    small_fonts, crowded = [], []
    shape_count = text_count = pic_count = 0
    fallback_shapes = []
    documented = {(o.get("slide"), o.get("shape")) for o in build_manifest.get("overrides", [])}
    slide_details = []

    def add(cid, name, status, severity, message, details=None):
        checks.append({"id": cid, "name": name, "status": status, "severity": severity,
                       "message": message, "details": details or {}})

    for si, slide in enumerate(prs.slides, 1):
        boxes = []
        for shp, _parent in iter_shapes(slide.shapes):
            kind = _shape_kind(shp)
            if kind == "decorative":
                continue
            box_emu = shape_box_emu(shp, slide)
            if not box_emu:
                continue
            box = box_inches(box_emu)
            if not box or box["width"] <= 0.01 or box["height"] <= 0.01:
                continue
            shape_count += 1
            footer = _is_footer_shape(shp)
            boxes.append({"shape": shp, "name": shp.name, "kind": kind, "box": box, "footer": footer,
                          "title": _is_title_shape(shp, slide)})

            # L1 bounds
            if (box["left"] < -tol or box["top"] < -tol or box["right"] > slide_w + tol or box["bottom"] > slide_h + tol):
                out_of_bounds.append({"slide": si, "shape": shp.name, "box": box,
                                      "slide": si, "overflow": {
                                          "left": round(max(0, -box["left"]), 3), "top": round(max(0, -box["top"]), 3),
                                          "right": round(max(0, box["right"] - slide_w), 3),
                                          "bottom": round(max(0, box["bottom"] - slide_h), 3)}})

            # L4 safe area (content only; footer exempt)
            if not footer:
                if (box["left"] < safe.get("left", 0) - 0.05 or box["top"] < safe.get("top", 0) - 0.05 or
                        box["right"] > safe.get("right", slide_w) + 0.05 or box["bottom"] > safe.get("bottom", slide_h) + 0.08):
                    safe_issues.append({"slide": si, "shape": shp.name, "box": box, "safe_area": safe})

            # per-kind checks
            if kind == "text":
                text_count += 1
                est = estimate_text_frame_height(shp, slide, measurer, profile)
                bad_fonts = est.get("missing_fonts") or []
                if est.get("fallback_used"):
                    fallback_shapes.append({"slide": si, "shape": shp.name, "missing_fonts": bad_fonts})
                ratio = est["required_pt"] / max(1.0, est["available_pt"])
                is_caption = shp.name.lower().startswith("figure caption")
                if est["required_pt"] > est["available_pt"] * 1.0 and not is_caption:
                    overflow.append({"slide": si, "shape": shp.name, "title": _is_title_shape(shp, slide),
                                     "ratio": round(ratio, 3), "required_pt": est["required_pt"],
                                     "available_pt": est["available_pt"], "lines": est["lines"],
                                     "method": est["method"], "fallback": est["fallback_used"]})
                elif ratio > 0.95 and not is_caption:
                    crowded.append({"slide": si, "shape": shp.name, "fill_ratio": round(ratio, 3)})
                # font size floor
                if not footer:
                    for p in shp.text_frame.paragraphs:
                        if not p.text.strip():
                            continue
                        runs = list(p.runs)
                        st = run_style(runs[0], p, shp, slide, profile) if runs else None
                        if st is None:
                            continue
                        floor = min_title if _is_title_shape(shp, slide) else min_body
                        if is_caption:
                            floor = 8.0
                        if st["size_pt"] < floor - 0.01:
                            # Template-inherited sizes win over generic defaults; only explicit
                            # overrides below the floor (or below an inherited size) are failures.
                            if not st.get("explicit_size"):
                                continue
                            entry = {"slide": si, "shape": shp.name, "size_pt": st["size_pt"], "floor_pt": floor,
                                     "text": p.text[:60], "documented": (si, shp.name) in documented}
                            if (si, shp.name) not in documented:
                                small_fonts.append(entry)
            elif kind == "picture":
                pic_count += 1
                asp = picture_aspect(shp)
                if asp:
                    if asp["distortion"] > 0.03:
                        aspect_issues.append({"slide": si, "shape": shp.name, "distortion": asp["distortion"],
                                              "displayed_aspect": asp["displayed_aspect"],
                                              "visible_aspect": asp["visible_aspect"],
                                              "box": box, "mode": "crop" if max(asp["crop"].values()) > 0.001 else "contain"})
                    if box["width"] < min_fig_w:
                        small_images.append({"slide": si, "shape": shp.name, "width_in": box["width"],
                                             "min_width_in": min_fig_w})
                    if asp.get("effective_dpi", 999) < min_dpi:
                        low_dpi.append({"slide": si, "shape": shp.name, "effective_dpi": asp["effective_dpi"],
                                        "min_dpi": min_dpi})

        # L3 overlaps (text/picture/table/chart pairs)
        for a_i in range(len(boxes)):
            for b_i in range(a_i + 1, len(boxes)):
                a, b = boxes[a_i], boxes[b_i]
                if a["footer"] or b["footer"]:
                    continue
                # skip placeholder body and caption/adjoining image pairs only if no intersection
                ia = rect_intersection(a["box"], b["box"])
                if ia <= 0:
                    continue
                min_area = min(rect_area(a["box"]), rect_area(b["box"]))
                if min_area <= 0:
                    continue
                ratio = ia / min_area
                if ratio > overlap_limit:
                    overlaps.append({"slide": si, "a": a["name"], "b": b["name"], "a_kind": a["kind"],
                                     "b_kind": b["kind"], "area_ratio": round(ratio, 3),
                                     "a_box": a["box"], "b_box": b["box"]})

        slide_details.append({"slide": si, "shapes_measured": len(boxes),
                              "pictures": sum(1 for b in boxes if b["kind"] == "picture")})

    if out_of_bounds:
        add("L1", "All shapes stay within slide bounds", "fail", "critical",
            f"{len(out_of_bounds)} shape(s) extend beyond the slide", out_of_bounds[:20])
    else:
        add("L1", "All shapes stay within slide bounds", "pass", "critical", f"{shape_count} content shapes checked")

    if overflow:
        add("L2", "Text fits its placeholders (Pillow measurement)", "fail", "major",
            f"{len(overflow)} text box(es) overflow their available height", overflow[:30])
    else:
        add("L2", "Text fits its placeholders (Pillow measurement)", "pass", "major",
            f"{text_count} text boxes measured; no overflow")

    if overlaps:
        add("L3", "No abnormal shape overlaps", "fail", "major",
            f"{len(overlaps)} overlapping shape pair(s) exceed {overlap_limit:.0%} of the smaller shape", overlaps[:20])
    else:
        add("L3", "No abnormal shape overlaps", "pass", "major", "No significant overlaps between content shapes")

    if safe_issues:
        add("L4", "Content respects template safe area", "warn", "minor",
            f"{len(safe_issues)} shape(s) fall outside the placeholder-derived safe area", safe_issues[:15])
    else:
        add("L4", "Content respects template safe area", "pass", "minor", "All content inside the safe area")

    if aspect_issues:
        add("L5", "Images keep their aspect ratio", "fail", "major",
            f"{len(aspect_issues)} image(s) are distorted (>3% aspect error)", aspect_issues)
    else:
        add("L5", "Images keep their aspect ratio", "pass", "major", f"{pic_count} pictures checked; no distortion")

    if small_fonts:
        add("L6", "Font sizes respect readability floors", "fail", "major",
            f"{len(small_fonts)} text run(s) below floor (body {min_body}pt / title {min_title}pt)", small_fonts[:20])
    else:
        add("L6", "Font sizes respect readability floors", "pass", "major",
            f"All runs >= {min_body}pt body / {min_title}pt title")

    if small_images:
        add("L7", "Figures are large enough to read", "warn", "minor",
            f"{len(small_images)} picture(s) narrower than {min_fig_w} in", small_images)
    else:
        add("L7", "Figures are large enough to read", "pass", "minor",
            f"All pictures >= {min_fig_w} in wide" if pic_count else "No pictures to check")

    if low_dpi:
        add("L8", "Raster images have sufficient resolution", "warn", "minor",
            f"{len(low_dpi)} picture(s) below {min_dpi} effective DPI", low_dpi)
    else:
        add("L8", "Raster images have sufficient resolution", "pass", "minor",
            f"All pictures >= {min_dpi} effective DPI" if pic_count else "No pictures to check")

    if fallback_shapes:
        add("L9", "Text measured with installed font files", "warn", "minor",
            f"{len(fallback_shapes)} text box(es) used a fallback width estimate (font missing)", fallback_shapes[:15])
    else:
        add("L9", "Text measured with installed font files", "pass", "minor",
            "All text measured with real font files")

    if crowded:
        add("L10", "Slides are not over-crowded", "warn", "minor",
            f"{len(crowded)} text box(es) estimated to be >95% full", crowded[:20])
    else:
        add("L10", "Slides are not over-crowded", "pass", "minor", "No text box above 95% estimated fill")

    audit = {
        "audit": "layout", "deck": str(Path(deck_path).resolve()),
        "summary": _summary(checks), "checks": checks,
        "metrics": {"slides": len(prs.slides), "content_shapes": shape_count, "text_shapes": text_count,
                    "pictures": pic_count, "overflow_count": len(overflow), "overlap_count": len(overlaps),
                    "aspect_issue_count": len(aspect_issues), "small_font_count": len(small_fonts),
                    "measurement": "Pillow with actual font files" + (" + fallback estimates" if fallback_shapes else "")},
        "issues": {"out_of_bounds": out_of_bounds, "text_overflow": overflow, "overlaps": overlaps,
                   "aspect": aspect_issues, "small_fonts": small_fonts, "small_images": small_images,
                   "low_dpi": low_dpi},
        "slides": slide_details,
    }
    return audit


def main(argv=None) -> int:
    ap = argparse.ArgumentParser(description="Audit slide layout: bounds, overflow, overlaps, images.")
    ap.add_argument("--deck", required=True)
    ap.add_argument("--profile", required=True)
    ap.add_argument("--config")
    ap.add_argument("--build-manifest")
    ap.add_argument("--output", required=True)
    args = ap.parse_args(argv)
    audit = audit_layout(args.deck, args.profile, args.config, args.build_manifest)
    errs = validate_instance(audit, "audit.schema.json")
    if errs:
        audit["schema_errors"] = errs
    write_json(args.output, audit)
    s = audit["summary"]
    print(f"audit_layout: status={s['status']} checks={s['total']} passed={s['passed']} failed={s['failed']} warnings={s['warnings']}")
    return 0 if s["status"] in ("pass", "warn") else 1


if __name__ == "__main__":
    raise SystemExit(main())
