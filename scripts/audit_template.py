#!/usr/bin/env python3
"""QA - Template inheritance audit (masters, layouts, placeholders, theme, footers)."""
from __future__ import annotations

import argparse
import hashlib
import sys
from pathlib import Path

SCRIPT_DIR = Path(__file__).resolve().parent
if str(SCRIPT_DIR) not in sys.path:
    sys.path.insert(0, str(SCRIPT_DIR))

from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE

from common import ensure_dir, now_iso, read_json, validate_instance, write_json
from ppt_utils import (collect_explicit_styles, footer_placeholders, iter_shapes, layout_info,
                       shape_box_emu, box_inches, shape_text, slide_title_text, is_placeholder,
                       ph_type_name, title_geometry, theme_fonts)
from font_tools import FontResolver

ROLE_TO_KIND = {"title": "cover", "background": "title_content", "problem": "title_content",
                "methods": "title_content", "experiments": "title_content", "results": "title_content",
                "discussion": "title_content", "limitations": "title_content", "conclusions": "title_content"}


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


def audit_template(deck_path, profile_path, plan_path=None, build_manifest_path=None) -> dict:
    prs = Presentation(str(deck_path))
    profile = read_json(profile_path)
    plan = read_json(plan_path) if plan_path and Path(plan_path).exists() else {}
    build_manifest = read_json(build_manifest_path) if build_manifest_path and Path(build_manifest_path).exists() else {}
    checks = []

    def add(cid, name, status, severity, message, details=None):
        checks.append({"id": cid, "name": name, "status": status, "severity": severity,
                       "message": message, "details": details or {}})

    layouts = profile.get("layouts", [])
    layout_by_part = {l["part"]: l for l in layouts}
    layout_by_name = {l["name"]: l for l in layouts}
    masters = profile.get("masters", [])
    master_by_part = {m["part"]: m for m in masters}
    theme_part = (profile.get("theme") or {}).get("part")
    theme_sha = (profile.get("theme") or {}).get("sha256")
    plan_slides = plan.get("slides", [])

    # T1 every slide uses a template layout + master
    bad_layouts, bad_masters, layout_changes = [], [], []
    slide_infos = []
    for i, slide in enumerate(prs.slides, 1):
        info = layout_info(slide)
        slide_infos.append(info)
        lp = info["layout_part"]
        mp = info["master_part"]
        if lp not in layout_by_part:
            bad_layouts.append({"slide": i, "layout": info["layout_name"], "part": lp})
        else:
            rec = layout_by_part[lp]
            if rec.get("master_part") != mp:
                bad_masters.append({"slide": i, "layout_part": lp, "master_part": mp,
                                    "expected_master": rec.get("master_part")})
            # compare layout xml hash to original
            cur_sha = hashlib.sha256(slide.slide_layout.part.blob).hexdigest()
            if rec.get("sha256") and cur_sha != rec["sha256"]:
                layout_changes.append({"slide": i, "layout": info["layout_name"], "part": lp})
        if mp not in master_by_part:
            bad_masters.append({"slide": i, "master_part": mp, "reason": "master not in template"})
        else:
            try:
                cur_m = hashlib.sha256(slide.slide_layout.slide_master.part.blob).hexdigest()
                if master_by_part[mp].get("sha256") and cur_m != master_by_part[mp]["sha256"]:
                    bad_masters.append({"slide": i, "master_part": mp, "reason": "master XML modified"})
            except Exception:
                pass
    if bad_layouts:
        add("T1a", "Every slide uses a template layout", "fail", "critical",
            f"{len(bad_layouts)} slide(s) use a layout outside the template", bad_layouts)
    else:
        add("T1a", "Every slide uses a template layout", "pass", "critical",
            f"All {len(slide_infos)} slides reference template layouts")
    if bad_masters:
        add("T1b", "Layouts resolve to template masters", "fail", "critical",
            f"{len(bad_masters)} master inheritance issue(s)", bad_masters)
    else:
        add("T1b", "Layouts resolve to template masters", "pass", "critical",
            "All layouts resolve to their original template masters")
    if layout_changes:
        add("T1c", "Template layouts are unmodified", "fail", "major",
            f"{len(layout_changes)} layout(s) differ from the template XML", layout_changes[:10])
    else:
        add("T1c", "Template layouts are unmodified", "pass", "major", "Layout XML matches the template profile")

    # T2 theme intact
    try:
        from pptx.opc.constants import RELATIONSHIP_TYPE as RT
        cur_theme = prs.slide_masters[0].part.part_related_by(RT.THEME)
        cur_sha = hashlib.sha256(cur_theme.blob).hexdigest()
        cur_part = str(cur_theme.partname)
    except Exception as exc:
        cur_sha, cur_part = None, None
    if theme_sha and cur_sha and cur_sha == theme_sha:
        add("T2", "Theme part is inherited unchanged", "pass", "critical", f"Theme {cur_part} matches template")
    elif theme_sha:
        add("T2", "Theme part is inherited unchanged", "fail", "critical",
            "Theme XML differs from the template", {"expected": theme_sha, "actual": cur_sha})
    else:
        add("T2", "Theme part is inherited unchanged", "skipped", "major", "No theme hash in profile")

    # T3 placeholder inheritance
    invented, empty_placeholders, ph_count = [], [], 0
    for i, slide in enumerate(prs.slides, 1):
        layout = slide.slide_layout
        lph_idx = {str(p.placeholder_format.idx): p for p in layout.placeholders}
        for shp in slide.placeholders:
            ph_count += 1
            idx = str(shp.placeholder_format.idx)
            if idx not in lph_idx:
                # match by type
                t = ph_type_name(shp.placeholder_format.type)
                if not any(ph_type_name(p.placeholder_format.type) == t for p in layout.placeholders):
                    invented.append({"slide": i, "name": shp.name, "idx": idx, "type": t})
        # empty content placeholders (excluding footer fields)
        for shp in slide.placeholders:
            t = ph_type_name(shp.placeholder_format.type)
            if t in ("DATE", "FOOTER", "SLIDE_NUMBER", "HEADER"):
                continue
            if not shape_text(shp).strip():
                empty_placeholders.append({"slide": i, "name": shp.name, "type": t})
    if invented:
        add("T3a", "Placeholders exist on their layout", "fail", "major",
            f"{len(invented)} slide placeholder(s) do not inherit from the layout", invented[:20])
    else:
        add("T3a", "Placeholders exist on their layout", "pass", "major",
            f"{ph_count} slide placeholders inherit from their layout")
    if empty_placeholders:
        add("T3b", "No empty content placeholders remain", "warn", "minor",
            f"{len(empty_placeholders)} empty placeholder(s) remain", empty_placeholders[:20])
    else:
        add("T3b", "No empty content placeholders remain", "pass", "minor", "No empty content placeholders")

    # T4 fonts / theme colors
    declared_fonts = set(profile.get("fonts", {}).get("declared", []))
    theme_faces = set(theme_fonts(profile).values())
    allowed_fonts = declared_fonts | theme_faces
    palette = {str(v).upper() for v in (profile.get("theme", {}).get("colors") or {}).values() if v}
    overrides = build_manifest.get("overrides", [])
    documented = {(o.get("slide"), o.get("shape")) for o in overrides}
    explicit = collect_explicit_styles(prs, profile)
    font_overrides, color_overrides = [], []
    for st in explicit:
        key = (st["slide"], st["shape"])
        if st.get("explicit_latin") and st.get("latin") not in allowed_fonts and key not in documented:
            font_overrides.append({"slide": st["slide"], "shape": st["shape"], "font": st["latin"], "text": st["text"]})
        if st.get("explicit_ea") and st.get("ea") and st.get("ea") not in allowed_fonts and key not in documented:
            font_overrides.append({"slide": st["slide"], "shape": st["shape"], "font": st["ea"], "text": st["text"]})
        col = st.get("color")
        if st.get("explicit_color") and col and col.get("type") == "srgb" and col.get("value") not in palette and key not in documented:
            color_overrides.append({"slide": st["slide"], "shape": st["shape"], "color": col["value"], "text": st["text"]})
    if font_overrides:
        add("T4a", "No unexplained font overrides", "warn", "major",
            f"{len(font_overrides)} run(s) use fonts outside the template theme", font_overrides[:20])
    else:
        add("T4a", "No unexplained font overrides", "pass", "major",
            "Fonts come from the template theme or are documented")
    if color_overrides:
        add("T4b", "No unexplained colour overrides", "warn", "major",
            f"{len(color_overrides)} run(s) use colours outside the theme palette", color_overrides[:20])
    else:
        add("T4b", "No unexplained colour overrides", "pass", "major",
            "Colours come from the theme palette or are documented")

    # T5 font availability
    avail = profile.get("fonts", {}).get("availability") or {}
    missing_fonts = [k for k, v in avail.items() if not v.get("available")]
    if missing_fonts:
        add("T5", "Template fonts are installed", "warn", "minor",
            f"Fonts missing from this machine (fallback will be used at render): {missing_fonts}",
            {"missing": missing_fonts})
    else:
        add("T5", "Template fonts are installed", "pass", "minor", "All declared template fonts were found")

    # T6 footer / slide number / title geometry consistency
    footer_missing, sldnum_missing, ftr_inconsistent = [], [], []
    by_layout = {}
    for i, slide in enumerate(prs.slides, 1):
        rec = layout_by_part.get(str(slide.slide_layout.part.partname), {})
        have = {f["type"] for f in footer_placeholders(slide)}
        if rec.get("has_slide_number") and "SLIDE_NUMBER" not in have:
            sldnum_missing.append({"slide": i, "layout": slide.slide_layout.name})
        if rec.get("has_footer") and "FOOTER" not in have:
            footer_missing.append({"slide": i, "layout": slide.slide_layout.name})
        tg = title_geometry(slide)
        lname = slide.slide_layout.name
        if tg:
            by_layout.setdefault(lname, []).append((i, tg))
        # footer positions consistency within same layout
        fps = sorted([(f["type"], f["box"]) for f in footer_placeholders(slide) if f.get("box")])
        by_layout.setdefault(lname + "::footer", []).append((i, fps))
    if sldnum_missing:
        add("T6a", "Slide-number fields present where template provides them", "fail", "major",
            f"{len(sldnum_missing)} slide(s) lack the template slide-number field", sldnum_missing[:20])
    elif profile.get("footer", {}).get("has_slide_number"):
        add("T6a", "Slide-number fields present where template provides them", "pass", "major",
            "All slides carry the template slide-number field")
    else:
        add("T6a", "Slide-number fields present where template provides them", "skipped", "minor",
            "Template has no slide-number placeholder")
    if footer_missing:
        add("T6b", "Footer placeholders follow the template layout", "fail", "major",
            f"{len(footer_missing)} slide(s) lack a footer placeholder present on their layout", footer_missing[:20])
    elif profile.get("footer", {}).get("has_footer_placeholders"):
        add("T6b", "Footer placeholders follow the template layout", "pass", "major",
            "Footer placeholders follow the layout")
    else:
        add("T6b", "Footer placeholders follow the template layout", "skipped", "minor",
            "Template has no footer placeholder")
    for key, entries in by_layout.items():
        if key.endswith("::footer"):
            continue
        boxes = [e[1] for e in entries]
        if len(boxes) > 1:
            ref = boxes[0]
            for (si, b) in entries[1:]:
                if any(abs(b[k] - ref[k]) > 0.05 for k in ("left", "top", "width", "height")):
                    ftr_inconsistent.append({"slide": si, "layout": key, "box": b, "reference": ref})
    if ftr_inconsistent:
        add("T6c", "Title positions are consistent within each layout", "warn", "minor",
            f"{len(ftr_inconsistent)} title geometry difference(s) within the same layout", ftr_inconsistent[:10])
    else:
        add("T6c", "Title positions are consistent within each layout", "pass", "minor",
            "Title geometry consistent within each layout")

    # T7 layout selection matches plan / template capability
    mismatches = []
    for i, slide in enumerate(prs.slides, 1):
        if i > len(plan_slides):
            break
        spec = plan_slides[i - 1]
        pref = str((spec.get("layout_requirements") or {}).get("preferred_layout") or "").strip()
        actual = slide.slide_layout.name
        rec = layout_by_part.get(str(slide.slide_layout.part.partname), {})
        if pref and pref in layout_by_name:
            if actual != pref:
                mismatches.append({"slide": i, "preferred": pref, "actual": actual, "reason": "exact layout exists but not used"})
        elif pref:
            # alias: check whether desired kind exists in template and differs from actual
            alias_kind = {"cover": "cover", "title": "cover", "picture": "picture", "two_content": "two_content",
                          "title_content": "title_content", "section": "section", "blank": "blank"}
            kind = alias_kind.get(pref.lower().replace(" ", "_"))
            kinds = {l["kind"] for l in layouts}
            if kind and kind in kinds and rec.get("kind") != kind:
                # picture kind requested but actual title_content and template has picture -> mismatch
                if not (kind == "picture" and not spec.get("visuals")):
                    mismatches.append({"slide": i, "preferred": pref, "desired_kind": kind,
                                       "actual": actual, "actual_kind": rec.get("kind")})
    if mismatches:
        add("T7", "Layout selection follows the plan and template capabilities", "warn", "major",
            f"{len(mismatches)} slide(s) use a different layout than planned", mismatches)
    else:
        add("T7", "Layout selection follows the plan and template capabilities", "pass", "major",
            "Layout choices match the plan where the template provides the layout")

    # T8 no template sample slides left
    expected_n = len(plan_slides) if plan_slides else None
    if expected_n is not None and len(prs.slides) != expected_n:
        add("T8", "Template sample slides were removed", "fail", "major",
            f"Deck has {len(prs.slides)} slides but plan expects {expected_n}")
    elif build_manifest:
        add("T8", "Template sample slides were removed", "pass", "major",
            f"{len(build_manifest.get('removed_template_slides', []))} sample slide(s) removed before adding planned slides")
    else:
        add("T8", "Template sample slides were removed", "skipped", "minor",
            "No build manifest supplied to verify sample-slide removal")

    audit = {
        "audit": "template", "deck": str(Path(deck_path).resolve()),
        "summary": _summary(checks), "checks": checks,
        "metrics": {"slide_count": len(slide_infos), "layout_count": len(layouts),
                    "master_count": len(masters), "placeholder_count": ph_count,
                    "explicit_style_runs": len(explicit), "font_missing": missing_fonts},
    }
    return audit


def main(argv=None) -> int:
    ap = argparse.ArgumentParser(description="Audit template inheritance and theme fidelity.")
    ap.add_argument("--deck", required=True)
    ap.add_argument("--profile", required=True)
    ap.add_argument("--plan")
    ap.add_argument("--build-manifest")
    ap.add_argument("--output", required=True)
    args = ap.parse_args(argv)
    audit = audit_template(args.deck, args.profile, args.plan, args.build_manifest)
    errs = validate_instance(audit, "audit.schema.json")
    if errs:
        audit["schema_errors"] = errs
    write_json(args.output, audit)
    s = audit["summary"]
    print(f"audit_template: status={s['status']} checks={s['total']} passed={s['passed']} failed={s['failed']} warnings={s['warnings']}")
    return 0 if s["status"] in ("pass", "warn") else 1


if __name__ == "__main__":
    raise SystemExit(main())
