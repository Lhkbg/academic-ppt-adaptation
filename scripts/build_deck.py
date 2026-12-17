#!/usr/bin/env python3
"""Stage 4 - Build an editable deck by cloning the template, using its layouts and placeholders."""
from __future__ import annotations

import argparse
import copy
import hashlib
import json
import re
import shutil
import sys
import uuid
from pathlib import Path

SCRIPT_DIR = Path(__file__).resolve().parent
if str(SCRIPT_DIR) not in sys.path:
    sys.path.insert(0, str(SCRIPT_DIR))

from lxml import etree
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE, MSO_SHAPE_TYPE, PP_PLACEHOLDER
from pptx.enum.text import MSO_ANCHOR
from pptx.util import Emu, Inches, Pt

from common import clip, ensure_dir, normalize_ws, now_iso, read_json, sha256_file, write_json, write_text
from font_tools import FontMeasurer, FontResolver
from ppt_utils import (A_NS, EMU_PER_INCH, NSMAP, P_NS, box_inches, estimate_text_frame_height,
                       footer_placeholders, is_placeholder, layout_info, ph_idx, ph_type_name,
                       qn, run_style, shape_box_emu, shape_text, slide_notes_text, slide_title_shape)

FOOTER_TYPES = {PP_PLACEHOLDER.DATE, PP_PLACEHOLDER.FOOTER, PP_PLACEHOLDER.SLIDE_NUMBER, PP_PLACEHOLDER.HEADER}
TITLE_TYPES = {PP_PLACEHOLDER.TITLE, PP_PLACEHOLDER.CENTER_TITLE, PP_PLACEHOLDER.VERTICAL_TITLE}
BODY_TYPES = {PP_PLACEHOLDER.BODY, PP_PLACEHOLDER.OBJECT, PP_PLACEHOLDER.SUBTITLE,
              PP_PLACEHOLDER.VERTICAL_BODY, PP_PLACEHOLDER.VERTICAL_OBJECT}


# ---------------------------------------------------------------------------
# template cloning helpers
# ---------------------------------------------------------------------------


def delete_all_slides(prs) -> list[dict]:
    """Remove every existing slide together with its relationship (no orphan slide parts)."""
    removed = []
    sldIdLst = prs.slides._sldIdLst
    for sldId in list(sldIdLst):
        rId = sldId.get(qn("r:id"))
        try:
            slide_part = prs.part.related_part(rId)
            title = ""
            try:
                from pptx import Presentation as _P
                del _P
            except Exception:
                pass
            removed.append({"rId": rId, "part": str(slide_part.partname)})
        except Exception:
            removed.append({"rId": rId})
        if rId:
            prs.part.drop_rel(rId)
        sldIdLst.remove(sldId)
    return removed


def _profile_layout(profile: dict | None, layout) -> dict | None:
    if not profile:
        return None
    part = str(layout.part.partname)
    for rec in profile.get("layouts", []):
        if rec.get("part") == part:
            return rec
    return None


def select_layout(prs, profile: dict | None, spec: dict) -> tuple[object, dict]:
    """Select a native template layout. Returns (layout, rationale)."""
    layouts = list(prs.slide_layouts)
    if not layouts:
        raise RuntimeError("template has no slide layouts")
    recs = [_profile_layout(profile, l) for l in layouts]
    preferred = str((spec.get("layout_requirements") or {}).get("preferred_layout") or "").strip()
    role = str(spec.get("role") or "").lower()
    has_visual = bool(spec.get("visuals"))
    columns = int((spec.get("layout_requirements") or {}).get("columns") or 1)

    def pick_index(idx, reason):
        return layouts[idx], {"layout_index": idx, "reason": reason, "preferred": preferred}

    # exact layout name
    if preferred:
        pl = preferred.strip().lower()
        for i, l in enumerate(layouts):
            if l.name.strip().lower() == pl:
                return pick_index(i, "preferred_layout exact name match")
        if re.fullmatch(r"\d+", pl) and int(pl) < len(layouts):
            return pick_index(int(pl), "preferred_layout numeric index")

    # alias -> kind ordering
    alias_map = {
        "cover": ["cover"], "title": ["cover"], "title_slide": ["cover"], "cover_slide": ["cover"],
        "section": ["section"], "divider": ["section"], "section_header": ["section"],
        "picture": ["picture"], "figure": ["picture"], "image": ["picture"],
        "two_content": ["two_content"], "two_column": ["two_content"], "two_columns": ["two_content"],
        "comparison": ["comparison", "two_content"],
        "title_content": ["title_content"], "content": ["title_content"], "bullets": ["title_content"],
        "title_only": ["title_only"], "blank": ["blank"],
    }
    pref_key = preferred.strip().lower().replace(" ", "_").replace("+", "").replace("-", "_") if preferred else ""
    want_kinds = alias_map.get(pref_key)
    reason = f"preferred_layout alias '{preferred}'"
    if not want_kinds:
        # partial name match
        pl = preferred.strip().lower()
        if pl:
            for i, l in enumerate(layouts):
                if pl in l.name.strip().lower():
                    return pick_index(i, f"preferred_layout partial name match '{preferred}'")
        if role == "title":
            want_kinds = ["cover"]
        elif role == "section":
            want_kinds = ["section"]
        elif role == "results" and has_visual:
            want_kinds = ["picture", "two_content", "title_content"]
        elif columns >= 2:
            want_kinds = ["two_content", "title_content"]
        else:
            want_kinds = ["title_content", "title_only", "two_content", "cover"]
        reason = f"role='{role}' visual={has_visual} columns={columns}"
    for kind in want_kinds:
        if kind == "picture" and not has_visual:
            continue
        for i, rec in enumerate(recs):
            if rec and rec.get("kind") == kind:
                # picture layouts without a picture placeholder are still usable but prefer real ones
                return pick_index(i, reason)
    # fallback: any layout with a title placeholder and a body placeholder
    for i, l in enumerate(layouts):
        types = [ph_type_name(p.placeholder_format.type) for p in l.placeholders]
        if any(t in ("TITLE", "CENTER_TITLE") for t in types) and any(t in ("BODY", "OBJECT", "SUBTITLE") for t in types):
            return pick_index(i, reason + " (fallback: title+body layout)")
    for i, l in enumerate(layouts):
        types = [ph_type_name(p.placeholder_format.type) for p in l.placeholders]
        if any(t in ("TITLE", "CENTER_TITLE") for t in types):
            return pick_index(i, reason + " (fallback: first layout with title)")
    return pick_index(0, reason + " (fallback: first layout)")


# ---------------------------------------------------------------------------
# slide filling helpers
# ---------------------------------------------------------------------------


def _content_placeholders(slide):
    out = []
    for shp in slide.placeholders:
        try:
            t = shp.placeholder_format.type
        except Exception:
            continue
        if t in FOOTER_TYPES:
            continue
        if t in TITLE_TYPES or t in (PP_PLACEHOLDER.CENTER_TITLE,):
            continue
        out.append(shp)
    return out


def _is_title_ph(shp) -> bool:
    try:
        return shp.placeholder_format.type in TITLE_TYPES
    except Exception:
        return False


def _is_picture_ph(shp) -> bool:
    try:
        return shp.placeholder_format.type == PP_PLACEHOLDER.PICTURE
    except Exception:
        return False


def _set_text(shape, items_or_text, clear=True):
    tf = shape.text_frame
    tf.word_wrap = True
    if clear:
        tf.clear()
    if isinstance(items_or_text, str):
        items = [{"text": items_or_text, "level": 0}]
    else:
        items = items_or_text
    first = True
    for item in items:
        text = normalize_ws(item.get("text") if isinstance(item, dict) else str(item))
        if not text:
            continue
        p = tf.paragraphs[0] if first else tf.add_paragraph()
        first = False
        try:
            p.level = min(4, max(0, int(item.get("level", 0) if isinstance(item, dict) else 0)))
        except Exception:
            pass
        run = p.add_run()
        run.text = text
    return tf


def _apply_font_scale(shape, slide, profile, factor, min_pt, measurer, max_iters=8, purpose="auto_fit"):
    """Scale down text runs until the estimated height fits.
    The floor is the configured minimum, but never above a template's own inherited size
    (template wins over generic defaults). Returns (overrides, estimate)."""
    overrides = []
    est = estimate_text_frame_height(shape, slide, measurer, profile)
    if factor < 0.999:
        for p in shape.text_frame.paragraphs:
            for r in p.runs:
                st = run_style(r, p, shape, slide, profile)
                floor = min(min_pt, st["size_pt"])
                new = max(floor, round(st["size_pt"] * factor * 2) / 2.0)
                if new < st["size_pt"] - 0.05:
                    r.font.size = Pt(new)
                    overrides.append({"shape": shape.name, "kind": "font_scale", "purpose": purpose,
                                      "from_pt": round(st["size_pt"], 2), "to_pt": new})
        est = estimate_text_frame_height(shape, slide, measurer, profile)
    it = 0
    while est["required_pt"] > est["available_pt"] * 0.985 and it < max_iters:
        changed = False
        for p in shape.text_frame.paragraphs:
            for r in p.runs:
                st = run_style(r, p, shape, slide, profile)
                cur = st["size_pt"]
                floor = min(min_pt, cur) if not st.get("explicit_size") else min_pt
                if cur <= floor + 0.01:
                    continue
                new = max(floor, round(cur * 0.92 * 2) / 2.0)
                if new < cur - 0.05:
                    r.font.size = Pt(new)
                    overrides.append({"shape": shape.name, "kind": "auto_fit_step", "purpose": purpose,
                                      "from_pt": round(cur, 2), "to_pt": new})
                    changed = True
        it += 1
        if not changed:
            break
        est = estimate_text_frame_height(shape, slide, measurer, profile)
    return overrides, est


def _remove_shape(shape):
    el = shape.element
    parent = el.getparent()
    if parent is not None:
        parent.remove(el)


def _shape_id_max(slide) -> int:
    mx = 0
    for el in slide.shapes._spTree.iter(qn("p:cNvPr")):
        try:
            mx = max(mx, int(el.get("id") or 0))
        except ValueError:
            pass
    return mx


def add_inherited_footer_fields(slide, layout, slide_index: int) -> list[dict]:
    """Clone footer/date/slide-number placeholders from the layout (python-pptx skips them)."""
    added = []
    existing_types = set()
    for shp in slide.placeholders:
        try:
            existing_types.add(shp.placeholder_format.type)
        except Exception:
            pass
    next_id = _shape_id_max(slide) + 1
    spTree = slide.shapes._spTree
    for lph in layout.placeholders:
        try:
            t = lph.placeholder_format.type
        except Exception:
            continue
        if t not in FOOTER_TYPES or t in existing_types:
            continue
        txt = shape_text(lph).strip()
        has_fld = bool(lph.element.findall(".//a:fld", NSMAP))
        if t == PP_PLACEHOLDER.DATE and not txt and not has_fld:
            continue
        el = copy.deepcopy(lph.element)
        cNvPr = el.find(".//p:cNvPr", NSMAP)
        if cNvPr is not None:
            cNvPr.set("id", str(next_id))
            next_id += 1
        if t == PP_PLACEHOLDER.SLIDE_NUMBER:
            txbody = el.find("p:txBody", NSMAP)
            if txbody is not None:
                bodyPr = txbody.find("a:bodyPr", NSMAP)
                for child in list(txbody):
                    if child.tag != qn("a:bodyPr"):
                        txbody.remove(child)
                p = etree.SubElement(txbody, qn("a:p"))
                fld = etree.SubElement(p, qn("a:fld"))
                # Deterministic GUID per slide index: keeps rebuilt decks byte-reproducible.
                det = uuid.uuid5(uuid.NAMESPACE_URL, f"academic-ppt-adaptation/slidenum/{slide_index}")
                fld.set("id", "{" + str(det).upper() + "}")
                fld.set("type", "slidenum")
                rPr = etree.SubElement(fld, qn("a:rPr"))
                rPr.set("lang", "en-US")
                t_el = etree.SubElement(fld, qn("a:t"))
                t_el.text = str(slide_index)
        ext = spTree.find("p:extLst", NSMAP)
        if ext is not None:
            ext.addprevious(el)
        else:
            spTree.append(el)
        added.append({"type": ph_type_name(t), "idx": ph_idx(lph)})
        existing_types.add(t)
    return added


def _topic_area(slide, layout, profile) -> dict:
    """Content region in EMU below the title and within the safe area."""
    W = int(slide.part.package.presentation_part.presentation.slide_width)
    H = int(slide.part.package.presentation_part.presentation.slide_height)
    safe = (profile or {}).get("safe_area") or {"left": 0.5, "top": 0.5,
                                                 "right": W / EMU_PER_INCH - 0.5, "bottom": H / EMU_PER_INCH - 0.5}
    title = slide.shapes.title
    title_bottom = safe.get("top", 0.5)
    if title is not None:
        box = shape_box_emu(title, slide)
        if box:
            title_bottom = max(title_bottom, (box[1] + box[3]) / EMU_PER_INCH)
    left = safe.get("left", 0.5) * EMU_PER_INCH
    right = safe.get("right", W / EMU_PER_INCH - 0.5) * EMU_PER_INCH
    top = (title_bottom + 0.12) * EMU_PER_INCH
    bottom = min(H - 0.25 * EMU_PER_INCH, safe.get("bottom", H / EMU_PER_INCH - 0.5) * EMU_PER_INCH)
    if bottom <= top + 0.5 * EMU_PER_INCH:
        bottom = H - 0.25 * EMU_PER_INCH
    return {"left": int(left), "top": int(top), "width": int(max(1, right - left)), "height": int(max(1, bottom - top))}


def _image_px(path) -> tuple[int, int] | None:
    try:
        from PIL import Image
        with Image.open(path) as im:
            return im.size
    except Exception:
        return None


def _contain_rect(area, px):
    l, t, w, h = area["left"], area["top"], area["width"], area["height"]
    if not px:
        return {"left": l, "top": t, "width": w, "height": h, "mode": "fill"}
    iw, ih = px
    aspect = iw / ih
    box_aspect = w / h
    if aspect >= box_aspect:
        nw = w
        nh = int(round(w / aspect))
    else:
        nh = h
        nw = int(round(h * aspect))
    nl = l + (w - nw) // 2
    nt = t + (h - nh) // 2
    return {"left": int(nl), "top": int(nt), "width": int(nw), "height": int(nh), "mode": "contain"}


def _insert_picture(slide, visual, area, picture_ph, profile, caption_size_pt=11.0):
    """Insert a picture in area (contain/crop). Returns (shape, caption_shape, record)."""
    path = visual.get("_resolved_path")
    if not path or not Path(path).exists():
        return None, None, {"status": "missing_image", "reference": visual.get("reference")}
    px = _image_px(path)
    mode = visual.get("mode", "contain")
    if mode not in ("contain", "crop"):
        mode = "contain"
    shape = None
    if picture_ph is not None:
        try:
            shape = picture_ph.insert_picture(str(path))
        except Exception:
            shape = slide.shapes.add_picture(str(path), area["left"], area["top"])
    else:
        shape = slide.shapes.add_picture(str(path), area["left"], area["top"], width=area["width"], height=area["height"])
    if mode == "contain":
        rect = _contain_rect(area, px)
        shape.left, shape.top, shape.width, shape.height = rect["left"], rect["top"], rect["width"], rect["height"]
        try:
            shape.crop_left = shape.crop_right = shape.crop_top = shape.crop_bottom = 0.0
        except Exception:
            pass
    else:
        shape.left, shape.top, shape.width, shape.height = area["left"], area["top"], area["width"], area["height"]
        # crop fractions preserve aspect without distortion
        if px:
            iw, ih = px
            img_aspect = iw / ih
            box_aspect = area["width"] / area["height"]
            cl = cr = ct = cb = 0.0
            if img_aspect > box_aspect:
                excess = 1.0 - box_aspect / img_aspect
                cl = cr = excess / 2.0
            elif img_aspect < box_aspect:
                excess = 1.0 - img_aspect / box_aspect
                ct = cb = excess / 2.0
            try:
                shape.crop_left, shape.crop_right, shape.crop_top, shape.crop_bottom = cl, cr, ct, cb
            except Exception:
                pass
    # caption textbox below the image if space remains
    cap_shape = None
    caption = normalize_ws(visual.get("caption") or "")
    if caption:
        bottom = int(shape.top + shape.height)
        avail_h = int(area["top"] + area["height"] - bottom)
        if avail_h > int(0.28 * EMU_PER_INCH):
            cap_h = min(int(0.45 * EMU_PER_INCH), avail_h)
            cap_shape = slide.shapes.add_textbox(area["left"], bottom + Inches(0.04),
                                                 area["width"], cap_h)
            cap_shape.name = "Figure Caption"
            tf = cap_shape.text_frame
            tf.word_wrap = True
            tf.margin_left = tf.margin_right = Inches(0.02)
            tf.margin_top = tf.margin_bottom = Inches(0.01)
            p = tf.paragraphs[0]
            run = p.add_run()
            run.text = f"{visual.get('reference', '')}: {caption}" if visual.get("reference") not in caption else caption
            run.font.size = Pt(caption_size_pt)
    rec = {"status": "placed", "reference": visual.get("reference"), "mode": mode,
           "box_in": box_inches((shape.left, shape.top, shape.width, shape.height)),
           "px": list(px) if px else None, "image": visual.get("image") or Path(path).name,
           "caption_added": bool(cap_shape)}
    return shape, cap_shape, rec


def _normalize_zip_timestamps(path):
    """Rewrite the PPTX zip with fixed entry timestamps so identical content => identical bytes."""
    import zipfile
    path = Path(path)
    tmp = path.with_name(path.stem + ".norm" + path.suffix)
    with zipfile.ZipFile(path, "r") as zin, zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            zi = zipfile.ZipInfo(item.filename, date_time=(1980, 1, 1, 0, 0, 0))
            zi.compress_type = item.compress_type
            zi.external_attr = item.external_attr
            zi.internal_attr = item.internal_attr
            zi.create_system = item.create_system
            zout.writestr(zi, zin.read(item.filename))
    tmp.replace(path)


def _resolve_image(image: str | None, plan_path: Path | None, analysis_dir: Path | None, extra_dirs) -> str | None:
    if not image:
        return None
    p = Path(image)
    candidates = [p]
    if not p.is_absolute():
        for base in [plan_path.parent if plan_path else None, analysis_dir, *extra_dirs]:
            if base:
                candidates.append(Path(base) / p)
                candidates.append(Path(base) / "figures" / p.name)
    for c in candidates:
        if c and c.exists():
            return str(c.resolve())
    return None


def build_deck(template_path, plan_path, profile_path, output_path, evidence_path=None,
               analysis_dir=None, task_config_path=None, build_manifest_path=None,
               script_out=None, extra_image_dirs=()) -> dict:
    template_path = Path(template_path)
    plan_path = Path(plan_path)
    out_path = Path(output_path)
    out_path.parent.mkdir(parents=True, exist_ok=True)
    plan = read_json(plan_path)
    profile = read_json(profile_path) if profile_path and Path(profile_path).exists() else None
    evidence_db = read_json(evidence_path) if evidence_path and Path(evidence_path).exists() else {}
    task_config = read_json(task_config_path) if task_config_path and Path(task_config_path).exists() else {}
    limits = task_config.get("limits") or {}
    min_body_pt = float(limits.get("min_body_pt", (profile or {}).get("config_defaults", {}).get("min_body_pt", 16.0)))
    min_title_pt = float(limits.get("min_title_pt", (profile or {}).get("config_defaults", {}).get("min_title_pt", 24.0)))
    analysis_dir = Path(analysis_dir) if analysis_dir else plan_path.parent
    resolver = FontResolver()
    measurer = FontMeasurer(resolver)

    prs = Presentation(str(template_path))
    removed = delete_all_slides(prs)
    slide_records = []
    overrides = []

    for sindex, spec in enumerate(plan.get("slides", []), 1):
        layout, layout_rationale = select_layout(prs, profile, spec)
        slide = prs.slides.add_slide(layout)
        rec = {"index": sindex, "slide_id": spec.get("slide_id", sindex), "role": spec.get("role"),
               "title": spec.get("title"), "layout_name": layout.name,
               "layout_part": str(layout.part.partname), "layout_rationale": layout_rationale,
               "layout_adaptations": [], "auto_fit": [], "visuals": [], "warnings": []}

        # --- title -------------------------------------------------------
        title_shape = slide.shapes.title
        title_text = normalize_ws(spec.get("title") or "")
        title_scale = float((spec.get("layout_requirements") or {}).get("title_scale") or 1.0)
        if title_shape is not None:
            _set_text(title_shape, title_text)
            ov, est = _apply_font_scale(title_shape, slide, profile, title_scale, min_title_pt, measurer, purpose="title_fit")
            for o in ov:
                o["slide"] = sindex
                o["reason"] = "title_scale_from_plan" if o["kind"] == "font_scale" else "title_overflow_auto_fit"
            overrides += ov
            rec["auto_fit"] += ov
            rec["title_height_estimate"] = {"required_pt": est["required_pt"], "available_pt": est["available_pt"]}
        else:
            rec["warnings"].append("layout has no title placeholder; title not placed")

        # --- content placeholders -------------------------------------------------------
        content_phs = _content_placeholders(slide)
        pic_phs = [p for p in content_phs if _is_picture_ph(p)]
        text_phs = [p for p in content_phs if not _is_picture_ph(p)]
        content_items = [c for c in (spec.get("content") or []) if normalize_ws(c.get("text", ""))]
        visuals = list(spec.get("visuals") or [])
        visuals_for_use = []
        for v in visuals:
            v2 = dict(v)
            v2["_resolved_path"] = _resolve_image(v.get("image"), plan_path, analysis_dir, extra_image_dirs)
            if not v2["_resolved_path"]:
                # try to find figure by reference in evidence db figures
                for f in evidence_db.get("figures", []):
                    if f.get("id") == v.get("reference") and f.get("image"):
                        v2["_resolved_path"] = _resolve_image(f["image"], plan_path, analysis_dir, extra_image_dirs)
                        break
            visuals_for_use.append(v2)
        usable_visuals = [v for v in visuals_for_use if v.get("_resolved_path")]
        for v in visuals_for_use:
            if not v.get("_resolved_path"):
                rec["warnings"].append(f"visual '{v.get('reference')}' has no usable image file")
                rec["visuals"].append({"status": "missing_image", "reference": v.get("reference")})

        columns = int((spec.get("layout_requirements") or {}).get("columns") or 1)
        filled_text_phs = []
        image_area = None
        picture_ph_used = None

        # If picture placeholder exists and a visual exists, give it the picture area.
        if pic_phs and usable_visuals:
            picture_ph_used = pic_phs[0]
            try:
                image_area = {"left": int(picture_ph_used.left), "top": int(picture_ph_used.top),
                              "width": int(picture_ph_used.width), "height": int(picture_ph_used.height)}
            except Exception:
                image_area = None
        if text_phs:
            # split content across text placeholders
            if len(text_phs) >= 2 and content_items:
                if columns >= 2 or len(content_items) > 3:
                    mid = (len(content_items) + 1) // 2
                    groups = [content_items[:mid], content_items[mid:]]
                    # if a visual is present, second placeholder becomes the image area when not a picture ph
                    if usable_visuals and not picture_ph_used and len(text_phs) == 2:
                        groups = [[], content_items]
                        groups[0] = content_items
                        image_area = {"left": int(text_phs[1].left), "top": int(text_phs[1].top),
                                      "width": int(text_phs[1].width), "height": int(text_phs[1].height)}
                        _remove_shape(text_phs[1])
                        rec["layout_adaptations"].append("second content placeholder converted to image area (recorded)")
                    for ph, grp in zip(text_phs, groups):
                        if not grp:
                            continue
                        _set_text(ph, grp)
                        filled_text_phs.append(ph)
                else:
                    _set_text(text_phs[0], content_items)
                    filled_text_phs.append(text_phs[0])
            elif content_items:
                _set_text(text_phs[0], content_items)
                filled_text_phs.append(text_phs[0])
            # If there are two text placeholders but content is small, second stays empty -> removed below.
        elif content_items:
            # No usable text placeholder on this layout (e.g. Title Only / picture-only layouts).
            # Planned content must never be dropped silently: fall back to a controlled text box
            # in the safe content region and record the adaptation. If a picture placeholder will
            # take part of the region, narrow the text box so both fit without overlapping.
            area = _topic_area(slide, layout, profile)
            if picture_ph_used is not None:
                try:
                    gap = int(0.18 * EMU_PER_INCH)
                    pl, pt = int(picture_ph_used.left), int(picture_ph_used.top)
                    if pl >= area["left"] + area["width"] * 0.35:
                        area["width"] = max(int(2.0 * EMU_PER_INCH), pl - gap - area["left"])
                    elif pt >= area["top"] + area["height"] * 0.35:
                        area["height"] = max(int(1.2 * EMU_PER_INCH), pt - gap - area["top"])
                except Exception:
                    pass
            tb = slide.shapes.add_textbox(area["left"], area["top"], area["width"], area["height"])
            tb.name = "Body Text Fallback"
            _set_text(tb, content_items)
            filled_text_phs.append(tb)
            rec["layout_adaptations"].append("no body placeholder on layout; text box added in safe content area")

        # If picture placeholder exists but no visual -> remove it later
        # Image layout when no picture placeholder and a visual exists:
        if usable_visuals and not picture_ph_used:
            if filled_text_phs and not image_area:
                # shrink the first filled text placeholder to ~55% width, image on right
                body = filled_text_phs[0]
                box = shape_box_emu(body, slide)
                if box:
                    l, t, w, h = box
                    gap = int(0.18 * EMU_PER_INCH)
                    text_w = int(w * 0.55)
                    # Set all four geometry values explicitly: the placeholder inherited its
                    # xfrm from the layout, so a partial set would leave cy/off unset in PPTX.
                    body.left = Emu(l)
                    body.top = Emu(t)
                    body.width = Emu(text_w)
                    body.height = Emu(h)
                    image_area = {"left": l + text_w + gap, "top": t, "width": w - text_w - gap, "height": h}
                    rec["layout_adaptations"].append("text placeholder narrowed to 55% and image placed in remaining right column")
            elif not image_area:
                image_area = _topic_area(slide, layout, profile)
            if image_area is None:
                image_area = _topic_area(slide, layout, profile)

        # auto-fit body text
        body_scale = float((spec.get("layout_requirements") or {}).get("font_scale") or 1.0)
        for idx_ph, ph in enumerate(filled_text_phs):
            ov, est = _apply_font_scale(ph, slide, profile, body_scale, min_body_pt, measurer, purpose="body_fit")
            for o in ov:
                o["slide"] = sindex
                o["reason"] = "font_scale_from_plan" if o["kind"] == "font_scale" else "body_overflow_auto_fit"
            overrides += ov
            rec["auto_fit"] += ov
            rec.setdefault("body_height_estimates", []).append(
                {"shape": ph.name, "required_pt": est["required_pt"], "available_pt": est["available_pt"]})

        # --- visuals ---------------------------------------------------------------
        if usable_visuals and image_area:
            first = usable_visuals[0]
            # If the layout is "Picture with Caption" and body is empty, put caption in the body placeholder.
            if not content_items and text_phs and first.get("caption"):
                try:
                    _set_text(text_phs[0], [{"text": f"{first.get('reference','')}: {first['caption']}", "level": 0}])
                    filled_text_phs.append(text_phs[0])
                except Exception:
                    pass
            shape, cap_shape, vrec = _insert_picture(slide, first, image_area, picture_ph_used, profile)
            rec["visuals"].append(vrec)
            if cap_shape is not None:
                overrides.append({"slide": sindex, "shape": cap_shape.name, "kind": "font_size",
                                  "purpose": "figure_caption", "to_pt": 11.0,
                                  "reason": "figure caption below image; smaller than body floor by design"})
            # extra visuals beyond picture placeholder: place alongside/stacked? record warning (plan should split)
            for extra in usable_visuals[1:]:
                rec["warnings"].append(f"additional visual '{extra.get('reference')}' skipped; one visual per slide is supported, split the slide")
            if picture_ph_used is not None:
                rec["visuals"][-1]["placeholder"] = True
        elif pics := [p for p in content_phs if _is_picture_ph(p)]:
            pass

        # --- remove unused empty placeholders (not footer/date/slnum) ------------------------------
        used_els = []
        if title_shape is not None:
            used_els.append(title_shape.element)
        for ph in filled_text_phs:
            if getattr(ph, "element", None) is not None:
                used_els.append(ph.element)
        if pic_phs and usable_visuals:
            used_els.append(pic_phs[0].element)
        for shp in list(slide.placeholders):
            try:
                t = shp.placeholder_format.type
            except Exception:
                continue
            if t in FOOTER_TYPES:
                continue
            if any(shp.element is u for u in used_els):
                continue
            txt = shape_text(shp).strip()
            if not txt:
                _remove_shape(shp)

        # --- footer / slide number fields --------------------------------------------
        rec["footer_fields_added"] = add_inherited_footer_fields(slide, layout, sindex)

        # --- speaker notes ---------------------------------------------------------
        notes = spec.get("speaker_notes") or {}
        script = normalize_ws(notes.get("script") if isinstance(notes, dict) else str(notes))
        if script:
            ns = slide.notes_slide
            ns.notes_text_frame.text = script
        rec["notes_chars"] = len(script)

        rec["info"] = layout_info(slide)
        rec["shapes_after_build"] = [{"name": shp.name, "type": str(shp.shape_type)} for shp in slide.shapes]
        slide_records.append(rec)

    prs.save(str(out_path))
    _normalize_zip_timestamps(out_path)

    manifest = {
        "deck": out_path.name,
        "deck_sha256": sha256_file(out_path),
        "template": template_path.name,
        "template_sha256": sha256_file(template_path),
        "plan": plan_path.name,
        "plan_sha256": sha256_file(plan_path),
        "removed_template_slides": removed,
        "slide_count": len(slide_records),
        "slides": slide_records,
        "overrides": overrides,
    }
    manifest_path = Path(build_manifest_path) if build_manifest_path else out_path.with_suffix(".build.json")
    write_json(manifest_path, manifest)

    if script_out:
        lines = [f"# Speaker script — {plan.get('meta', {}).get('paper_title', '')}", ""]
        lines.append("> Notes are taken from the slide plan. Verify every number against the evidence database before presenting.")
        lines.append("")
        for s, spec in zip(slide_records, plan.get("slides", [])):
            lines += [f"## Slide {s['index']}: {spec.get('title', '')}", "", (spec.get("speaker_notes") or {}).get("script", "") or "(no notes)", ""]
        write_text(script_out, "\n".join(lines))

    return {"manifest": manifest, "manifest_path": str(manifest_path), "output": str(out_path)}


def main(argv=None) -> int:
    ap = argparse.ArgumentParser(description="Build deck by cloning the template and filling native placeholders.")
    ap.add_argument("--template", required=True)
    ap.add_argument("--plan", required=True)
    ap.add_argument("--profile", help="template_profile.json")
    ap.add_argument("--evidence", help="evidence_database.json")
    ap.add_argument("--analysis-dir", help="directory containing figures/ (default: plan directory)")
    ap.add_argument("--config", help="task_config.json")
    ap.add_argument("--output", required=True, help="output .pptx path")
    ap.add_argument("--build-manifest", help="output build manifest path")
    ap.add_argument("--script-out", help="speaker_script.md output path")
    args = ap.parse_args(argv)
    res = build_deck(args.template, args.plan, args.profile, args.output, args.evidence,
                     args.analysis_dir, args.config, args.build_manifest, args.script_out)
    m = res["manifest"]
    print(f"build_deck ok: slides={m['slide_count']} removed_template_slides={len(m['removed_template_slides'])} "
          f"overrides={len(m['overrides'])} output={res['output']}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
