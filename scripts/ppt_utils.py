#!/usr/bin/env python3
"""PPTX / OOXML inspection helpers (geometry, placeholders, effective styles)."""
from __future__ import annotations

import math
import re
from pathlib import Path

from lxml import etree
from pptx.enum.shapes import MSO_SHAPE_TYPE, PP_PLACEHOLDER
from pptx.util import Emu

from common import has_cjk

EMU_PER_INCH = 914400
EMU_PER_PT = 12700

A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"
P_NS = "http://schemas.openxmlformats.org/presentationml/2006/main"
R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
NSMAP = {"a": A_NS, "p": P_NS, "r": R_NS}

PH_TYPE_NAMES = {v: k for k, v in vars(PP_PLACEHOLDER).items() if not k.startswith("_") and isinstance(v, int)}


def qn(tag: str) -> str:
    prefix, local = tag.split(":")
    return f"{{{NSMAP[prefix]}}}{local}"


def ph_type_name(ph_type) -> str:
    if ph_type is None:
        return "NONE"
    return PH_TYPE_NAMES.get(ph_type, str(ph_type)).replace("PP_PLACEHOLDER.", "")


def is_placeholder(shape) -> bool:
    try:
        return bool(shape.is_placeholder)
    except Exception:
        return False


def ph_idx(shape):
    try:
        return shape.placeholder_format.idx if is_placeholder(shape) else None
    except Exception:
        return None


def iter_shapes(shapes, _parent=None):
    for shp in shapes:
        yield shp, _parent
        if shp.shape_type == MSO_SHAPE_TYPE.GROUP:
            try:
                yield from iter_shapes(shp.shapes, shp)
            except Exception:
                pass


def shape_text(shape) -> str:
    try:
        if getattr(shape, "has_text_frame", False):
            return "\n".join(p.text for p in shape.text_frame.paragraphs)
    except Exception:
        pass
    try:
        if getattr(shape, "has_table", False) and shape.has_table:
            rows = []
            for row in shape.table.rows:
                rows.append(" | ".join(c.text for c in row.cells))
            return "\n".join(rows)
    except Exception:
        pass
    return ""


def slide_title_shape(slide):
    try:
        return slide.shapes.title
    except Exception:
        return None


def slide_title_text(slide) -> str:
    t = slide_title_shape(slide)
    if t is not None:
        txt = shape_text(t).strip()
        if txt:
            return txt
    # fallback: first placeholder with title type
    for shp, _ in iter_shapes(slide.shapes):
        try:
            if is_placeholder(shp) and shp.placeholder_format.type in (
                    PP_PLACEHOLDER.TITLE, PP_PLACEHOLDER.CENTER_TITLE):
                txt = shape_text(shp).strip()
                if txt:
                    return txt
        except Exception:
            continue
    return ""


def slide_all_text(slide, include_notes: bool = False) -> str:
    parts = []
    for shp, _ in iter_shapes(slide.shapes):
        txt = shape_text(shp)
        if txt:
            parts.append(txt)
    if include_notes:
        txt = slide_notes_text(slide)
        if txt:
            parts.append(txt)
    return "\n".join(parts)


def slide_notes_text(slide) -> str:
    try:
        if slide.has_notes_slide:
            ns = slide.notes_slide
            if ns.notes_text_frame is not None:
                return ns.notes_text_frame.text or ""
            parts = []
            for shp in ns.shapes:
                if shp.has_text_frame and ph_idx(shp) == 1:
                    parts.append(shp.text_frame.text)
            return "\n".join(parts)
    except Exception:
        pass
    return ""


def find_layout_placeholder(layout, ph) -> object | None:
    """Match a layout placeholder by idx first, then by type."""
    idx = ph.get("idx")
    ptype = ph.get("type")
    cands = list(layout.placeholders)
    if idx is not None:
        for p in cands:
            try:
                if p.element.ph.get("idx") == idx:
                    return p
            except Exception:
                continue
    for p in cands:
        try:
            if ptype and p.element.ph.get("type") == ptype:
                return p
        except Exception:
            continue
    return None


def placeholder_chain(shape, slide) -> list:
    """Return [layout placeholder, master placeholder] for a slide placeholder."""
    if not is_placeholder(shape):
        return []
    layout = slide.slide_layout
    lp = find_layout_placeholder(layout, shape.element.ph)
    chain = [lp]
    if lp is not None:
        mp = find_layout_placeholder(layout.slide_master, lp.element.ph)
        chain.append(mp)
    return [x for x in chain if x is not None]


def _box_of(obj):
    l, t, w, h = obj.left, obj.top, obj.width, obj.height
    if None in (l, t, w, h):
        raise ValueError("geometry incomplete")
    return int(l), int(t), int(w), int(h)


def shape_box_emu(shape, slide=None):
    """Resolve shape geometry in EMU, falling back to layout placeholder."""
    try:
        return _box_of(shape)
    except Exception:
        pass
    if slide is not None:
        for ph in placeholder_chain(shape, slide):
            try:
                return _box_of(ph)
            except Exception:
                continue
    # last resort: zeros (flagged by caller as unresolvable)
    return None


def box_inches(box) -> dict | None:
    if not box:
        return None
    l, t, w, h = box
    return {"left": round(l / EMU_PER_INCH, 4), "top": round(t / EMU_PER_INCH, 4),
            "width": round(w / EMU_PER_INCH, 4), "height": round(h / EMU_PER_INCH, 4),
            "right": round((l + w) / EMU_PER_INCH, 4), "bottom": round((t + h) / EMU_PER_INCH, 4)}


def rect_intersection(a, b) -> float:
    x1 = max(a["left"], b["left"])
    y1 = max(a["top"], b["top"])
    x2 = min(a["right"], b["right"])
    y2 = min(a["bottom"], b["bottom"])
    return max(0.0, x2 - x1) * max(0.0, y2 - y1)


def rect_area(a) -> float:
    return max(0.0, a["right"] - a["left"]) * max(0.0, a["bottom"] - a["top"])


# ---------------------------------------------------------------------------
# XML style resolution
# ---------------------------------------------------------------------------


def _first_attr(el, path, attr):
    if el is None:
        return None
    hit = el.find(path, NSMAP)
    if hit is not None and hit.get(attr):
        return hit.get(attr)
    return None


def _lvl(n: int) -> int:
    return max(1, min(9, int(n or 0) + 1))


def theme_fonts(profile: dict | None) -> dict:
    t = (profile or {}).get("theme", {}).get("fonts", {}) if profile else {}
    major = t.get("major", {}) if isinstance(t.get("major"), dict) else {"latin": "Calibri", "ea": ""}
    minor = t.get("minor", {}) if isinstance(t.get("minor"), dict) else {"latin": "Calibri", "ea": ""}
    return {
        "mj-lt": major.get("latin") or "Calibri", "mj-ea": major.get("ea") or major.get("latin") or "Calibri",
        "mn-lt": minor.get("latin") or "Calibri", "mn-ea": minor.get("ea") or minor.get("latin") or "Calibri",
    }


def resolve_theme_face(face: str | None, profile: dict | None) -> str | None:
    if not face:
        return None
    f = str(face)
    if f.startswith("+"):
        key = f[1:].lower()
        fonts = theme_fonts(profile)
        if key in fonts:
            return fonts[key]
        if key.endswith("-ea") and key[:3] in ("mj", "mn"):
            return fonts.get(("mj" if key.startswith("mj") else "mn") + "-lt", "Calibri")
        if key.endswith("-lt"):
            return fonts.get("mn-lt", "Calibri")
    return f


def _lst_style(txbody, lvl: int, kind: str = "defRPr"):
    if txbody is None:
        return None
    return txbody.find(f"a:lstStyle/a:lvl{lvl}pPr/a:{kind}", NSMAP)


def _txstyle(master_txstyles, ph_type: str | None, lvl: int, kind: str = "defRPr"):
    if master_txstyles is None:
        return None
    if ph_type in ("TITLE", "CENTER_TITLE", "VERTICAL_TITLE"):
        node = master_txstyles.find("p:titleStyle", NSMAP)
    elif ph_type in ("BODY", "OBJECT", "SUBTITLE", "VERTICAL_BODY", "VERTICAL_OBJECT", "MEDIA", "PICTURE", "TABLE", "CHART"):
        node = master_txstyles.find("p:bodyStyle", NSMAP)
    else:
        node = master_txstyles.find("p:otherStyle", NSMAP)
    if node is None:
        node = master_txstyles.find("p:bodyStyle", NSMAP)
    if node is None:
        return None
    return node.find(f"a:lvl{lvl}pPr/a:{kind}", NSMAP)


def _style_sources(shape, slide, lvl: int):
    """Return defRPr-like candidate elements ordered by specificity."""
    out = []
    txbody = shape.element.find("p:txBody", NSMAP) if hasattr(shape, "element") else None
    if txbody is not None:
        d = _lst_style(txbody, lvl)
        if d is not None:
            out.append(d)
    ph_type = None
    if slide is not None and is_placeholder(shape):
        try:
            ph_type = ph_type_name(shape.placeholder_format.type)
        except Exception:
            ph_type = None
        for ph in placeholder_chain(shape, slide):
            body = ph.element.find("p:txBody", NSMAP)
            d = _lst_style(body, lvl)
            if d is not None:
                out.append(d)
        try:
            master = slide.slide_layout.slide_master
            txstyles = master.element.find("p:txStyles", NSMAP)
            d = _txstyle(txstyles, ph_type, lvl)
            if d is not None:
                out.append(d)
            # master placeholder body list style
            mp = placeholder_chain(shape, slide)[-1] if placeholder_chain(shape, slide) else None
            if mp is not None:
                d = _lst_style(mp.element.find("p:txBody", NSMAP), lvl)
                if d is not None:
                    out.append(d)
        except Exception:
            pass
    else:
        try:
            master = slide.slide_layout.slide_master
            txstyles = master.element.find("p:txStyles", NSMAP)
            d = _txstyle(txstyles, "OTHER", lvl)
            if d is not None:
                out.append(d)
        except Exception:
            pass
    return out


def _get_sz(el):
    if el is not None and el.get("sz"):
        try:
            return int(el.get("sz")) / 100.0
        except ValueError:
            return None
    return None


def _get_face(el, tag):
    if el is None:
        return None
    node = el.find(f"a:{tag}", NSMAP)
    if node is not None and node.get("typeface"):
        return node.get("typeface")
    return None


def _get_color(el):
    if el is None:
        return None
    sf = el.find("a:solidFill", NSMAP)
    if sf is None:
        return None
    srgb = sf.find("a:srgbClr", NSMAP)
    if srgb is not None and srgb.get("val"):
        return {"type": "srgb", "value": srgb.get("val").upper()}
    scheme = sf.find("a:schemeClr", NSMAP)
    if scheme is not None and scheme.get("val"):
        return {"type": "scheme", "value": scheme.get("val")}
    sysc = sf.find("a:sysClr", NSMAP)
    if sysc is not None and sysc.get("lastClr"):
        return {"type": "sys", "value": sysc.get("lastClr").upper()}
    return None


def shape_default_size(shape, slide, lvl: int = 0) -> float:
    """Default font size (pt) for a shape/paragraph level from layout/master or fallback."""
    for src in _style_sources(shape, slide, _lvl(lvl)):
        sz = _get_sz(src)
        if sz:
            return sz
    try:
        if shape.width and shape.height:
            # heuristic default: title-like placeholders 32pt, body 18pt
            if slide is not None and is_placeholder(shape):
                t = ph_type_name(shape.placeholder_format.type)
                if "TITLE" in t:
                    return 32.0
    except Exception:
        pass
    return 18.0


def shape_default_font(shape, slide, lvl: int = 0, profile: dict | None = None, cjk: bool = False) -> str:
    tag = "ea" if cjk else "latin"
    for src in _style_sources(shape, slide, _lvl(lvl)):
        face = _get_face(src, tag) or _get_face(src, "latin")
        if face:
            return resolve_theme_face(face, profile) or "Calibri"
    fonts = theme_fonts(profile)
    ph_type = ""
    if slide is not None and is_placeholder(shape):
        try:
            ph_type = ph_type_name(shape.placeholder_format.type)
        except Exception:
            pass
    if "TITLE" in ph_type:
        return fonts["mj-ea"] if cjk else fonts["mj-lt"]
    return fonts["mn-ea"] if cjk else fonts["mn-lt"]


def run_style(run, paragraph, shape, slide, profile: dict | None = None) -> dict:
    """Effective font size / latin / ea / color for a run, with inheritance."""
    lvl = _lvl(paragraph.level if paragraph is not None else 0)
    rPr = run._r.find("a:rPr", NSMAP) if hasattr(run, "_r") else None
    pPr = paragraph._p.find("a:pPr", NSMAP) if paragraph is not None and hasattr(paragraph, "_p") else None
    p_def = pPr.find("a:defRPr", NSMAP) if pPr is not None else None
    candidates = [rPr, p_def] + _style_sources(shape, slide, lvl)

    size = None
    latin = ea = color = None
    color_source = None
    for i, src in enumerate(candidates):
        if src is None:
            continue
        if size is None:
            size = _get_sz(src)
        if latin is None:
            latin = _get_face(src, "latin")
        if ea is None:
            ea = _get_face(src, "ea")
        if color is None:
            c = _get_color(src)
            if c:
                color = c
                color_source = "run" if i == 0 else ("paragraph" if i == 1 else "inherited")
    # python-pptx direct font.size fallback (handles attributes we didn't parse)
    if size is None:
        try:
            size = paragraph.runs[0].font.size.pt if paragraph and paragraph.runs and paragraph.runs[0].font.size else None
        except Exception:
            size = None
    if size is None:
        size = shape_default_size(shape, slide, paragraph.level if paragraph is not None else 0)
    if latin is None:
        latin = theme_fonts(profile)["mn-lt"]
    if ea is None:
        ea = theme_fonts(profile)["mn-ea"]
    latin = resolve_theme_face(latin, profile)
    ea = resolve_theme_face(ea, profile)
    return {
        "size_pt": float(size), "latin": latin, "ea": ea,
        "color": color, "color_source": color_source,
        "explicit_size": bool(rPr is not None and rPr.get("sz")),
        "explicit_latin": bool(rPr is not None and _get_face(rPr, "latin")),
        "explicit_ea": bool(rPr is not None and _get_face(rPr, "ea")),
        "explicit_color": bool(rPr is not None and _get_color(rPr)),
    }


def paragraph_text_runs(paragraph):
    runs = list(paragraph.runs)
    if not runs:
        # empty run-like object is not needed; return single text
        return []
    return runs


# ---------------------------------------------------------------------------
# text height estimation
# ---------------------------------------------------------------------------


def _margin_pt(value, default_in=0.1) -> float:
    try:
        if value is None:
            return default_in * 72.0
        return Emu(int(value)).pt
    except Exception:
        return default_in * 72.0


def estimate_text_frame_height(shape, slide, measurer, profile=None, default_font="Calibri",
                               default_size=18.0) -> dict:
    """Estimate required height (pt) and lines for all paragraphs of a text frame."""
    try:
        tf = shape.text_frame
    except Exception:
        return {"lines": 0, "required_pt": 0.0, "available_pt": 0.0, "fallback_used": False,
                "paragraphs": [], "method": "no_text_frame"}
    box = shape_box_emu(shape, slide)
    if not box:
        return {"lines": 0, "required_pt": 0.0, "available_pt": 0.0, "fallback_used": False,
                "paragraphs": [], "method": "no_geometry"}
    _, _, w_emu, h_emu = box
    avail_w = (w_emu - int(tf.margin_left or 91440) - int(tf.margin_right or 91440)) / EMU_PER_PT
    avail_h = (h_emu - int(tf.margin_top or 45720) - int(tf.margin_bottom or 45720)) / EMU_PER_PT
    avail_w = max(1.0, avail_w)
    avail_h = max(1.0, avail_h)

    total_pt = 0.0
    total_lines = 0
    used_fb = False
    missed: set[str] = set()
    para_info = []
    for p in tf.paragraphs:
        text = p.text or ""
        if not text.strip():
            # explicit blank line in a text frame still consumes space
            if not text:
                total_pt += 0.4 * default_size
                continue
        cjk = has_cjk(text)
        st = run_style(p.runs[0], p, shape, slide, profile) if p.runs else None
        size = st["size_pt"] if st else shape_default_size(shape, slide, p.level)
        family = (st["ea"] if cjk else st["latin"]) if st else (theme_fonts(profile)["mn-ea" if cjk else "mn-lt"])
        family = family or default_font
        bold = False
        try:
            if p.runs and p.runs[0].font.bold:
                bold = True
        except Exception:
            pass
        # paragraph-level line spacing
        spacing_mult = 1.2
        try:
            ls = p.line_spacing
            if isinstance(ls, float) or isinstance(ls, int):
                spacing_mult = 1.2 * float(ls)
            elif ls is not None:
                spacing_mult = Emu(int(ls)).pt / max(1.0, size)
        except Exception:
            pass
        sb = 0.0
        sa = 0.0
        try:
            if p.space_before is not None:
                sb = Emu(int(p.space_before)).pt
            if p.space_after is not None:
                sa = Emu(int(p.space_after)).pt
        except Exception:
            pass
        lines, fb = measurer.wrap_lines(text, family, size, avail_w, bold)
        used_fb = used_fb or fb
        if fb:
            missed.add(family)
        h_pt = len(lines) * size * spacing_mult
        total_pt += h_pt + sb + sa
        total_lines += len(lines)
        para_info.append({"text": text[:120], "size_pt": size, "font": family, "lines": len(lines),
                          "height_pt": round(h_pt + sb + sa, 2), "width_pt": round(avail_w, 2)})

    return {
        "lines": total_lines, "required_pt": round(total_pt, 2), "available_pt": round(avail_h, 2),
        "required_in": round(total_pt / 72.0, 3), "available_in": round(avail_h / 72.0, 3),
        "fallback_used": used_fb, "missing_fonts": sorted(missed),
        "paragraphs": para_info, "method": "pillow_measure" if not used_fb else "pillow_with_fallback",
    }


def picture_aspect(shape) -> dict | None:
    """Displayed vs intrinsic aspect ratio for a picture shape."""
    try:
        box = _box_of(shape)
    except Exception:
        return None
    try:
        img = shape.image
        px_w, px_h = img.size
        if not px_w or not px_h:
            return None
        if box[2] <= 0 or box[3] <= 0:
            return None
        disp = box[2] / box[3]
        intrinsic = px_w / px_h
        # displayed aspect includes crop: visible region aspect
        cl = float(getattr(shape, "crop_left", 0) or 0)
        cr = float(getattr(shape, "crop_right", 0) or 0)
        ct = float(getattr(shape, "crop_top", 0) or 0)
        cb = float(getattr(shape, "crop_bottom", 0) or 0)
        vis_w = px_w * max(0.01, (1 - cl - cr))
        vis_h = px_h * max(0.01, (1 - ct - cb))
        vis_aspect = vis_w / vis_h
        distortion = abs(disp / vis_aspect - 1.0)
        return {"px": [px_w, px_h], "displayed_aspect": round(disp, 4),
                "visible_aspect": round(vis_aspect, 4), "distortion": round(distortion, 4),
                "crop": {"left": cl, "right": cr, "top": ct, "bottom": cb},
                "effective_dpi": round(min(vis_w / (box[2] / EMU_PER_INCH), vis_h / (box[3] / EMU_PER_INCH)), 1)}
    except Exception:
        return None


def collect_explicit_styles(prs, profile=None) -> list[dict]:
    """List runs with explicit font/size/color declarations."""
    out = []
    for si, slide in enumerate(prs.slides, 1):
        for shp, _ in iter_shapes(slide.shapes):
            if not getattr(shp, "has_text_frame", False):
                continue
            for p in shp.text_frame.paragraphs:
                for r in p.runs:
                    st = run_style(r, p, shp, slide, profile)
                    if st["explicit_size"] or st["explicit_latin"] or st["explicit_ea"] or st["explicit_color"]:
                        out.append({"slide": si, "shape": shp.name, "text": r.text[:60], **st})
    return out


def footer_placeholders(slide) -> list[dict]:
    """Return footer/date/slide-number placeholders actually present on a slide."""
    out = []
    for shp, _ in iter_shapes(slide.shapes):
        if not is_placeholder(shp):
            continue
        t = ph_type_name(shp.placeholder_format.type)
        if t in ("FOOTER", "SLIDE_NUMBER", "DATE", "HEADER"):
            box = shape_box_emu(shp, slide)
            out.append({"type": t, "idx": ph_idx(shp), "name": shp.name, "text": shape_text(shp),
                        "box": box_inches(box),
                        "has_field": bool(shp.element.findall(".//a:fld", NSMAP))})
    return out


def title_geometry(slide) -> dict | None:
    t = slide_title_shape(slide)
    if t is None:
        return None
    return box_inches(shape_box_emu(t, slide))


def layout_info(slide) -> dict:
    layout = slide.slide_layout
    master = layout.slide_master
    return {
        "layout_name": layout.name,
        "layout_part": str(layout.part.partname),
        "master_name": master.name if hasattr(master, "name") else "",
        "master_part": str(master.part.partname),
    }


def infer_layout_kind(name: str, ph_types: list[str]) -> str:
    """Classify a layout from its name and content placeholder types."""
    low = str(name or "").lower()
    kinds = set(ph_types or [])
    if "comparison" in low or "对照" in low or "对比" in low:
        return "comparison"
    if "section" in low or "章节" in low or "过渡" in low or "part" in low.split():
        return "section"
    if "picture" in low or "image" in low or "figure" in low or "图片" in low or "图像" in low:
        return "picture"
    if "blank" in low or "空白" in low:
        return "blank"
    if "two content" in low or "两栏" in low or "双栏" in low or "two column" in low:
        return "two_content"
    if "title only" in low or "仅标题" in low:
        return "title_only"
    if "title slide" in low or "cover" in low or "封面" in low or "CENTER_TITLE" in kinds:
        return "cover"
    bodies = [t for t in kinds if t not in (
        "TITLE", "CENTER_TITLE", "VERTICAL_TITLE", "DATE", "FOOTER", "SLIDE_NUMBER", "HEADER")]
    has_title = any(t in kinds for t in ("TITLE", "CENTER_TITLE", "VERTICAL_TITLE"))
    if "SUBTITLE" in kinds and bodies == ["SUBTITLE"]:
        return "cover"
    if len(bodies) >= 2:
        return "two_content"
    if has_title and bodies:
        return "title_content"
    if has_title:
        return "title_only"
    return "blank"
