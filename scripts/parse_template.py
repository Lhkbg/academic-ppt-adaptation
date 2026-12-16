#!/usr/bin/env python3
"""Template profiler: masters, layouts, placeholders, theme, fonts, footer fields."""
from __future__ import annotations

import argparse
import hashlib
import sys
from pathlib import Path

SCRIPT_DIR = Path(__file__).resolve().parent
if str(SCRIPT_DIR) not in sys.path:
    sys.path.insert(0, str(SCRIPT_DIR))

from lxml import etree

from common import file_record, now_iso, require_pptx, sha256_bytes, write_json
from font_tools import FontResolver
from ppt_utils import (A_NS, P_NS, NSMAP, box_inches, infer_layout_kind, ph_type_name)

try:
    from pptx import Presentation
    from pptx.enum.shapes import PP_PLACEHOLDER
except Exception:  # pragma: no cover
    Presentation = None

FOOTER_TYPES = {"DATE", "FOOTER", "SLIDE_NUMBER", "HEADER"}
TITLE_TYPES = {"TITLE", "CENTER_TITLE", "VERTICAL_TITLE"}
BODY_TYPES = {"BODY", "OBJECT", "SUBTITLE", "VERTICAL_BODY", "VERTICAL_OBJECT", "MEDIA", "PICTURE", "TABLE", "CHART"}


def _ph_record(ph) -> dict:
    box = None
    try:
        if None not in (ph.left, ph.top, ph.width, ph.height):
            box = box_inches((int(ph.left), int(ph.top), int(ph.width), int(ph.height)))
    except Exception:
        pass
    try:
        ptype = ph_type_name(ph.placeholder_format.type)
        idx = ph.placeholder_format.idx
    except Exception:
        ptype, idx = "NONE", None
    return {"idx": idx, "type": ptype, "name": getattr(ph, "name", ""), "box": box,
            "box_emu": [int(ph.left or 0), int(ph.top or 0), int(ph.width or 0), int(ph.height or 0)]}


def _is_footer_ph(ph_type: str) -> bool:
    return ph_type in FOOTER_TYPES


def _parse_theme(theme_part) -> dict:
    root = etree.fromstring(theme_part.blob)
    ns = {"a": A_NS}
    colors = {}
    clr = root.find("a:themeElements/a:clrScheme", ns)
    if clr is not None:
        for child in clr:
            name = etree.QName(child).localname
            if len(child):
                inner = child[0]
                val = inner.get("val") or inner.get("lastClr")
                if inner.get("lastClr") and inner.tag.endswith("sysClr"):
                    val = inner.get("lastClr")
                colors[name] = val
    fonts = {}
    scripts = {}
    for tag in ("majorFont", "minorFont"):
        f = root.find(f"a:themeElements/a:fontScheme/a:{tag}", ns)
        if f is None:
            continue
        def _face(t):
            el = f.find(f"a:{t}", ns)
            return el.get("typeface") if el is not None else ""
        latin, ea, cs = _face("latin"), _face("ea"), _face("cs")
        mapping = {el.get("script"): el.get("typeface") for el in f.findall("a:font", ns) if el.get("typeface")}
        scripts[tag] = mapping
        if not ea:
            ea = mapping.get("Hans") or mapping.get("Hant") or mapping.get("Jpan") or latin
        fonts[tag.replace("Font", "")] = {"latin": latin, "ea": ea, "cs": cs}
    return {"colors": colors, "fonts": fonts, "font_scripts": scripts,
            "part": str(theme_part.partname), "sha256": sha256_bytes(theme_part.blob)}


def _tx_styles_summary(master) -> dict:
    ns = {"p": P_NS, "a": A_NS}
    tx = master.element.find("p:txStyles", ns)
    out = {}
    if tx is None:
        return out
    for style in ("titleStyle", "bodyStyle", "otherStyle"):
        node = tx.find(f"p:{style}", ns)
        if node is None:
            continue
        sizes = {}
        for lvl in ("lvl1pPr", "lvl2pPr", "lvl3pPr", "lvl4pPr", "lvl5pPr"):
            d = node.find(f"a:{lvl}/a:defRPr", ns)
            if d is not None and d.get("sz"):
                sizes[lvl] = int(d.get("sz")) / 100.0
        out[style] = {"sizes_pt": sizes}
    return out


def _bg_summary(element) -> dict | None:
    bg = element.find("p:cSld/p:bg", NSMAP)
    if bg is None:
        return None
    bgpr = bg.find("p:bgPr", NSMAP)
    if bgpr is not None:
        sf = bgpr.find("a:solidFill", NSMAP)
        if sf is not None and len(sf):
            inner = sf[0]
            return {"type": "solid", "value": inner.get("val") or inner.get("lastClr")}
        blip = bgpr.find("a:blipFill", NSMAP)
        if blip is not None:
            return {"type": "image"}
        return {"type": "other"}
    bgref = bg.find("p:bgRef", NSMAP)
    if bgref is not None:
        return {"type": "theme_ref", "idx": bgref.get("idx")}
    return None


def _collect_explicit_fonts(prs) -> list[str]:
    faces = set()
    for part in prs.part.package.iter_parts():
        if not str(part.partname).endswith(".xml"):
            continue
        try:
            root = etree.fromstring(part.blob)
        except Exception:
            continue
        for el in root.iter(f"{{{A_NS}}}latin", f"{{{A_NS}}}ea", f"{{{A_NS}}}cs"):
            f = el.get("typeface")
            if f and not f.startswith("+"):
                faces.add(f)
    return sorted(faces)


def profile_template(prs, template_path=None) -> dict:
    W = int(prs.slide_width or 0)
    H = int(prs.slide_height or 0)
    masters = []
    layouts = []
    global_idx = 0
    for mi, master in enumerate(prs.slide_masters):
        theme = None
        try:
            from pptx.opc.constants import RELATIONSHIP_TYPE as RT
            theme_part = master.part.part_related_by(RT.THEME)
            theme = _parse_theme(theme_part)
        except Exception:
            pass
        master_phs = [_ph_record(p) for p in master.placeholders]
        mrec = {
            "index": mi, "part": str(master.part.partname),
            "sha256": hashlib.sha256(master.part.blob).hexdigest(),
            "theme": theme, "tx_styles": _tx_styles_summary(master),
            "placeholders": master_phs, "background": _bg_summary(master.element),
            "layout_parts": [],
        }
        for layout in master.slide_layouts:
            phs = [_ph_record(p) for p in layout.placeholders]
            content_phs = [p for p in phs if not _is_footer_ph(p["type"])]
            types = [p["type"] for p in content_phs]
            title_phs = [p for p in content_phs if p["type"] in TITLE_TYPES]
            body_phs = [p for p in content_phs if p["type"] not in TITLE_TYPES]
            picture_phs = [p for p in content_phs if p["type"] == "PICTURE"]
            has_footer = any(p["type"] == "FOOTER" for p in phs)
            has_sldnum = any(p["type"] == "SLIDE_NUMBER" for p in phs)
            field_types = []
            for el in layout.element.iter(f"{{{A_NS}}}fld"):
                field_types.append(el.get("type"))
            kind = infer_layout_kind(layout.name, types)
            rec = {
                "index": global_idx, "name": layout.name, "part": str(layout.part.partname),
                "sha256": hashlib.sha256(layout.part.blob).hexdigest(),
                "master_part": str(master.part.partname), "master_index": mi,
                "kind": kind, "placeholders": phs,
                "content_placeholder_count": len(content_phs),
                "title_placeholder_count": len(title_phs),
                "body_placeholder_count": len(body_phs),
                "has_picture_placeholder": bool(picture_phs),
                "has_two_content": len(body_phs) >= 2,
                "has_footer": has_footer, "has_slide_number": has_sldnum,
                "field_types": sorted({f for f in field_types if f}),
                "background": _bg_summary(layout.element),
                "media": [str(rel.target_part.partname) for rel in layout.part.rels.values()
                          if "image" in rel.reltype or "media" in rel.reltype],
            }
            layouts.append(rec)
            mrec["layout_parts"].append(rec["part"])
            global_idx += 1
        masters.append(mrec)

    # primary theme = first master
    theme = masters[0]["theme"] if masters and masters[0]["theme"] else {"colors": {}, "fonts": {}, "font_scripts": {}}

    # safe area from all non-footer placeholders
    boxes = []
    for lay in layouts:
        for p in lay["placeholders"]:
            if not _is_footer_ph(p["type"]) and p.get("box"):
                b = p["box"]
                boxes.append((b["left"], b["top"], b["right"], b["bottom"]))
    if boxes and W and H:
        left = max(0.0, min(b[0] for b in boxes))
        top = max(0.0, min(b[1] for b in boxes))
        right = min(W / 914400, max(b[2] for b in boxes))
        bottom = min(H / 914400, max(b[3] for b in boxes))
        if right - left < 1.0 or bottom - top < 1.0:
            left, top = 0.5, 0.5
            right, bottom = W / 914400 - 0.5, H / 914400 - 0.5
        safe = {"left": round(left, 3), "top": round(top, 3), "right": round(right, 3), "bottom": round(bottom, 3)}
    else:
        safe = {"left": 0.5, "top": 0.5,
                "right": round((W / 914400 if W else 13.333) - 0.5, 3),
                "bottom": round((H / 914400 if H else 7.5) - 0.5, 3)}
    safe["width"] = round(safe["right"] - safe["left"], 3)
    safe["height"] = round(safe["bottom"] - safe["top"], 3)
    safe["margins"] = {"left": safe["left"], "top": safe["top"],
                       "right": round((W / 914400 if W else 13.333) - safe["right"], 3),
                       "bottom": round((H / 914400 if H else 7.5) - safe["bottom"], 3)}

    declared = set(_collect_explicit_fonts(prs))
    for f in (theme.get("fonts") or {}).values():
        for v in (f.get("latin"), f.get("ea"), f.get("cs")):
            if v:
                declared.add(v)
    resolver = FontResolver()
    availability = resolver.availability(sorted(declared))

    existing_slides = []
    for si, slide in enumerate(prs.slides, 1):
        try:
            title = slide.shapes.title.text if slide.shapes.title is not None else ""
        except Exception:
            title = ""
        existing_slides.append({"index": si, "title": title, "layout_name": slide.slide_layout.name,
                                "layout_part": str(slide.slide_layout.part.partname)})

    kinds = {}
    for lay in layouts:
        kinds.setdefault(lay["kind"], []).append(lay["index"])

    template_file = file_record(template_path) if template_path else None
    if template_file:
        template_file["path"] = Path(template_path).name
    info = {
        "file": template_file,
        "slide_size": {"width_emu": W, "height_emu": H, "width_in": round(W / 914400, 4),
                       "height_in": round(H / 914400, 4),
                       "aspect": round(W / H, 4) if H else None},
        "slide_count_in_template": len(existing_slides),
        "masters": masters, "layouts": layouts, "theme": theme,
        "fonts": {"declared": sorted(declared), "availability": availability},
        "footer": {
            "has_footer_placeholders": any(l["has_footer"] for l in layouts),
            "has_slide_number": any(l["has_slide_number"] for l in layouts),
            "layouts_with_slide_number": [l["index"] for l in layouts if l["has_slide_number"]],
            "layouts_with_field_types": {str(l["index"]): l["field_types"] for l in layouts if l["field_types"]},
        },
        "backgrounds": {"masters": {str(m["index"]): m["background"] for m in masters},
                        "layouts": {str(l["index"]): l["background"] for l in layouts if l["background"]}},
        "safe_area": safe,
        "capabilities": {
            "layout_count": len(layouts), "kinds": {k: v for k, v in kinds.items()},
            "picture_layouts": [l["index"] for l in layouts if l["has_picture_placeholder"]],
            "two_column_layouts": [l["index"] for l in layouts if l["has_two_content"]],
        },
        "existing_slides": existing_slides,
        "config_defaults": {
            "min_body_pt": 16.0, "min_title_pt": 24.0, "min_figure_width_in": 3.5,
            "min_figure_dpi": 96, "overlap_area_ratio": 0.15, "boundary_tolerance_in": 0.02,
        },
    }
    return info


def main(argv=None) -> int:
    ap = argparse.ArgumentParser(description="Profile a PowerPoint template (masters/layouts/theme/placeholders).")
    ap.add_argument("--template", required=True, help="input template .pptx")
    ap.add_argument("--output", required=True, help="output template_profile.json")
    args = ap.parse_args(argv)
    require_pptx()
    tpl = Path(args.template)
    if not tpl.exists():
        print(f"template not found: {tpl}", file=sys.stderr)
        return 2
    prs = Presentation(str(tpl))
    profile = profile_template(prs, tpl)
    write_json(args.output, profile)
    print(f"template_profile written: {args.output} ({len(profile['layouts'])} layouts, "
          f"{len(profile['masters'])} masters)")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
