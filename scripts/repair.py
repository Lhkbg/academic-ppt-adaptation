#!/usr/bin/env python3
"""Bounded automatic repair planner.

Repairs are expressed as plan edits (split a slide, reduce title/body scale, switch
figure to contain) so that rebuilding the deck from the plan is deterministic and
reproducible. Content, numbers, qualifiers and limitations are never deleted.
"""
from __future__ import annotations

import argparse
import copy
import sys
from pathlib import Path

SCRIPT_DIR = Path(__file__).resolve().parent
if str(SCRIPT_DIR) not in sys.path:
    sys.path.insert(0, str(SCRIPT_DIR))

from common import ensure_dir, now_iso, read_json, write_json


def _renumber(plan: dict):
    for i, s in enumerate(plan["slides"], 1):
        s["slide_id"] = i
    meta = plan.setdefault("meta", {})
    meta["slide_count"] = len(plan["slides"])
    meta["roles"] = [s.get("role") for s in plan["slides"]]
    meta["ghost_deck"] = [s.get("title") for s in plan["slides"]]


def plan_repairs(plan: dict, layout_audit: dict, config: dict | None = None, round_no: int = 1) -> tuple[dict, list[dict], bool]:
    cfg = config or {}
    rng = cfg.get("slide_count_range") or {}
    max_slides = rng.get("max")
    plan2 = copy.deepcopy(plan)
    repairs: list[dict] = []
    issues = (layout_audit or {}).get("issues") or {}
    slides = plan2.get("slides", [])

    def rec(issue, slide_no, strategy, action, status="applied", detail=None):
        repairs.append({"round": round_no, "issue": issue, "slide": slide_no, "strategy": strategy,
                        "action": action, "status": status, "detail": detail or {}, "recorded_at": now_iso()})

    def find_slide(slide_no):
        if 1 <= slide_no <= len(slides):
            return slide_no - 1
        return None

    # 1) text overflow (process descending slide number so splits do not shift earlier indices)
    overflow_by_slide: dict[int, list[dict]] = {}
    for it in issues.get("text_overflow", []):
        overflow_by_slide.setdefault(int(it.get("slide", 0)), []).append(it)
    for slide_no in sorted(overflow_by_slide, reverse=True):
        idx = find_slide(slide_no)
        if idx is None:
            continue
        s = slides[idx]
        items = overflow_by_slide[slide_no]
        title_issues = [x for x in items if x.get("title")]
        body_issues = [x for x in items if not x.get("title")]
        if title_issues:
            lr = s.setdefault("layout_requirements", {})
            cur = float(lr.get("title_scale") or 1.0)
            new = round(max(0.68, cur * 0.9), 3)
            if new < cur - 0.001:
                lr["title_scale"] = new
                rec("title_overflow", slide_no, "reduce_title_scale", f"title_scale {cur} -> {new}", detail={"ratio": title_issues[0].get("ratio")})
            else:
                rec("title_overflow", slide_no, "unfixable_at_floor", "title already at minimum scale; manual review required", status="residual", detail={"ratio": title_issues[0].get("ratio")})
        if body_issues:
            lr = s.setdefault("layout_requirements", {})
            n_items = len(s.get("content") or [])
            can_grow = max_slides is None or len(slides) < int(max_slides)
            if n_items > 1 and can_grow:
                mid = (n_items + 1) // 2
                first = copy.deepcopy(s)
                second = copy.deepcopy(s)
                first["content"] = copy.deepcopy(s["content"][:mid])
                second["content"] = copy.deepcopy(s["content"][mid:])
                # visuals stay on the second (continuation) slide
                first["visuals"] = []
                base_title = s.get("title", "")
                first["title"] = base_title
                second["title"] = (base_title + " (cont.)")[:160]
                first["layout_requirements"] = dict(lr)
                second["layout_requirements"] = dict(lr)
                # reset scale on split parts unless a scale was explicitly set by plan/repair previously
                first["layout_requirements"].pop("title_scale", None)
                if not second.get("visuals"):
                    second["layout_requirements"]["preferred_layout"] = "title_content"
                # notes: keep on first, add continuation note to second (no new facts)
                sc = (s.get("speaker_notes") or {}).get("script", "")
                first["speaker_notes"] = {**(s.get("speaker_notes") or {}), "script": sc}
                cont_note = (sc + " Continue with the remaining points, preserving the same evidence and qualifiers.").strip()
                second["speaker_notes"] = {**(s.get("speaker_notes") or {}), "script": cont_note}
                first["key_message"] = (first["content"][0]["text"] if first["content"] else s.get("key_message", ""))
                second["key_message"] = (second["content"][0]["text"] if second["content"] else s.get("key_message", ""))
                slides[idx:idx + 1] = [first, second]
                rec("body_overflow", slide_no, "split_slide", f"split {n_items} bullets into 2 slides ({mid} + {n_items - mid})",
                    detail={"ratio": body_issues[0].get("ratio"), "new_slide_titles": [first["title"], second["title"]]})
            else:
                cur = float(lr.get("font_scale") or 1.0)
                new = round(max(0.72, cur * 0.9), 3)
                if new < cur - 0.001:
                    lr["font_scale"] = new
                    reason = "slide budget reached; reducing body scale instead of splitting" if not can_grow else "single paragraph cannot be split; reducing body scale"
                    rec("body_overflow", slide_no, "reduce_body_scale", f"font_scale {cur} -> {new} ({reason})",
                        detail={"ratio": body_issues[0].get("ratio")})
                else:
                    rec("body_overflow", slide_no, "unfixable_at_floor", "body text still overflows at minimum allowed scale; manual review required",
                        status="residual", detail={"ratio": body_issues[0].get("ratio")})

    # 2) image aspect distortion -> force contain (rebuild handles aspect)
    for it in issues.get("aspect", []):
        idx = find_slide(int(it.get("slide", 0)))
        if idx is None:
            continue
        changed_any = False
        for v in slides[idx].get("visuals") or []:
            if v.get("mode") != "contain":
                v["mode"] = "contain"
                changed_any = True
        if changed_any:
            rec("image_distortion", it.get("slide"), "restore_aspect_ratio", "set visual mode -> contain",
                detail={"distortion": it.get("distortion")})
        elif (slides[idx].get("visuals") or []):
            # already contain but still distorted: record residual
            rec("image_distortion", it.get("slide"), "manual_check", "image mode is already contain; investigate image metadata",
                status="residual", detail={"distortion": it.get("distortion")})

    # 3) out-of-bounds / overlaps: try scale reduction, otherwise residual
    for key, issue_name, strategy in (("out_of_bounds", "out_of_bounds", "reduce_scale_or_layout"),
                                      ("overlaps", "overlap", "manual_layout_review")):
        for it in issues.get(key, []):
            slide_no = int(it.get("slide", 0))
            idx = find_slide(slide_no)
            if idx is None:
                continue
            s = slides[idx]
            if key == "out_of_bounds":
                lr = s.setdefault("layout_requirements", {})
                cur = float(lr.get("font_scale") or 1.0)
                new = round(max(0.72, cur * 0.92), 3)
                if new < cur - 0.001 and not s.get("layout_requirements", {}).get("_oob_scaled"):
                    lr["font_scale"] = new
                    lr["_oob_scaled"] = True
                    rec(issue_name, slide_no, strategy, f"font_scale {cur} -> {new}; re-audit next round",
                        detail={"shape": it.get("shape"), "box": it.get("box")})
                else:
                    rec(issue_name, slide_no, "manual_layout_review", "shape extends beyond slide; requires template-aware manual adjustment",
                        status="residual", detail={"shape": it.get("shape"), "box": it.get("box")})
            else:
                rec(issue_name, slide_no, strategy, "overlapping shapes require manual layout review",
                    status="residual", detail={"a": it.get("a"), "b": it.get("b"), "area_ratio": it.get("area_ratio")})

    # 4) small fonts: residual (never shrink further; build already splits first)
    for it in issues.get("small_fonts", []):
        rec("small_font", it.get("slide"), "manual_or_template_floor", "font below configured floor; template may require manual adjustment",
            status="residual", detail={"shape": it.get("shape"), "size_pt": it.get("size_pt"), "floor_pt": it.get("floor_pt")})
    for it in issues.get("small_images", []):
        rec("small_figure", it.get("slide"), "manual_layout_review", "figure below minimum readable width; consider a dedicated figure slide",
            status="residual", detail=it)
    for it in issues.get("low_dpi", []):
        rec("low_dpi_figure", it.get("slide"), "manual_source_review", "source figure has low effective DPI; replace with a higher-resolution source",
            status="residual", detail=it)

    # unresolved template/content issues are handled by their own audits; here only layout repairs
    _renumber(plan2)
    changed = any(r["status"] == "applied" for r in repairs)
    plan2.setdefault("meta", {})["last_repair_round"] = round_no
    plan2["meta"]["repair_actions"] = len([r for r in repairs if r["status"] == "applied"])
    return plan2, repairs, changed


def main(argv=None) -> int:
    ap = argparse.ArgumentParser(description="Create the next slide plan by applying bounded layout repairs.")
    ap.add_argument("--plan", required=True)
    ap.add_argument("--layout-audit", required=True)
    ap.add_argument("--config")
    ap.add_argument("--round", type=int, default=1)
    ap.add_argument("--output", required=True)
    ap.add_argument("--history", help="repair_history.json (appended)")
    args = ap.parse_args(argv)
    plan = read_json(args.plan)
    audit = read_json(args.layout_audit)
    cfg = read_json(args.config, {}) if args.config else {}
    new_plan, repairs, changed = plan_repairs(plan, audit, cfg, args.round)
    write_json(args.output, new_plan)
    if args.history:
        hist = read_json(args.history, {"rounds": [], "repairs": []}) or {"rounds": [], "repairs": []}
        hist.setdefault("repairs", []).extend(repairs)
        hist.setdefault("rounds", []).append({"round": args.round, "changed": changed,
                                               "applied": sum(1 for r in repairs if r["status"] == "applied"),
                                               "residual": sum(1 for r in repairs if r["status"] == "residual"),
                                               "recorded_at": now_iso()})
        hist["updated_at"] = now_iso()
        write_json(args.history, hist)
    print(f"repair round {args.round}: changed={changed} actions={sum(1 for r in repairs if r['status'] == 'applied')} "
          f"residual={sum(1 for r in repairs if r['status'] == 'residual')}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
