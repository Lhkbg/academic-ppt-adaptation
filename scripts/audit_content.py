#!/usr/bin/env python3
"""QA - Content / evidence / narrative audit."""
from __future__ import annotations

import argparse
import re
import sys
from pathlib import Path

SCRIPT_DIR = Path(__file__).resolve().parent
if str(SCRIPT_DIR) not in sys.path:
    sys.path.insert(0, str(SCRIPT_DIR))

from pptx import Presentation
from pptx.enum.shapes import PP_PLACEHOLDER

from common import (check_numbers, clip, ensure_dir, normalize_match_text, normalize_ws, now_iso,
                    read_json, validate_instance, write_json)
from ppt_utils import slide_all_text, slide_notes_text, slide_title_text, iter_shapes


FOOTER_PH_TYPES = {PP_PLACEHOLDER.DATE, PP_PLACEHOLDER.FOOTER, PP_PLACEHOLDER.SLIDE_NUMBER}


def _slide_content_text(slide) -> str:
    """Text that carries slide content, excluding cloned date/footer/slide-number placeholders."""
    parts = []
    for shp, _depth in iter_shapes(slide.shapes):
        try:
            if shp.is_placeholder and shp.placeholder_format.type in FOOTER_PH_TYPES:
                continue
        except Exception:
            pass
        if getattr(shp, "has_text_frame", False):
            txt = normalize_ws(shp.text_frame.text)
            if txt:
                parts.append(txt)
    return "\n".join(parts)

HEDGE_RE = re.compile(r"\b(may|might|suggest|suggests|likely|potential|potentially|could|appear|appears|possibly|indicate|indicates)\b|可能|或许|推测|提示|有望|估计", re.I)
REF_RE = re.compile(r"\b(Figure|Fig\.?|Table|Tab\.?)\s*([A-Z]?\d+(?:\.\d+)?[a-z]?|[IVXLC]+[a-z]?)\b")
ROLE_ORDER = ["title", "background", "problem", "methods", "experiments", "results", "discussion", "limitations", "conclusions"]


def _norm_ref(kind: str, num: str) -> str:
    prefix = "Table" if kind.lower().startswith("tab") else "Figure"
    return f"{prefix} {num.upper() if re.fullmatch(r'[ivxlc]+', num, re.I) else num}"


def _strip_refs(text: str) -> str:
    t = REF_RE.sub(" ", text or "")
    # slide/footer numbers such as standalone '3'
    t = re.sub(r"(?m)^\s*\d{1,3}\s*$", " ", t)
    return t


def _summary(checks):
    passed = sum(1 for c in checks if c["status"] == "pass")
    failed = sum(1 for c in checks if c["status"] == "fail")
    warns = sum(1 for c in checks if c["status"] == "warn")
    skipped = sum(1 for c in checks if c["status"] == "skipped")
    critical = sum(1 for c in checks if c["status"] in ("fail", "warn") and c.get("severity") == "critical")
    if any(c["status"] == "fail" and c.get("severity") in ("critical", "major") for c in checks):
        status = "fail"
    elif any(c["status"] == "fail" for c in checks):
        status = "fail"
    elif warns:
        status = "warn"
    else:
        status = "pass"
    return {"total": len(checks), "passed": passed, "failed": failed, "warnings": warns,
            "skipped": skipped, "critical": critical, "status": status}


def audit_content(deck_path, plan_path, thread_path, evidence_path, paper_text_path, config_path=None) -> dict:
    prs = Presentation(str(deck_path))
    plan = read_json(plan_path) or {}
    thread = read_json(thread_path) or {}
    db = read_json(evidence_path) or {}
    paper_text = read_json(paper_text_path) or {}
    config = read_json(config_path, {}) if config_path else {}
    checks = []
    evidence = {e["evidence_id"]: e for e in db.get("evidence", []) if isinstance(e, dict) and e.get("evidence_id")}
    figures = {f.get("id"): f for f in db.get("figures", []) if f.get("id")}
    pages = {int(p["page"]): p.get("text", "") for p in paper_text.get("pages", [])}
    plan_slides = plan.get("slides", [])
    deck_slides = list(prs.slides)

    def add(cid, name, status, severity, message, details=None):
        checks.append({"id": cid, "name": name, "status": status, "severity": severity,
                       "message": message, "details": details or {}})

    # C1 slide count
    if len(plan_slides) == len(deck_slides):
        add("C1", "Deck slide count matches plan", "pass", "major", f"{len(deck_slides)} slides")
    else:
        add("C1", "Deck slide count matches plan", "fail", "major",
            f"plan has {len(plan_slides)} slides, deck has {len(deck_slides)}")

    missing_titles, missing_content, missing_notes, title_mismatch = [], [], [], []
    coverage_items, coverage_covered = 0, 0
    number_failures, number_conversions, missing_evidence_ids, inference_issues = [], [], [], []
    visual_ref_issues = []
    slide_reports = []
    referenced_evidence = set()
    referenced_refs = set()
    plan_roles = [s.get("role") for s in plan_slides]

    for i, slide in enumerate(deck_slides):
        spec = plan_slides[i] if i < len(plan_slides) else {}
        stitle = normalize_ws(slide_title_text(slide))
        ptitle = normalize_ws(spec.get("title", ""))
        if not stitle:
            missing_titles.append(i + 1)
        elif ptitle and normalize_match_text(stitle) != normalize_match_text(ptitle):
            title_mismatch.append({"slide": i + 1, "deck": stitle, "plan": ptitle})
        all_text = slide_all_text(slide)
        notes = slide_notes_text(slide)
        if not normalize_ws(notes):
            missing_notes.append(i + 1)

        # content presence and evidence coverage
        items = spec.get("content") or []
        slide_ev_ids = set()
        for c in items:
            txt = normalize_ws(c.get("text", ""))
            eids = [x for x in (c.get("evidence_ids") or [])]
            if txt and normalize_match_text(txt) not in normalize_match_text(all_text):
                missing_content.append({"slide": i + 1, "text": clip(txt, 100)})
            meta_claim = bool(c.get("meta_claim"))
            if spec.get("role") == "title":
                # title/cover content is not a factual claim
                slide_ev_ids.update(x for x in eids if x in evidence)
                continue
            if not meta_claim:
                coverage_items += 1
                if eids:
                    coverage_covered += 1
            for eid in eids:
                if eid not in evidence:
                    missing_evidence_ids.append({"slide": i + 1, "evidence_id": eid})
                else:
                    slide_ev_ids.add(eid)
                    referenced_evidence.add(eid)
        for v in spec.get("visuals") or []:
            for eid in (v.get("evidence_ids") or []):
                if eid in evidence:
                    slide_ev_ids.add(eid)
                    referenced_evidence.add(eid)
                else:
                    missing_evidence_ids.append({"slide": i + 1, "evidence_id": eid, "visual": v.get("reference")})

        # per-item numeric check
        for c in items:
            txt = normalize_ws(c.get("text", ""))
            if not txt:
                continue
            eids = [x for x in (c.get("evidence_ids") or []) if x in evidence]
            if not eids:
                continue
            src = " ".join(evidence[x].get("evidence_text", "") for x in eids)
            res = check_numbers(_strip_refs(txt), _strip_refs(src), ignore_years=False)
            if res["missing"]:
                # fallback: the cited pages
                page_src = " ".join(pages.get(evidence[x].get("source", {}).get("page") or -1, "") for x in eids)
                res2 = check_numbers(_strip_refs(txt), _strip_refs(page_src))
                if not res2["missing"]:
                    res = res2
                    res["found_in"] = "source_page_text"
                else:
                    number_failures.append({"slide": i + 1, "text": clip(txt, 100), "missing": res["missing"],
                                            "evidence_ids": eids})
            for tok in res["tokens"]:
                if tok["status"] == "converted":
                    number_conversions.append({"slide": i + 1, "token": tok["raw"],
                                               "rule": "percent<->ratio conversion (x100 or /100)"})
            # inference qualifier
            interps = {evidence[x].get("interpretation") for x in eids}
            if interps and interps <= {"inference", "uncertain"} and not HEDGE_RE.search(txt):
                inference_issues.append({"slide": i + 1, "text": clip(txt, 90), "interpretations": sorted(interps)})

        # Deck-side numeric check: the text actually rendered on the slide (not just the plan)
        # must be findable in the cited evidence or the cited source pages. This catches any
        # divergence between the approved plan and the built/edited PPTX.
        if spec.get("role") != "title" and slide_ev_ids:
            content_txt = _strip_refs(_slide_content_text(slide))
            # "(1/2)" / "(2/2)" are slide-split markers, not quantitative claims
            content_txt = re.sub(r"\(\s*\d+\s*/\s*\d+\s*\)", " ", content_txt)
            ev_src = " ".join(evidence[x].get("evidence_text", "") for x in slide_ev_ids)
            page_src = " ".join(
                pages.get(evidence[x].get("source", {}).get("page") or -1, "") for x in slide_ev_ids)
            deck_res = check_numbers(content_txt, _strip_refs(ev_src + " " + page_src), ignore_years=False)
            if deck_res["missing"]:
                number_failures.append({"slide": i + 1, "source": "deck", "text": clip(content_txt, 100),
                                        "missing": deck_res["missing"], "evidence_ids": sorted(slide_ev_ids)})

        # notes check: numbers in notes should not be new
        notes_src = all_text + " " + " ".join(evidence[x].get("evidence_text", "") for x in slide_ev_ids)
        nr = check_numbers(_strip_refs(notes), _strip_refs(notes_src))
        if nr["missing"]:
            add(f"C-N{i + 1:02d}", f"Speaker notes introduce no unverified numbers (slide {i + 1})", "warn", "minor",
                f"Numbers in notes not found on slide or cited evidence: {nr['missing']}",
                {"slide": i + 1, "missing": nr["missing"]})

        # figure/table references in slide text and plan visuals
        ref_list = []
        for v in spec.get("visuals") or []:
            ref = normalize_ws(v.get("reference") or "")
            if ref:
                ref_list.append(ref)
        for m in REF_RE.finditer(all_text):
            ref_list.append(_norm_ref(m.group(1), m.group(2)))
        for ref in sorted(set(ref_list)):
            referenced_refs.add(ref)
            if ref not in figures:
                visual_ref_issues.append({"slide": i + 1, "reference": ref, "reason": "not in figure/table index"})
        slide_reports.append({"slide": i + 1, "title": stitle, "role": spec.get("role"),
                              "content_items": len(items), "evidence_ids": sorted(slide_ev_ids),
                              "notes_chars": len(notes), "visual_refs": sorted(set(ref_list))})

    if missing_titles:
        add("C2", "Every slide has a title", "fail", "major", f"Missing titles on slides {missing_titles}")
    else:
        add("C2", "Every slide has a title", "pass", "major", "All slides have titles")
    if title_mismatch:
        add("C2b", "Deck titles match plan titles", "warn", "minor",
            f"{len(title_mismatch)} title(s) differ from the plan", title_mismatch)
    else:
        add("C2b", "Deck titles match plan titles", "pass", "minor", "All titles match")

    if missing_content:
        add("C3", "Planned content appears on the correct slide", "fail", "major",
            f"{len(missing_content)} planned bullet(s) missing from deck", missing_content)
    else:
        add("C3", "Planned content appears on the correct slide", "pass", "major", "All planned bullets present")

    if missing_evidence_ids:
        add("C4a", "All referenced evidence IDs exist", "fail", "major",
            f"{len(missing_evidence_ids)} unknown evidence ID(s)", missing_evidence_ids[:20])
    else:
        add("C4a", "All referenced evidence IDs exist", "pass", "major", "No dangling evidence IDs")
    cov_ratio = coverage_covered / coverage_items if coverage_items else 1.0
    if coverage_items and coverage_covered < coverage_items:
        add("C4", "Every factual bullet has a traceable source", "fail", "major",
            f"{coverage_covered}/{coverage_items} factual bullets carry valid evidence IDs",
            {"coverage_ratio": round(cov_ratio, 3)})
    else:
        add("C4", "Every factual bullet has a traceable source", "pass", "major",
            f"{coverage_covered}/{coverage_items} factual bullets carry valid evidence IDs")

    if number_failures:
        add("C5", "Numbers on slides match cited sources", "fail", "critical",
            f"{len(number_failures)} bullet(s) contain numbers not found in their cited evidence", number_failures[:20])
    else:
        add("C5", "Numbers on slides match cited sources", "pass", "critical", "All slide numbers found in cited evidence")
    if number_conversions:
        add("C5b", "Numeric unit/ratio conversions are recorded", "warn", "minor",
            f"{len(number_conversions)} percent/ratio conversion(s) detected", number_conversions[:20])
    else:
        add("C5b", "Numeric unit/ratio conversions are recorded", "pass", "minor", "No conversions needed")

    # unverified evidence (not located) used on slides
    unverified = []
    for eid in sorted(referenced_evidence):
        ev = evidence[eid]
        ver = ev.get("verification") or {}
        if ver.get("status") in ("not_located", "partial_match") or (ver.get("verified") is False and ver.get("status") != "empty"):
            unverified.append({"evidence_id": eid, "status": ver.get("status")})
    if unverified:
        add("C6a", "Cited evidence is located in source text", "fail", "major",
            f"{len(unverified)} evidence item(s) could not be located verbatim", unverified)
    else:
        add("C6a", "Cited evidence is located in source text", "pass", "major", "All cited evidence verified")

    if visual_ref_issues:
        add("C6", "Figure/table references match the paper inventory", "fail", "major",
            f"{len(visual_ref_issues)} reference(s) do not match the index", visual_ref_issues)
    else:
        add("C6", "Figure/table references match the paper inventory", "pass", "major",
            f"{len(referenced_refs)} reference(s) checked against {len(figures)} indexed items")

    # C7 limitations
    thread_lims = thread.get("limitations") or []
    lim_indices = [i for i, s in enumerate(plan_slides) if s.get("role") == "limitations"]
    if not lim_indices:
        add("C7", "Limitations are preserved", "fail", "major", "No limitations slide in the plan")
    else:
        li = lim_indices[0]
        lim_spec = plan_slides[li]
        lim_text = slide_all_text(deck_slides[li]) if li < len(deck_slides) else ""
        if thread_lims:
            lim_ev = set()
            for c in lim_spec.get("content") or []:
                lim_ev.update(c.get("evidence_ids") or [])
            thread_ev = set()
            for it in thread_lims:
                thread_ev.update(it.get("evidence_ids") or [])
            if thread_ev & lim_ev or any(normalize_match_text(it.get("text", ""))[:60] in normalize_match_text(lim_text) for it in thread_lims):
                add("C7", "Limitations are preserved", "pass", "major",
                    "Limitations slide covers source-stated limitations")
            else:
                add("C7", "Limitations are preserved", "fail", "major",
                    "Source limitations exist but are not covered on the limitations slide",
                    {"limitation_evidence": sorted(thread_ev), "slide_evidence": sorted(lim_ev)})
        else:
            if re.search(r"(does not|doesn't|not|no).{0,30}(explicit|state|discuss|report).{0,20}limitation|未(明确)?(说明|提及|讨论).{0,6}局限|没有.{0,6}局限", lim_text, re.I):
                add("C7", "Limitations are preserved", "pass", "major",
                    "Source has no explicit limitations; slide states this explicitly")
            else:
                add("C7", "Limitations are preserved", "warn", "major",
                    "No explicit limitations in source; limitation slide does not clearly state this")

    # C8 research thread coverage
    missing_thread = []
    for key in ("research_questions", "methods", "key_results", "limitations", "conclusions"):
        entries = thread.get(key) or []
        if not entries:
            missing_thread.append(key)
        else:
            bad = [it for it in entries if not (it.get("evidence_ids") or [])]
            if bad:
                missing_thread.append(f"{key}: items without evidence")
    hard_missing = [x for x in missing_thread if not x.startswith("limitations")]
    if hard_missing:
        add("C8", "Research thread covers RQ, methods, results, limitations, conclusions", "fail", "major",
            f"Missing or unsupported thread elements: {hard_missing}")
    elif missing_thread:
        add("C8", "Research thread covers RQ, methods, results, limitations, conclusions", "warn", "major",
            f"Thread gap(s): {missing_thread}")
    else:
        add("C8", "Research thread covers RQ, methods, results, limitations, conclusions", "pass", "major",
            "All five core thread elements are present with evidence")

    # coverage of thread in the plan
    thread_ids = set()
    for k in ("background", "problem", "motivation", "research_questions", "methods", "experiments",
              "key_results", "discussion", "limitations", "conclusions", "open_questions"):
        for it in thread.get(k) or []:
            thread_ids.update(it.get("evidence_ids") or [])
    uncovered = sorted(thread_ids - referenced_evidence)
    if uncovered:
        add("C8b", "Thread evidence is used in the deck", "warn", "minor",
            f"{len(uncovered)} thread evidence item(s) not referenced by any slide",
            {"uncovered_evidence": uncovered[:30]})
    else:
        add("C8b", "Thread evidence is used in the deck", "pass", "minor", "All thread evidence referenced")

    # C9 speaker notes
    if missing_notes:
        add("C9", "Every slide has speaker notes", "fail", "major", f"Missing notes on slides {missing_notes}")
    else:
        add("C9", "Every slide has speaker notes", "pass", "major", "All slides have notes")

    # C10 ghost deck
    titles = [s.get("title", "") for s in plan_slides if s.get("title")]
    positions = {}
    order_ok = True
    last = -1
    for s in plan_slides:
        r = s.get("role")
        if r in ROLE_ORDER:
            pos = ROLE_ORDER.index(r)
            if pos < last:
                order_ok = False
            last = max(last, pos)
    required_present = all(any(s.get("role") == r for s in plan_slides) for r in ("methods", "results", "limitations", "conclusions"))
    if not order_ok:
        add("C10", "Ghost Deck Test (action-title narrative order)", "fail", "major",
            "Slide roles are out of narrative order")
    elif not required_present:
        add("C10", "Ghost Deck Test (action-title narrative order)", "warn", "major",
            "Narrative order is valid but one of methods/results/limitations/conclusions is absent")
    else:
        add("C10", "Ghost Deck Test (action-title narrative order)", "pass", "major",
            f"{len(titles)} titles form a coherent sequence", {"titles": titles})

    # C11 inference not disguised as fact
    if inference_issues:
        add("C11", "Inferences carry hedging language", "warn", "major",
            f"{len(inference_issues)} bullet(s) use inference/uncertain evidence without a hedge", inference_issues)
    else:
        add("C11", "Inferences carry hedging language", "pass", "major", "No unhedged inference statements")

    audit = {
        "audit": "content", "deck": str(Path(deck_path).resolve()),
        "summary": _summary(checks), "checks": checks,
        "metrics": {"slide_count": len(deck_slides), "plan_slide_count": len(plan_slides),
                    "evidence_items": len(evidence), "referenced_evidence": len(referenced_evidence),
                    "evidence_coverage_ratio": round(cov_ratio, 3),
                    "figure_table_references": sorted(referenced_refs)},
        "slides": slide_reports,
    }
    return audit


def main(argv=None) -> int:
    ap = argparse.ArgumentParser(description="Audit academic content, evidence traceability and narrative.")
    ap.add_argument("--deck", required=True)
    ap.add_argument("--plan", required=True)
    ap.add_argument("--thread", required=True)
    ap.add_argument("--evidence", required=True)
    ap.add_argument("--paper-text", required=True)
    ap.add_argument("--config")
    ap.add_argument("--output", required=True)
    args = ap.parse_args(argv)
    audit = audit_content(args.deck, args.plan, args.thread, args.evidence, args.paper_text, args.config)
    errs = validate_instance(audit, "audit.schema.json")
    if errs:
        audit.setdefault("schema_errors", errs)
    write_json(args.output, audit)
    s = audit["summary"]
    print(f"audit_content: status={s['status']} checks={s['total']} passed={s['passed']} failed={s['failed']} warnings={s['warnings']}")
    return 0 if s["status"] in ("pass", "warn") else 1


if __name__ == "__main__":
    raise SystemExit(main())
