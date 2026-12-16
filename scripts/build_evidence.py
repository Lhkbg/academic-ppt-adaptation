#!/usr/bin/env python3
"""Stage 2b - Build evidence database and normalized research thread."""
from __future__ import annotations

import argparse
import re
import sys
from pathlib import Path

SCRIPT_DIR = Path(__file__).resolve().parent
if str(SCRIPT_DIR) not in sys.path:
    sys.path.insert(0, str(SCRIPT_DIR))

from common import (clip, ensure_dir, extract_numeric_tokens, has_cjk, near_duplicate,
                    normalize_match_text, normalize_ws, now_iso, read_json, split_sentences,
                    validate_instance, write_json)

THREAD_KEYS = ["background", "problem", "motivation", "research_questions", "methods",
               "experiments", "key_results", "discussion", "limitations", "conclusions", "open_questions"]
CAT_TO_TYPE = {
    "background": "background", "problem": "problem", "motivation": "motivation",
    "research_questions": "research_question", "methods": "method", "experiments": "experiment",
    "key_results": "experimental_result", "discussion": "discussion", "limitations": "limitation",
    "conclusions": "conclusion", "open_questions": "open_question",
}

RESULT_CUES = ("outperform", "improve", "achiev", "increase", "decrease", "reduce", "higher", "lower",
               "better", "accuracy", "precision", "recall", "f1", "auc", "error", "gain", "significant",
               "结果", "提高", "降低", "优于", "准确率", "提升", "达到", "准确")
METHOD_CUES = ("we propose", "we present", "we introduce", "we develop", "our method", "our approach",
               "our model", "framework", "architecture", "algorithm", "formulate", "objective",
               "我们提出", "本文提出", "方法", "模型", "模块", "算法")
PROBLEM_CUES = ("however", "challenge", "problem", "lack", "difficult", "degrade", "degrad",
                "bottleneck", "fail", "issue", "constraint", "remains", "insufficient", "gap",
                "然而", "问题", "挑战", "不足", "困难", "瓶颈", "下降", "可靠性")
MOTIVATION_CUES = ("motivat", "aim", "to address", "to overcome", "inspired", "therefore", "to fill",
                   "to solve", "为了", "旨在", "动机")
RQ_CUES = ("we investigate", "we study", "we address", "we ask", "research question", "we aim",
           "we examine", "we explore", "this paper investigates", "in this paper", "we seek",
           "本文研究", "研究问题", "我们研究", "本文旨在", "研究如何")
EXPERIMENT_CUES = ("dataset", "benchmark", "baseline", "metric", "evaluate", "experiment", "implementation",
                   "split", "compared with", "compared to", "training set", "test set", "ablation",
                   "数据集", "基准", "实验", "指标", "对比", "评估")
CONCLUSION_CUES = ("conclude", "in summary", "in conclusion", "we show", "demonstrate", "we find",
                   "this paper shows", "贡献", "结论", "表明", "证明", "本文提出", "未来工作")
LIMIT_CUES = ("limitation", "limited", "future work", "does not", "cannot", "remains", "restricted", "only",
              "assume", "assumption", "not been evaluated", "局限", "不足", "未来工作", "尚未", "仅")
SKIP_SENT_RE = re.compile(r"^(figure|fig\.|table|tab\.)\s*[\dIVXLC]+", re.I)


def _norm(text: str) -> str:
    return normalize_match_text(text)


def _loose(text: str) -> str:
    return re.sub(r"[\s\-–—]+", "", str(text or "").lower())


def _paper_pages(paper_text: dict) -> dict[int, str]:
    return {int(p["page"]): p.get("text", "") for p in paper_text.get("pages", [])}


def locate_text(text: str, page: int | None, pages: dict[int, str]) -> dict:
    """Verify evidence text against extracted page text."""
    t = normalize_ws(text)
    if not t:
        return {"verified": False, "status": "empty", "found_pages": []}
    if page and page in pages:
        if _norm(t) in _norm(pages[page]) or _loose(t) in _loose(pages[page]):
            return {"verified": True, "status": "verified_on_page", "found_page": page, "found_pages": [page]}
    found = []
    for pno, ptxt in pages.items():
        if _norm(t) in _norm(ptxt) or _loose(t) in _loose(ptxt):
            found.append(pno)
    if page in found:
        return {"verified": True, "status": "verified_on_page", "found_page": page, "found_pages": found}
    if found:
        return {"verified": True, "status": "found_on_other_page", "found_page": found[0], "found_pages": found}
    # partial match: first 60 chars
    probe = t[:60]
    found2 = [pno for pno, ptxt in pages.items() if _norm(probe) in _norm(ptxt)]
    if found2:
        return {"verified": False, "status": "partial_match", "found_page": found2[0], "found_pages": found2}
    return {"verified": False, "status": "not_located", "found_pages": []}


def _make_evidence(ev_id, ev_type, content, source, evidence_text, confidence=1.0, interpretation="direct", **extra):
    rec = {
        "evidence_id": ev_id, "type": ev_type, "content": normalize_ws(content),
        "source": {
            "document": source.get("document", "paper"),
            "page": source.get("page"), "section": source.get("section"),
            "paragraph": source.get("paragraph"), "figure": source.get("figure"),
            "table": source.get("table"),
        },
        "evidence_text": normalize_ws(evidence_text or content),
        "confidence": float(confidence), "interpretation": interpretation,
    }
    if source.get("locator"):
        rec["source"]["locator"] = source["locator"]
    rec.update(extra)
    return rec


def _sentence_pool(paper_text: dict) -> list[dict]:
    """Split paragraphs into sentences with source metadata."""
    pool = []
    seen = set()
    for sec in paper_text.get("sections", []):
        cat = sec.get("category", "other")
        for para in sec.get("paragraphs", []):
            for sent in split_sentences(para.get("text", "")):
                s = normalize_ws(sent)
                if len(s) < (10 if has_cjk(s) else 30) or len(s) > 600:
                    continue
                if SKIP_SENT_RE.match(s):
                    continue
                key = _norm(s)
                if key in seen:
                    continue
                seen.add(key)
                pool.append({"text": s, "page": para.get("page"), "section": sec.get("name"),
                             "section_category": cat, "paragraph": para.get("paragraph")})
    return pool


def _score(sent: dict, cues: tuple, want_numbers=False) -> float:
    low = sent["text"].lower()
    length = len(sent["text"])
    if has_cjk(sent["text"]):
        base = 1.0 if 12 <= length <= 180 else 0.4
    else:
        base = 1.0 if 60 <= length <= 320 else 0.4
    score = base
    score += sum(1.2 for c in cues if c in low)
    nums = extract_numeric_tokens(sent["text"])
    if want_numbers:
        score += 2.0 if nums else -1.0
    if re.search(r"\b(et al\.|references?|http|www\.)\b", low):
        score -= 1.0
    if len(nums) > 8:
        score -= 0.4
    return score


class Selector:
    def __init__(self, pool):
        self.pool = pool
        self.chosen_norm = set()
        self.chosen_texts: list[str] = []

    def pick(self, cats, cues, max_n, want_numbers=False, min_score=-1e9):
        cands = [s for s in self.pool if s["section_category"] in cats and _norm(s["text"]) not in self.chosen_norm]
        cands.sort(key=lambda s: _score(s, cues, want_numbers), reverse=True)
        out = []
        for s in cands:
            sc = _score(s, cues, want_numbers)
            if sc < min_score:
                continue
            # avoid near-duplicates across this and all earlier picks (across slide roles)
            if any(near_duplicate(s["text"], o["text"]) for o in out):
                continue
            if any(near_duplicate(s["text"], t) for t in self.chosen_texts):
                continue
            out.append(s)
            self.chosen_norm.add(_norm(s["text"]))
            self.chosen_texts.append(s["text"])
            if len(out) >= max_n:
                break
        return out

    def pick_first(self, cat_groups, cues, max_n, want_numbers=False, min_score=-1e9):
        """Fill from higher-priority section categories before falling back to broader ones."""
        out = []
        for cats in cat_groups:
            if len(out) >= max_n:
                break
            out.extend(self.pick(cats, cues, max_n - len(out), want_numbers, min_score))
        return out


def deterministic_thread(paper_text: dict, figure_index: dict, document_name: str, max_per_category: dict | None = None) -> tuple[dict, list[dict]]:
    mx = {"background": 3, "problem": 2, "motivation": 2, "research_questions": 2, "methods": 4,
          "experiments": 3, "key_results": 4, "discussion": 2, "limitations": 3, "conclusions": 3,
          "open_questions": 2}
    if max_per_category:
        mx.update(max_per_category)
    pool = _sentence_pool(paper_text)
    sel = Selector(pool)
    sections: dict[str, list[dict]] = {k: [] for k in THREAD_KEYS}
    confidence_by: dict[int, float] = {}

    def add(key, sents, conf=0.9):
        for s in sents:
            sections[key].append(s)
            confidence_by[id(s)] = conf

    # background: abstract + introduction (exclude Front Matter: title/authors are not claims)
    background_cues = ("recent", "however", "important", "widely", "challenge",
                       "近年来", "广泛", "然而", "重要", "挑战", "不足")
    add("background", sel.pick({"abstract", "background"}, background_cues, mx["background"], min_score=1.2))
    # Research question before problem/motivation so aim sentences are not consumed by broader cues.
    rq = sel.pick({"abstract", "background", "other"}, RQ_CUES, mx["research_questions"], min_score=2.0)
    # only accept question-like or aim-like sentences
    rq = [s for s in rq if any(c in s["text"].lower() for c in RQ_CUES) or s["text"].strip().endswith(("?", "？"))]
    add("research_questions", rq)
    add("problem", sel.pick({"abstract", "background", "discussion", "other"}, PROBLEM_CUES, mx["problem"], min_score=2.0))
    add("motivation", sel.pick({"abstract", "background", "other"}, MOTIVATION_CUES, mx["motivation"], min_score=2.0))
    methods = sel.pick_first([{"method"}, {"abstract", "other"}], METHOD_CUES, mx["methods"], min_score=2.0)
    add("methods", methods)
    # Prefer dedicated experiment/setup paragraphs; fall back to abstract only if none exist.
    exps = sel.pick_first([{"experiment"}, {"method", "other"}], EXPERIMENT_CUES, mx["experiments"], min_score=2.5)
    if not exps:
        exps = sel.pick({"abstract"}, EXPERIMENT_CUES, mx["experiments"], min_score=2.5)
    add("experiments", exps)
    results = sel.pick_first([{"result"}, {"discussion", "other"}, {"abstract"}], RESULT_CUES,
                             mx["key_results"], want_numbers=True, min_score=2.0)
    add("key_results", results)
    add("discussion", sel.pick({"discussion", "result", "other"}, ("suggest", "indicate", "consistent", "compared", "outperform", "explain"), mx["discussion"], min_score=2.0))
    # explicit limitations section takes priority regardless of cue strength
    lim_explicit = sel.pick({"limitation"}, LIMIT_CUES, mx["limitations"], min_score=-1e9)
    add("limitations", lim_explicit, conf=0.9)
    if len(lim_explicit) < mx["limitations"]:
        extra = sel.pick({"abstract", "discussion", "conclusion", "method", "experiment", "result", "other"},
                         LIMIT_CUES, mx["limitations"] - len(lim_explicit), min_score=1.5)
        add("limitations", extra, conf=0.8)
    add("conclusions", sel.pick_first([{"conclusion"}, {"discussion", "other"}, {"abstract"}],
                                      CONCLUSION_CUES, mx["conclusions"], min_score=2.0))
    add("open_questions", sel.pick({"limitation", "conclusion", "discussion", "other"},
                                   ("future work", "remains", "open question", "we leave", "further research",
                                    "未来工作", "尚未", "有待"), mx["open_questions"], min_score=2.0))

    # Fallbacks: research question from problem/method if absent (marked as inference)
    inferred_rq = False
    if not sections["research_questions"]:
        seed = (sections["problem"] or sections["motivation"] or sections["methods"])[:1]
        if seed:
            s = dict(seed[0])
            sections["research_questions"].append(s)
            confidence_by[id(s)] = 0.75
            inferred_rq = True
    # Methods fallback from abstract sentences
    if not sections["methods"]:
        add("methods", sel.pick({"abstract", "method", "other"}, ("we ", "our "), mx["methods"], min_score=1.0))
    # Limitations fallback from any sentences with explicit limitation cues
    if not sections["limitations"]:
        extra = sel.pick({"abstract", "conclusion", "discussion", "method", "experiment", "result", "other"},
                         ("limitation", "limitations", "局限", "不足之处"), mx["limitations"], min_score=1.5)
        add("limitations", extra, conf=0.8)

    evidence = []
    ev_counter = 0
    thread = {k: [] for k in THREAD_KEYS}
    for key in THREAD_KEYS:
        for s in sections[key]:
            ev_counter += 1
            ev_id = f"E{ev_counter:03d}"
            src = {"document": document_name, "page": s["page"], "section": s["section"],
                   "paragraph": s["paragraph"], "figure": None, "table": None,
                   "locator": f"p.{s['page']} §{s['section']} ¶{s['paragraph']}"}
            is_inferred_rq = key == "research_questions" and inferred_rq and s is sections["research_questions"][0]
            ev = _make_evidence(ev_id, CAT_TO_TYPE[key], s["text"], src, s["text"],
                                confidence=confidence_by.get(id(s), 0.9),
                                interpretation="direct")
            page_text = ("The paper appears to address: " if not has_cjk(s["text"]) else "本文可能研究：") + s["text"]
            if is_inferred_rq:
                ev["interpretation"] = "inference"
                ev["note"] = "Research question inferred from a problem/method statement; verify wording."
            evidence.append(ev)
            thread[key].append({"text": page_text if is_inferred_rq else s["text"], "evidence_ids": [ev_id],
                                "source": {"page": s["page"], "section": s["section"],
                                           "locator": src["locator"]}})

    # Figure captions as evidence (for visuals)
    for fig in figure_index.get("figures", []):
        ev_counter += 1
        ev_id = f"E{ev_counter:03d}"
        src = {"document": document_name, "page": fig.get("page"), "section": None, "paragraph": None,
               "figure": fig["id"] if fig.get("kind") == "figure" else None,
               "table": fig["id"] if fig.get("kind") == "table" else None,
               "locator": f"p.{fig.get('page')} {fig['id']}"}
        evidence.append(_make_evidence(ev_id, "figure" if fig.get("kind") == "figure" else "table",
                                       fig.get("caption", ""), src, fig.get("caption", ""),
                                       confidence=0.9, interpretation="direct",
                                       figure_id=fig["id"]))
        # attach figure evidence id to thread metadata list
    missing = [k for k in THREAD_KEYS if not thread.get(k)]
    thread_obj = {
        "paper_title": paper_text.get("title_guess") or "",
        "document": document_name,
        "language": paper_text.get("language", "en"),
        **thread,
        "missing_sections": missing,
        "metadata": {"generator": "deterministic_extraction", "evidence_count": len(evidence),
                     "inferred_research_question": bool(inferred_rq),
                     "limitations_explicit": bool(sections["limitations"]),
                     "method": "heuristic sentence selection over extracted sections; review before delivery"},
    }
    return thread_obj, evidence


def _normalize_thread_item(item, key):
    if isinstance(item, str):
        return {"text": normalize_ws(item), "evidence_ids": [], "_raw": item, "text": normalize_ws(item)}
    if not isinstance(item, dict):
        return None
    text = normalize_ws(item.get("text") or item.get("content") or item.get("claim") or "")
    if not text:
        return None
    out = dict(item)
    out["text"] = text
    out["evidence_ids"] = list(item.get("evidence_ids") or [])
    return out


def build_evidence(output_dir, thread_path=None, evidence_path=None, max_per_category=None) -> dict:
    output_dir = ensure_dir(Path(output_dir))
    paper_text = read_json(output_dir / "paper_text.json")
    if paper_text is None:
        raise FileNotFoundError(f"paper_text.json not found in {output_dir}; run extract_paper.py first")
    figure_index = read_json(output_dir / "figure_index.json", {"figures": []})
    pages = _paper_pages(paper_text)
    document = paper_text.get("document", "paper")
    warnings = []

    if not thread_path:
        thread, evidence = deterministic_thread(paper_text, figure_index, document, max_per_category)
        # deterministic thread pre-validated; add verification flags
        for ev in evidence:
            loc = locate_text(ev["evidence_text"], ev["source"].get("page"), pages)
            ev["verification"] = loc
            if not loc["verified"] and ev["type"] not in ("figure", "table"):
                warnings.append(f"{ev['evidence_id']}: evidence text not located exactly ({loc['status']})")
        db = {"document": document, "generator": "deterministic_extraction",
              "evidence": evidence, "figures": figure_index.get("figures", []), "warnings": warnings,
              "count": len(evidence)}
        errs = validate_instance(thread, "research_thread.schema.json")
        if errs:
            warnings.append("thread schema: " + "; ".join(errs[:5]))
        errs = validate_instance(db, "evidence.schema.json")
        if errs:
            warnings.append("evidence schema: " + "; ".join(errs[:5]))
        db["warnings"] = warnings
        write_json(output_dir / "research_thread.json", thread)
        write_json(output_dir / "evidence_database.json", db)
        return {"thread": thread, "evidence": db, "warnings": warnings}

    # --- Agent-provided thread / evidence ----------------------------------
    raw_thread = read_json(thread_path)
    if raw_thread is None:
        raise FileNotFoundError(f"thread not found: {thread_path}")
    raw_evidence = read_json(evidence_path) if evidence_path else None
    if isinstance(raw_evidence, dict):
        ev_list = list(raw_evidence.get("evidence") or [])
    elif isinstance(raw_evidence, list):
        ev_list = raw_evidence
    else:
        ev_list = []
    # evidence embedded in thread
    for item in raw_thread.get("evidence", []) if isinstance(raw_thread.get("evidence"), list) else []:
        ev_list.append(item)

    # normalize evidence records
    evidence = []
    max_id = 0
    for i, raw in enumerate(ev_list, 1):
        if not isinstance(raw, dict):
            continue
        ev_id = str(raw.get("evidence_id") or f"E{i:03d}")
        m = re.match(r"^E(\d+)$", ev_id)
        if m:
            max_id = max(max_id, int(m.group(1)))
        content = normalize_ws(raw.get("content") or raw.get("text") or raw.get("claim") or "")
        etext = normalize_ws(raw.get("evidence_text") or raw.get("text") or content)
        src = raw.get("source") or {}
        if isinstance(src, str):
            src = {"locator": src}
        src = dict(src)
        src.setdefault("document", document)
        page = src.get("page")
        try:
            page = int(page) if page is not None else None
        except Exception:
            page = None
        loc = locate_text(etext, page, pages)
        if loc["verified"] and loc.get("found_page") and page != loc["found_page"]:
            src.setdefault("claimed_page", page)
            if raw.get("allow_page_correction", True):
                src["page"] = loc["found_page"]
        if loc["status"] == "found_on_other_page" and src.get("page") is None:
            src["page"] = loc.get("found_page")
        conf = raw.get("confidence", 1.0)
        try:
            conf = float(conf)
        except Exception:
            conf = 1.0
        if not loc["verified"]:
            conf = min(conf, 0.6)
        rec = _make_evidence(ev_id, raw.get("type", "claim"), content or etext, src, etext,
                             confidence=conf, interpretation=raw.get("interpretation", "direct"),
                             verification=loc)
        for k in ("figure_id", "note", "conversion", "unit", "metadata"):
            if k in raw:
                rec[k] = raw[k]
        evidence.append(rec)
        if not loc["verified"]:
            warnings.append(f"{ev_id}: evidence text not located exactly ({loc['status']})")

    by_id = {e["evidence_id"]: e for e in evidence}
    thread = {}
    for key in THREAD_KEYS:
        items = raw_thread.get(key) or []
        norm_items = []
        for raw_item in items:
            item = _normalize_thread_item(raw_item, key)
            if not item:
                continue
            # create evidence if thread item carries a source/evidence_text but no ids
            if not item["evidence_ids"] and (item.get("evidence_text") or item.get("source")):
                max_id += 1
                ev_id = f"E{max_id:03d}"
                src = item.get("source") or {}
                if isinstance(src, str):
                    src = {"locator": src}
                src = dict(src)
                src.setdefault("document", document)
                try:
                    page = int(src.get("page")) if src.get("page") is not None else None
                except Exception:
                    page = None
                etext = normalize_ws(item.get("evidence_text") or item["text"])
                loc = locate_text(etext, page, pages)
                if loc["verified"] and loc.get("found_page") and page != loc["found_page"]:
                    src.setdefault("claimed_page", page)
                    src["page"] = loc["found_page"]
                conf = 1.0 if loc["verified"] else 0.6
                rec = _make_evidence(ev_id, CAT_TO_TYPE.get(key, "claim"), item["text"], src, etext,
                                     confidence=conf, interpretation=item.get("interpretation", "direct"),
                                     verification=loc)
                evidence.append(rec)
                by_id[ev_id] = rec
                item["evidence_ids"] = [ev_id]
                if not loc["verified"]:
                    warnings.append(f"{ev_id}: evidence text not located exactly ({loc['status']})")
            # drop unresolved ids to a warning (do not fabricate)
            valid_ids = []
            for eid in item["evidence_ids"]:
                if eid in by_id:
                    valid_ids.append(eid)
                else:
                    warnings.append(f"thread {key}: unknown evidence_id '{eid}' for item '{clip(item['text'], 60)}'")
            item["evidence_ids"] = valid_ids
            norm_items.append(item)
        thread[key] = norm_items

    thread_obj = {
        "paper_title": raw_thread.get("paper_title") or paper_text.get("title_guess") or "",
        "document": raw_thread.get("document") or document,
        "language": raw_thread.get("language") or paper_text.get("language", "en"),
        **thread,
        "missing_sections": [k for k in THREAD_KEYS if not thread.get(k)],
        "metadata": {"generator": "agent_supplied", **{k: v for k, v in (raw_thread.get("metadata") or {}).items()
                                                        if k != "generator"}},
    }
    for k in ("paper_title", "document", "language"):
        pass
    figure_index_out = raw_thread.get("figures") or figure_index.get("figures", [])
    db = {"document": document, "generator": "agent_supplied",
          "evidence": evidence, "figures": figure_index_out, "warnings": warnings, "count": len(evidence)}
    errs = validate_instance(thread_obj, "research_thread.schema.json")
    if errs:
        warnings.append("thread schema: " + "; ".join(errs[:8]))
    errs = validate_instance(db, "evidence.schema.json")
    if errs:
        warnings.append("evidence schema: " + "; ".join(errs[:8]))
    db["warnings"] = warnings
    write_json(output_dir / "research_thread.json", thread_obj)
    write_json(output_dir / "evidence_database.json", db)
    return {"thread": thread_obj, "evidence": db, "warnings": warnings}


def main(argv=None) -> int:
    ap = argparse.ArgumentParser(description="Build evidence database and normalized research thread.")
    ap.add_argument("--output-dir", required=True, help="analysis directory containing paper_text.json")
    ap.add_argument("--thread", help="agent-authored research_thread.json (optional)")
    ap.add_argument("--evidence", help="agent-authored evidence_database.json or evidence list (optional)")
    args = ap.parse_args(argv)
    res = build_evidence(args.output_dir, args.thread, args.evidence)
    t = res["thread"]
    print(f"build_evidence ok: evidence={res['evidence']['count']} "
          f"missing_sections={t.get('missing_sections')} warnings={len(res['warnings'])}")
    for w in res["warnings"][:10]:
        print("warning:", w)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
