#!/usr/bin/env python3
"""Stage 3 - Presentation planning: normalize an agent plan or build a deterministic one."""
from __future__ import annotations

import argparse
import math
import re
import sys
from pathlib import Path

SCRIPT_DIR = Path(__file__).resolve().parent
if str(SCRIPT_DIR) not in sys.path:
    sys.path.insert(0, str(SCRIPT_DIR))

from common import (clip, ensure_dir, has_cjk, near_duplicate, normalize_ws, now_iso, read_json,
                    validate_instance, write_json)

CATEGORY_TO_ROLE = {
    "background": "background", "problem": "problem", "motivation": "motivation",
    "research_questions": "problem", "methods": "methods", "experiments": "experiments",
    "key_results": "results", "discussion": "discussion", "limitations": "limitations",
    "conclusions": "conclusions", "open_questions": "conclusions",
}
ROLE_ALIASES = {
    "cover": "title", "title": "title", "intro": "title", "section": "section",
    "background": "background", "context": "background", "motivation": "background",
    "problem": "problem", "research_question": "problem", "rq": "problem",
    "method": "methods", "methods": "methods", "methodology": "methods",
    "experiment": "experiments", "experiments": "experiments", "setup": "experiments",
    "result": "results", "results": "results", "findings": "results",
    "discussion": "discussion", "limitation": "limitations", "limitations": "limitations",
    "conclusion": "conclusions", "conclusions": "conclusions", "summary": "conclusions",
    "references": "references", "acknowledgments": "conclusions",
}
NARRATIVE_ORDER = ["title", "background", "problem", "methods", "experiments", "results",
                   "discussion", "limitations", "conclusions"]
ROLE_LABEL = {
    "background": "Background & motivation", "problem": "Research question", "methods": "Method",
    "experiments": "Experimental setup", "results": "Key results", "discussion": "Discussion",
    "limitations": "Limitations", "conclusions": "Conclusions", "title": "Title",
}
ROLE_LABEL_ZH = {
    "background": "背景与动机", "problem": "研究问题", "methods": "研究方法",
    "experiments": "实验设置", "results": "主要结果", "discussion": "讨论",
    "limitations": "研究局限", "conclusions": "结论", "title": "标题",
}


def _label(role: str, lang: str = "en") -> str:
    if lang == "zh":
        return ROLE_LABEL_ZH.get(role, role)
    return ROLE_LABEL.get(role, role)


def normalize_title(text: str, max_len: int = 110) -> str:
    """Turn a claim sentence into a concise title without mid-phrase ellipses.

    Uses a complete leading clause when the sentence is too long, so the title never
    ends with '...' or cuts a word in half. Agent-authored action titles are preserved
    by normalize_plan and bypass this function.
    """
    s = normalize_ws(text)
    s = re.sub(r"^(however|moreover|in this paper|in this work|here|therefore|thus|consequently|similarly|specifically|notably|"
               r"results? show(?:s)? that|our results? show(?:s)? that|experiments? show(?:s)? that|we find that|we show that|"
               r"结果表明[，,:：]?|实验表明[，,:：]?)\s*[,:]?\s*", "", s, flags=re.I)
    # first sentence
    m = re.match(r"^(.+?[.!?])(?:\s|$)", s)
    if m:
        s = m.group(1)
    if s.endswith("."):
        s = s[:-1]
    if has_cjk(s) and max_len > 70:
        # Chinese titles are far denser: prefer the first complete clause at a punctuation mark
        limit = 38
        if len(s) > limit:
            parts = re.split(r"[，；。！？]", s, maxsplit=1)
            cand = parts[0].strip()
            if len(cand) >= 8:
                s = cand
        if len(s) > limit:
            s = s[:limit].rstrip("，；、 ")
        return s
    if len(s) > max_len:
        # strong clause boundaries -> keep a complete leading clause (comma + connector/gerund/article)
        parts = re.split(
            r"(?<=[A-Za-z0-9\)])(?:\s*;\s*|,\s*(?=(?:[A-Za-z]+ing\b|however\b|but\b|while\b|whereas\b|although\b|"
            r"though\b|and\b|which\b|that\b|compared\b|a\b|an\b|the\b|to\b))|"
            r"\s+(?=(?:however|but|while|whereas)\b))",
            s, maxsplit=1, flags=re.I)
        cand = parts[0].strip(" ,;:-")
        if len(cand) >= 22:
            s = cand
    if len(s) > max_len:
        cut = s[:max_len].rsplit(" ", 1)[0].rstrip(" ,;:-")
        if cut:
            s = cut
    return s[:1].upper() + s[1:] if s else s


def _ev_ids(item):
    return [str(x) for x in (item.get("evidence_ids") or [])]


def _normalize_ref(ref: str) -> str:
    s = normalize_ws(ref)
    s = re.sub(r"^(fig(?:ure)?s?)\.?\s*", "Figure ", s, flags=re.I)
    s = re.sub(r"^(tab(?:le)?s?)\.?\s*", "Table ", s, flags=re.I)
    s = re.sub(r"^figure\s+", "Figure ", s, flags=re.I)
    s = re.sub(r"^table\s+", "Table ", s, flags=re.I)
    return s.strip()


def _figure_lookup(evidence_db: dict) -> tuple[dict, dict]:
    by_ref = {}
    fig_ev = {}
    for f in evidence_db.get("figures", []):
        if f.get("id"):
            by_ref[_normalize_ref(f["id"])] = f
    for e in evidence_db.get("evidence", []):
        fid = e.get("figure_id")
        if fid:
            fig_ev[_normalize_ref(fid)] = e.get("evidence_id")
        t = e.get("type")
        if t in ("figure", "table"):
            src = e.get("source") or {}
            ref = src.get("figure") or src.get("table")
            if ref:
                fig_ev.setdefault(_normalize_ref(ref), e.get("evidence_id"))
    return by_ref, fig_ev


def normalize_plan(plan: dict, evidence_db: dict, task_config: dict, profile: dict | None) -> tuple[dict, list[str]]:
    """Normalize an agent-authored slide plan into the internal shape."""
    warnings = []
    slides_in = plan.get("slides") if isinstance(plan, dict) else plan
    if not isinstance(slides_in, list):
        raise ValueError("slide plan must contain a 'slides' list")
    figs, fig_ev = _figure_lookup(evidence_db)
    ev_ids = {e["evidence_id"] for e in evidence_db.get("evidence", [])}
    slides = []
    for i, raw in enumerate(slides_in, 1):
        if not isinstance(raw, dict):
            continue
        role = ROLE_ALIASES.get(str(raw.get("role", "")).strip().lower(), str(raw.get("role", "content")).strip().lower())
        title = normalize_ws(raw.get("title") or raw.get("action_title") or "")
        if not title:
            title = ROLE_LABEL.get(role, "Slide")
            warnings.append(f"slide {i}: missing title; used '{title}'")
        content_in = raw.get("content") or []
        content = []
        if isinstance(content_in, str):
            content_in = [content_in]
        for c in content_in:
            if isinstance(c, str):
                content.append({"text": normalize_ws(c), "evidence_ids": [], "level": 0})
            elif isinstance(c, dict) and normalize_ws(c.get("text")):
                content.append({"text": normalize_ws(c.get("text")), "evidence_ids": _ev_ids(c),
                                "level": int(c.get("level", 0) or 0),
                                **{k: v for k, v in c.items() if k not in ("text", "evidence_ids", "level")}})
        visuals_in = raw.get("visuals") or raw.get("figures") or []
        if isinstance(visuals_in, dict):
            visuals_in = [visuals_in]
        visuals = []
        for v in visuals_in:
            if isinstance(v, str):
                v = {"reference": v}
            if not isinstance(v, dict):
                continue
            ref = _normalize_ref(v.get("reference") or v.get("id") or "")
            if not ref:
                continue
            fig = figs.get(ref)
            vtype = v.get("type") or (fig.get("kind") if fig else "figure")
            ids = _ev_ids(v)
            if ref in fig_ev and fig_ev[ref] not in ids:
                ids.append(fig_ev[ref])
            image = v.get("image") or (fig.get("image") if fig else None)
            visuals.append({"type": vtype, "reference": ref, "evidence_ids": ids, "image": image,
                            "mode": v.get("mode", "contain") if v.get("mode") in ("contain", "crop") else "contain",
                            "caption": v.get("caption") or (fig.get("caption") if fig else "") or ref,
                            **{k: val for k, val in v.items() if k not in ("type", "reference", "evidence_ids", "image", "mode", "caption")}})
            if fig is None:
                warnings.append(f"slide {i}: visual reference '{ref}' not found in figure index")
        notes = raw.get("speaker_notes")
        if isinstance(notes, str):
            notes = {"script": notes}
        elif not isinstance(notes, dict):
            notes = {"script": ""}
        script = normalize_ws(notes.get("script") or notes.get("text") or "")
        if not script:
            script = _fallback_notes(role, title, content)
            warnings.append(f"slide {i}: speaker notes generated because the plan had none")
        lr = raw.get("layout_requirements") or {}
        if not lr.get("preferred_layout"):
            lr["preferred_layout"] = "cover" if role == "title" else (
                "picture" if role == "results" and visuals else "title_content")
        if visuals and role == "results" and str(lr.get("preferred_layout", "")).startswith("title"):
            # prefer a picture layout only if the template has one; build decides fallback
            pass
        uncertainty = raw.get("uncertainty") or []
        if isinstance(uncertainty, str):
            uncertainty = [uncertainty] if uncertainty else []
        qc = raw.get("quality_constraints") or {}
        qc.setdefault("preserve_numbers", True)
        qc.setdefault("preserve_qualifiers", True)
        slides.append({
            "slide_id": i, "role": role, "title": title,
            "key_message": normalize_ws(raw.get("key_message") or (content[0]["text"] if content else title)),
            "content": content, "visuals": visuals,
            "layout_requirements": lr, "speaker_notes": {"script": script, **{k: v for k, v in notes.items() if k != "script"}},
            "uncertainty": uncertainty, "quality_constraints": qc,
        })
    meta = dict(plan.get("meta") or {}) if isinstance(plan, dict) else {}
    meta.setdefault("generator", "agent_supplied" if not plan.get("meta", {}).get("generator") else plan["meta"]["generator"])
    out = {"meta": meta, "slides": slides}
    return out, warnings


def _fallback_notes(role: str, title: str, content: list[dict], lang: str = "en") -> str:
    if lang == "zh":
        if role == "title":
            return f"介绍报告题目：{title}。说明研究领域以及听众应记住的核心信息。"
        return (f"先点明本页要点：{title}。随后按顺序逐条说明，数字和限定条件按原文保留；"
                f"如有图表，请指向对应图表并说明其来源。")
    if role == "title":
        return f"Introduce the talk: {title}. State the research area and what the audience should take away."
    return (f"Open by stating the message of this slide: {title}. Walk through each point in order, "
            f"preserve every number and qualifier exactly as written, and point the audience to the cited figure or table when present.")


def _make_slide(role, title, items, visuals=None, preferred_layout=None, key_message=None, lang="en"):
    # Dedupe near-identical extractive sentences (e.g. abstract vs method versions of the same claim);
    # keep the richer/longer version when two candidates overlap.
    candidates = []
    for it in items:
        txt = normalize_ws(it.get("text", ""))
        if not txt:
            continue
        dup_idx = next((i for i, c in enumerate(candidates) if near_duplicate(txt, c["text"])), None)
        if dup_idx is not None:
            # merge evidence provenance from collapsed near-duplicate sentences
            merged_ids = list(dict.fromkeys(list(candidates[dup_idx]["evidence_ids"]) + list(_ev_ids(it))))
            if len(txt) > len(candidates[dup_idx]["text"]) + 20:
                candidates[dup_idx] = {"text": txt, "evidence_ids": merged_ids, "level": 0, "_raw": it}
            else:
                candidates[dup_idx]["evidence_ids"] = merged_ids
            continue
        candidates.append({"text": txt, "evidence_ids": list(_ev_ids(it)), "level": 0, "_raw": it})

    # The action title is often the first sentence (or its leading clause); do not repeat it as a bullet
    # when other content remains. Keep its evidence IDs on a remaining bullet so coverage stays complete.
    if len(candidates) > 1:
        kept, dropped_ids = [], []
        for c in candidates:
            if near_duplicate(c["text"], title, threshold=0.78):
                dropped_ids.extend(c["evidence_ids"])
            else:
                kept.append(c)
        if kept:
            if dropped_ids:
                kept[0]["evidence_ids"] = list(dict.fromkeys(kept[0]["evidence_ids"] + dropped_ids))
            candidates = kept

    content = [{"text": c["text"], "evidence_ids": c["evidence_ids"], "level": 0} for c in candidates]
    slides = {
        "role": role, "title": normalize_ws(title), "key_message": key_message or (content[0]["text"] if content else title),
        "content": content, "visuals": visuals or [],
        "layout_requirements": {"preferred_layout": preferred_layout or ("cover" if role == "title" else "title_content")},
        "speaker_notes": {"script": _fallback_notes(role, title, content, lang)},
        "uncertainty": [], "quality_constraints": {"preserve_numbers": True, "preserve_qualifiers": True},
    }
    return slides


def _pick_visuals(role, items, figures, used_ids, fig_evidence, max_n=1):
    """Pick figure/table visuals relevant to a slide's result items."""
    if role not in ("results", "methods", "experiments"):
        return []
    texts = " ".join(i.get("text", "") for i in items).lower()
    words = set(re.findall(r"[a-z]{4,}", texts))
    scored = []
    for f in figures:
        fid = f.get("id")
        if not fid or fid in used_ids:
            continue
        if not f.get("image"):
            continue
        cap_words = set(re.findall(r"[a-z]{4,}", (f.get("caption") or "").lower()))
        overlap = len(words & cap_words)
        # match explicit figure mention in item text
        mention = 3 if re.search(re.escape(fid).replace(r"\ ", r"\s*"), texts) else 0
        scored.append((overlap + mention, f))
    scored.sort(key=lambda x: x[0], reverse=True)
    out = []
    for score, f in scored[:max_n]:
        fid = f["id"]
        used_ids.add(fid)
        ev_ids = [fig_evidence[fid]] if fid in fig_evidence else []
        out.append({"type": f.get("kind", "figure"), "reference": fid, "evidence_ids": ev_ids,
                    "image": f.get("image"), "mode": "contain", "caption": clip(f.get("caption", ""), 180)})
    return out


def _chunk(items, n):
    return [items[i:i + n] for i in range(0, len(items), n)]


def plan_from_thread(thread: dict, evidence_db: dict, task_config: dict, profile: dict | None,
                     figure_index: dict | None = None) -> dict:
    """Deterministic planner that turns the research thread into a narrative plan."""
    figures = (figure_index or {}).get("figures") or evidence_db.get("figures") or []
    _, fig_ev = _figure_lookup(evidence_db)
    lang = task_config.get("language", "en")
    duration = float(task_config.get("duration_minutes", 10))
    rng = task_config.get("slide_count_range") or {}
    hard_min, hard_max = rng.get("min"), rng.get("max")
    target = max(6, min(16, int(round(duration * 1.1)) + 1))
    if hard_min is not None:
        target = max(target, int(hard_min))
    if hard_max is not None:
        target = min(target, int(hard_max))

    paper_title = task_config.get("title") or thread.get("paper_title") or "Research Presentation"
    used_figures = set()

    def items(key, limit=10):
        out = []
        for it in (thread.get(key) or [])[:limit]:
            if isinstance(it, str):
                it = {"text": it, "evidence_ids": []}
            out.append({"text": it.get("text", ""), "evidence_ids": it.get("evidence_ids", [])})
        return [x for x in out if x["text"]]

    bg = items("background", 6) + items("motivation", 4)
    problem_items = items("problem", 4)
    rq = items("research_questions", 3)
    methods = items("methods", 8)
    experiments = items("experiments", 6)
    results = items("key_results", 8)
    discussion = items("discussion", 4)
    limitations = items("limitations", 5)
    conclusions = items("conclusions", 6) + items("open_questions", 2)

    def first_title(its, fallback):
        return normalize_title(its[0]["text"]) if its else fallback

    def role_title(its, role, fallback):
        if role == "experiments":
            for cue in ("we evaluate", "we test", "we benchmark", "we conduct", "we use",
                        "evaluate", "dataset", "benchmark", "setup", "评估", "基准", "数据集", "实验"):
                for it in its:
                    low = it["text"].lower()
                    if cue in low and not re.search(r"\d+(?:\.\d+)?\s*%", it["text"]):
                        return normalize_title(it["text"])
        return first_title(its, fallback)

    slides = []
    # cover
    cover_script = (f"Introduce the presentation: {paper_title}. "
                    + ("State the research area and the question the talk answers." if lang == "en"
                       else "说明研究领域与本报告要回答的问题。"))
    slides.append(_make_slide("title", paper_title, [], preferred_layout="cover",
                              key_message=clip(paper_title, 160), lang=lang))
    slides[-1]["speaker_notes"]["script"] = cover_script

    # background / motivation
    if bg:
        chunks = _chunk(bg[:6], 3)
        for ci, ch in enumerate(chunks):
            title = first_title(ch, _label("background", lang))
            if len(chunks) > 1:
                title = f"{_label('background', lang)} ({ci + 1}/{len(chunks)}): {normalize_title(ch[0]['text'], max_len=70)}"
            slides.append(_make_slide("background", title, ch, lang=lang))

    # problem + research question (title/body and near-duplicate dedupe happens in _make_slide)
    prob_all = problem_items[:2] + rq[:2]
    if prob_all:
        slides.append(_make_slide("problem", first_title(rq or problem_items, _label("problem", lang)), prob_all, lang=lang))

    # methods
    if methods:
        chunk_size = 3
        chunks = _chunk(methods, chunk_size)
        for ci, ch in enumerate(chunks):
            t = first_title(ch, _label("methods", lang))
            if len(chunks) > 1:
                t = f"{_label('methods', lang)} ({ci + 1}/{len(chunks)}): {normalize_title(ch[0]['text'], max_len=70)}"
            slides.append(_make_slide("methods", t, ch, lang=lang))

    # experiments
    if experiments:
        chunks = _chunk(experiments, 3)
        for ci, ch in enumerate(chunks):
            t = role_title(ch, "experiments", _label("experiments", lang))
            if len(chunks) > 1:
                t = f"{_label('experiments', lang)} ({ci + 1}/{len(chunks)})"
            slides.append(_make_slide("experiments", t, ch, lang=lang))

    # results with figure adaptation
    if results:
        chunks = _chunk(results, 2)
        for ci, ch in enumerate(chunks):
            vis = _pick_visuals("results", ch, figures, used_figures, fig_ev, max_n=1)
            t = first_title(ch, _label("results", lang))
            if len(chunks) > 1:
                t = f"{_label('results', lang)} ({ci + 1}/{len(chunks)}): {normalize_title(ch[0]['text'], max_len=70)}"
            # The "Picture with Caption" layout has a small title/caption area; it only suits
            # short titles with a single bullet. Long action titles use title_content and let the
            # build engine split text (55%) / image (right column) inside the template safe area.
            pref = "picture" if (vis and len(ch) <= 1 and len(t) <= 45) else "title_content"
            slides.append(_make_slide("results", t, ch, visuals=vis, preferred_layout=pref, lang=lang))

    # discussion
    if discussion:
        slides.append(_make_slide("discussion", first_title(discussion, _label("discussion", lang)), discussion[:3], lang=lang))

    # limitations (always present; never fabricate when absent)
    if limitations:
        slides.append(_make_slide("limitations", _label("limitations", lang), limitations[:4], lang=lang))
    else:
        s = _make_slide("limitations", _label("limitations", lang), [], lang=lang)
        if lang == "zh":
            s["content"] = [{"text": "原文未明确说明研究局限；本报告未自行推断。", "evidence_ids": [], "level": 0, "meta_claim": True}]
            s["key_message"] = "原文未明确说明研究局限。"
            s["uncertainty"] = ["未定位到明确的研究局限段落；交付前请人工核对。"]
            s["speaker_notes"]["script"] = "原文未明确说明研究局限，不应替作者推断局限；如报告人了解适用边界，请以报告人评论的方式说明。"
        else:
            s["content"] = [{"text": "The source text does not explicitly state limitations; no limitations were inferred.",
                             "evidence_ids": [], "level": 0, "meta_claim": True}]
            s["key_message"] = "No explicit limitations statement was located in the source."
            s["uncertainty"] = ["No explicit limitations passage located; verify before delivery."]
            s["speaker_notes"]["script"] = ("The paper does not explicitly state limitations. Do not infer limitations on its behalf; "
                                            "if the presenter knows of boundary conditions, state them as presenter commentary.")
        slides.append(s)

    # conclusions
    if conclusions:
        slides.append(_make_slide("conclusions", first_title(conclusions, _label("conclusions", lang)), conclusions[:4], lang=lang))

    # --- fit to slide budget ------------------------------------------------
    def total():
        return len(slides)

    # too many: merge or trim optional content (never drop the limitations slide or conclusions)
    while hard_max is not None and total() > hard_max:
        # 1) merge discussion into conclusions
        di = next((i for i, s in enumerate(slides) if s["role"] == "discussion"), None)
        if di is not None and di + 1 < total():
            disc = slides.pop(di)
            ci = next((i for i, s in enumerate(slides) if s["role"] == "conclusions"), None)
            if ci is not None:
                slides[ci]["content"] = disc["content"][:2] + slides[ci]["content"] if False else disc["content"][:1] + slides[ci]["content"]
            continue
        # 2) merge problem into background if both exist
        pi = next((i for i, s in enumerate(slides) if s["role"] == "problem"), None)
        bi = next((i for i, s in enumerate(slides) if s["role"] == "background"), None)
        if pi is not None and bi is not None:
            slides[bi]["content"] += slides[pi]["content"][:2]
            slides.pop(pi)
            continue
        # 3) merge experiments into methods
        ei = next((i for i, s in enumerate(slides) if s["role"] == "experiments"), None)
        mi = next((i for i, s in enumerate(slides) if s["role"] == "methods"), None)
        if ei is not None and mi is not None:
            slides[mi]["content"] += slides[ei]["content"][:2]
            slides.pop(ei)
            continue
        # 4) merge extra split slides of a role via content combining
        merged = False
        for role in ("methods", "results", "background", "experiments", "conclusions"):
            idxs = [i for i, s in enumerate(slides) if s["role"] == role]
            if len(idxs) >= 2:
                a, b = idxs[0], idxs[1]
                slides[a]["content"] += slides[b]["content"]
                if slides[b]["visuals"] and not slides[a]["visuals"]:
                    slides[a]["visuals"] = slides[b]["visuals"]
                slides.pop(b)
                merged = True
                break
        if merged:
            continue
        # 5) trim content on the largest non-cover slide to 2 bullets
        cands = [s for s in slides if s["role"] not in ("title", "limitations") and len(s["content"]) > 2]
        if cands:
            max(cands, key=lambda s: len(s["content"]))["content"] = max(cands, key=lambda s: len(s["content"]))["content"][:2]
            continue
        break

    # too few: split content slides with >1 bullets
    while hard_min is not None and total() < hard_min:
        split_done = False
        for role in ("methods", "results", "conclusions", "experiments", "background"):
            for i, s in enumerate(slides):
                if s["role"] == role and len(s["content"]) >= 2:
                    mid = math.ceil(len(s["content"]) / 2)
                    first = dict(s)
                    first["content"] = s["content"][:mid]
                    first["visuals"] = s["visuals"][:1]
                    first["title"] = f"{_label(s['role'], lang)} (1/2): {normalize_title(first['content'][0]['text'], max_len=70)}" if first["content"] else s["title"]
                    second = dict(s)
                    second["content"] = s["content"][mid:]
                    second["visuals"] = []
                    second["title"] = f"{_label(s['role'], lang)} (2/2): {normalize_title(second['content'][0]['text'], max_len=70)}" if second["content"] else s["title"]
                    slides[i:i + 1] = [first, second]
                    split_done = True
                    break
            if split_done:
                break
        if not split_done:
            break

    # renumber and finalize metadata
    for i, s in enumerate(slides, 1):
        s["slide_id"] = i
    meta = {
        "generator": "deterministic_planner",
        "paper_title": paper_title,
        "language": lang,
        "duration_minutes": duration,
        "target_slide_count": target,
        "slide_count": len(slides),
        "roles": [s["role"] for s in slides],
        "ghost_deck": [s["title"] for s in slides],
    }
    plan = {"meta": meta, "slides": slides}
    return plan


def main(argv=None) -> int:
    ap = argparse.ArgumentParser(description="Build or normalize the slide plan.")
    ap.add_argument("--analysis-dir", required=True, help="analysis directory with thread/evidence")
    ap.add_argument("--output", required=True, help="output slide_plan.json")
    ap.add_argument("--plan", help="agent-authored slide_plan.json to normalize (optional)")
    ap.add_argument("--task-config", help="task_config.json (required for deterministic planning)")
    ap.add_argument("--template-profile", help="template_profile.json (optional)")
    args = ap.parse_args(argv)
    adir = Path(args.analysis_dir)
    thread = read_json(adir / "research_thread.json")
    ev = read_json(adir / "evidence_database.json")
    cfg = read_json(args.task_config, {}) if args.task_config else {}
    profile = read_json(args.template_profile) if args.template_profile else None
    if args.plan:
        raw = read_json(args.plan)
        plan, warnings = normalize_plan(raw, ev, cfg, profile)
        errs = validate_instance(plan, "slide_plan.schema.json")
        if errs:
            warnings += ["schema: " + e for e in errs]
        plan.setdefault("meta", {})["normalized_from_agent_plan"] = True
    else:
        plan = plan_from_thread(thread, ev, cfg, profile)
        warnings = []
    write_json(args.output, plan)
    print(f"slide_plan ok: slides={len(plan['slides'])} generator={plan['meta'].get('generator')} warnings={len(warnings)}")
    for w in warnings[:10]:
        print("warning:", w)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
