#!/usr/bin/env python3
"""Stage 2a - Extract paper text, sections, figure/table captions and figure images."""
from __future__ import annotations

import argparse
import re
import sys
from pathlib import Path

SCRIPT_DIR = Path(__file__).resolve().parent
if str(SCRIPT_DIR) not in sys.path:
    sys.path.insert(0, str(SCRIPT_DIR))

from common import (clip, ensure_dir, extract_numeric_tokens, file_record, has_cjk, normalize_match_text,
                    normalize_ws, now_iso, read_json, split_sentences, write_json, write_text)
from pdf_tools import extract_document, pdf_word_boxes, render_page_png, render_page_region

try:
    import fitz  # optional
except Exception:
    fitz = None

CAPTION_RE = re.compile(
    r"^\s*(?P<kind>Figure|Fig\.?|Table|Tab\.?|图|表)\s*(?P<num>(?:\d+(?:\.\d+)?[a-z]?)|[IVXLC]+[a-z]?)\s*"
    r"(?P<sep>[.:|\-–—])?\s*(?P<cap>.*)$", re.I)
MENTION_RE = re.compile(r"(\bFig(?:ure)?s?\.?\s*\d+[a-z]?|\bTab(?:le)?s?\.?\s*[IVX\d]+[a-z]?|图\s*\d+(?:\.\d+)?|表\s*\d+(?:\.\d+)?)", re.I)
HEADING_NAMES = [
    "abstract", "summary", "introduction", "background", "related work", "related works",
    "literature review", "motivation", "problem statement", "problem formulation",
    "method", "methods", "methodology", "approach", "proposed method", "proposed approach",
    "model", "framework", "experiments", "experimental setup", "experiment setup",
    "evaluation", "results", "results and discussion", "experimental results",
    "discussion", "limitations", "limitation", "conclusion", "conclusions",
    "concluding remarks", "future work", "references", "bibliography", "acknowledgments",
    "acknowledgements", "appendix", "supplementary material", "materials and methods",
    "摘要", "引言", "绪论", "研究背景", "背景", "相关工作", "国内外研究现状", "研究方法", "方法",
    "实验", "实验结果", "实验设置", "结果", "结果与讨论", "讨论", "研究局限", "局限性", "局限",
    "结论", "总结", "结论与展望", "未来工作", "参考文献", "致谢", "附录",
]


def _clean_heading(line: str) -> str:
    s = normalize_ws(line)
    s = re.sub(r"^(\d+(?:\.\d+)*)[.)]?\s+", r"\1 ", s)
    return s.strip(" :.-–—。，；")

def _heading_name(line: str) -> str | None:
    raw = normalize_ws(line)
    if not raw or len(raw) > 110 or "\n" in raw:
        return None
    if re.match(r"^(fig(ure)?|table|tab\.|图|表)\s*[\dIVXLC]+", raw, re.I):
        return None
    if raw.endswith((".", ",", ";", ":", "。", "，", "；", "：")):
        return None
    # numbered heading: "3 Methods", "3.1 Dataset Split", "3 方法"
    m = re.match(r"^(\d+(?:\.\d+)*)[.)]?\s+([A-Z\u4e00-\u9fff][A-Za-z0-9 ,\-/&\u4e00-\u9fff]{1,80})$", raw)
    if m:
        title = m.group(2).strip()
        if has_cjk(title):
            if 2 <= len(title) <= 40 and not re.search(r"[。！？；，]", title):
                return raw
        else:
            words = title.split()
            if 1 <= len(words) <= 12:
                ok_words = sum(1 for w in words if w[:1].isupper() or w.lower() in
                               ("and", "of", "for", "with", "on", "in", "to", "a", "an", "the", "via", "under", "using"))
                if ok_words / len(words) >= 0.7 and not any(ch in title for ch in ".!?;"):
                    return raw
    low = raw.lower()
    low_clean = low.strip(" :.-–—0123456789。，；：")
    for name in HEADING_NAMES:
        if low_clean == name:
            return raw
    # all-caps short headings (e.g. "INTRODUCTION")
    letters = [c for c in raw if c.isalpha()]
    if letters and len(raw) <= 70 and sum(1 for c in letters if c.isupper()) / len(letters) > 0.9 and 1 <= len(raw.split()) <= 7:
        if raw.lower() not in ("figure", "table"):
            return raw.title() if raw.lower() not in ("abstract",) else raw.capitalize()
    return None


def section_category(heading: str) -> str:
    low = (heading or "").lower()
    if any(k in low for k in ("reference", "bibliography", "acknowledg", "appendix", "supplement",
                              "参考文献", "致谢", "附录")):
        return "ignore"
    if "limitation" in low or "threat" in low or "局限" in low or "不足" in low:
        return "limitation"
    if "future work" in low or "未来工作" in low or "展望" in low:
        return "conclusion"
    if "conclusion" in low or "concluding" in low or "summary" in low or "结论" in low or "总结" in low:
        return "conclusion"
    if "discussion" in low or "讨论" in low:
        return "discussion"
    if "result" in low or "finding" in low or "performance" in low or "结果" in low or "发现" in low:
        return "result"
    if "experiment" in low or "evaluation" in low or "setup" in low or "dataset" in low or "实验" in low or "评估" in low or ("数据" in low and "来源" not in low):
        return "experiment"
    if "method" in low or "approach" in low or "model" in low or "algorithm" in low or "framework" in low or "formulation" in low or "proposed" in low or "方法" in low or "模型" in low or "算法" in low or "框架" in low:
        return "method"
    if "related work" in low or "literature" in low or "background" in low or "相关工作" in low or "背景" in low:
        return "background"
    if "introduction" in low or "motivation" in low or "problem" in low or "引言" in low or "绪论" in low or "问题" in low:
        return "background"
    if "abstract" in low or "摘要" in low:
        return "abstract"
    return "other"


def _normalize_caption(label_kind: str, num: str) -> tuple[str, str]:
    kind = "table" if (label_kind.lower().startswith("tab") or label_kind.strip() == "表") else "figure"
    prefix = "Table" if kind == "table" else "Figure"
    return kind, f"{prefix} {num.upper() if re.fullmatch(r'[ivxlc]+', num, re.I) else num}"


def _extract_meta(pages: list[dict]) -> dict:
    first = pages[0]["text"] if pages else ""
    lines = [normalize_ws(x) for x in first.splitlines() if normalize_ws(x)]
    lines = [x for x in lines if not re.match(r"^(arxiv|doi|issn|www\.|https?://)", x, re.I)]
    title = ""
    # choose a title-like line before 'Abstract' / '摘要'
    pre = []
    for x in lines[:25]:
        if re.match(r"^(abstract|摘\s*要)\b", x, re.I):
            break
        pre.append(x)
    cands = [x for x in pre if 12 <= len(x) <= 220 and not re.search(r"@|\buniversity\b|\bjournal\b|vol\.", x, re.I)]
    if cands:
        merged = []
        author_like = re.compile(r"(@|\band\b|,.*,|university|institute|department|laboratory|school|college|"
                                 r"大学|学院|研究所|研究院|实验室|，.*，|、)", re.I)
        for x in cands[:3]:
            if merged and author_like.search(x):
                break
            merged.append(x)
        merged_text = normalize_ws(" ".join(merged))
        if 12 <= len(merged_text) <= 220:
            title = merged_text
    authors = []
    if title and title in lines:
        idx = lines.index(title)
        for x in lines[idx + 1: idx + 4]:
            if re.match(r"^(abstract|introduction|摘\s*要|关键词|keywords)\b", x, re.I):
                continue
            if 2 <= len(x) <= 180 and (re.search(r"[A-Z][a-z]+", x) or has_cjk(x)):
                authors.append(x)
                break
    return {"title_guess": title, "authors_guess": authors}


def _continues_sentence(prev: str, nxt: str) -> bool:
    """True when ``nxt`` continues an unterminated ``prev`` fragment.

    PyMuPDF blocks can break one sentence across two blocks (e.g. "... may fail" /
    "on data from another scanner ..."). Merging them keeps claim boundaries aligned
    with sentences instead of emitting a lowercase fragment as a separate claim.
    """
    p = (prev or "").rstrip()
    n = (nxt or "").lstrip()
    if not p or not n:
        return False
    if p[-1] in ".!?。！？:：;；":
        return False
    if n[0] in "\"')]}":
        return True
    return n[0].islower() or n[0] in ",;"


def _build_sections(pages: list[dict], doc_meta: dict) -> tuple[list[dict], list[dict]]:
    """Split page blocks into heading/paragraph elements, then into sections."""
    elements = []
    para_no = 0
    for pg in pages:
        for b in pg.get("blocks", []):
            buf = []

            def flush():
                nonlocal buf, para_no
                if not buf:
                    return
                txt = normalize_ws(" ".join(buf))
                buf = []
                if not txt:
                    return
                para_no += 1
                elements.append({"kind": "para", "paragraph": para_no, "page": pg["page"],
                                 "text": txt, "bbox": b.get("bbox")})

            for line in str(b.get("text", "")).splitlines():
                raw_line = normalize_ws(line)
                if not raw_line:
                    flush()
                    continue
                if len(raw_line) <= 115:
                    h = _heading_name(raw_line)
                    if h:
                        flush()
                        if not elements or elements[-1].get("kind") != "heading" or elements[-1].get("text") != h:
                            elements.append({"kind": "heading", "page": pg["page"], "text": h})
                        continue
                buf.append(raw_line)
            flush()

    # Reconstruct nested paragraphs from pdftotext blocks: every heading starts a section.
    sections: list[dict] = []
    current = {"name": "Front Matter", "heading": "Front Matter", "category": "front",
               "start_page": 1, "end_page": 1, "paragraphs": []}
    for el in elements:
        if el["kind"] == "heading":
            h = el["text"]
            cat = section_category(h)
            if current["paragraphs"] or current["name"] != "Front Matter":
                if current["paragraphs"]:
                    current["end_page"] = current["paragraphs"][-1]["page"]
                    sections.append(current)
            num_m = re.match(r"^(\d+(?:\.\d+)*)\s", h)
            current = {"name": _clean_heading(h), "heading": h, "number": num_m.group(1) if num_m else None,
                       "category": cat, "start_page": el["page"], "end_page": el["page"], "paragraphs": []}
        else:
            paras = current["paragraphs"]
            if paras and paras[-1].get("page") == el["page"] and _continues_sentence(paras[-1]["text"], el["text"]):
                paras[-1]["text"] = normalize_ws(paras[-1]["text"] + " " + el["text"])
            else:
                paras.append({
                    "paragraph": el["paragraph"], "page": el["page"], "text": el["text"], "bbox": el.get("bbox")})
    if current["paragraphs"]:
        current["end_page"] = current["paragraphs"][-1]["page"]
        sections.append(current)

    # If no explicit abstract section, carve abstract from Front Matter/first section
    if not any(s["category"] == "abstract" for s in sections):
        for si, sec in enumerate(sections[:2]):
            for pi, p in enumerate(sec["paragraphs"]):
                if re.match(r"^\s*abstract\b", p["text"], re.I):
                    txt = re.sub(r"^\s*abstract\s*[:.\-–—]?\s*", "", p["text"], flags=re.I).strip()
                    abs_paras = [{"paragraph": p["paragraph"], "page": p["page"], "text": txt}] if txt else []
                    abs_paras += sec["paragraphs"][pi + 1: pi + 4]
                    abs_paras = [a for a in abs_paras if a["text"] and len(a["text"]) > 40]
                    if abs_paras:
                        sections.insert(si, {"name": "Abstract", "heading": "Abstract", "number": None,
                                             "category": "abstract", "start_page": abs_paras[0]["page"],
                                             "end_page": abs_paras[-1]["page"], "paragraphs": abs_paras})
                        sec["paragraphs"] = sec["paragraphs"][:pi] + sec["paragraphs"][pi + len(abs_paras) + 1:]
                        sec["paragraphs"] = [x for x in sec["paragraphs"] if not re.match(r"^\s*abstract\b", x["text"], re.I)]
                    break
            else:
                continue
            break
    sections = [s for s in sections if s["paragraphs"] or s["name"] in ("Abstract",)]
    flat = [{"paragraph": p["paragraph"], "page": p["page"], "text": p["text"], "bbox": p.get("bbox")}
            for s in sections for p in s["paragraphs"]]
    return sections, flat


def _find_captions(pages: list[dict]) -> list[dict]:
    caps = []
    for pg in pages:
        lines = pg["text"].splitlines()
        i = 0
        while i < len(lines):
            line = normalize_ws(lines[i])
            m = CAPTION_RE.match(line)
            if m and len(line) > 8:
                rest = m.group("cap").strip()
                if re.match(r"^(shows?|illustrates?|presents?|reports?|depicts?|summarizes?|compares?|gives?|lists?)\b", rest, re.I):
                    i += 1
                    continue
                kind, norm = _normalize_caption(m.group("kind"), m.group("num"))
                caption_parts = [rest] if rest else []
                j = i + 1
                if rest.endswith((".", "。", "!", "?")):
                    j = i + 1
                    lines_stop = True
                else:
                    lines_stop = False
                while not lines_stop and j < len(lines) and len(caption_parts) < 5:
                    nxt = normalize_ws(lines[j])
                    if not nxt:
                        break
                    if CAPTION_RE.match(nxt) or _heading_name(nxt):
                        break
                    if len(nxt) > 400:
                        break
                    caption_parts.append(nxt)
                    j += 1
                    if nxt.endswith((".", "。", "!", "?")):
                        break
                caption = normalize_ws((rest + " " + " ".join(caption_parts[1:])) if caption_parts else "")
                if len(caption) > 600:
                    caption = caption[:597] + "..."
                caps.append({"id": norm, "kind": kind, "number": m.group("num"),
                             "label": norm, "caption": caption, "page": pg["page"],
                             "caption_line": line, "raw": clip(" ".join([line] + caption_parts[1:]), 700)})
                i = j
                continue
            i += 1
    # de-duplicate same id on same page (running headers etc.)
    dedup, seen = [], set()
    for c in caps:
        key = (c["id"], c["page"])
        if key not in seen:
            seen.add(key)
            dedup.append(c)
    return dedup


def _in_text_mentions(pages: list[dict], caption_ids: set[str]) -> dict:
    mentions = {cid: [] for cid in caption_ids}
    for pg in pages:
        for line in pg["text"].splitlines():
            line_n = normalize_ws(line)
            if CAPTION_RE.match(line_n):
                continue
            for m in MENTION_RE.finditer(line_n):
                raw = m.group(1)
                if raw.startswith("图"):
                    cnum = re.search(r"\d+(?:\.\d+)?", raw).group(0)
                    norm = "Figure " + cnum
                elif raw.startswith("表"):
                    cnum = re.search(r"\d+(?:\.\d+)?", raw).group(0)
                    norm = "Table " + cnum
                else:
                    mk = re.match(r"^(Fig|Tab)", raw, re.I).group(1).lower()
                    num = re.search(r"([\d]+[a-z]?|[IVXLC]+[a-z]?)\s*$", raw, re.I).group(1)
                    norm = f"{'Table' if mk.startswith('tab') else 'Figure'} {num}"
                if norm in mentions:
                    if len(mentions[norm]) < 8:
                        mentions[norm].append({"page": pg["page"], "snippet": clip(line_n, 240)})
    return mentions


def _extract_images_fitz(pdf_path: str, caps: list[dict], fig_dir: Path, pages: list[dict]) -> dict:
    """Attach embedded raster images or page renders when PyMuPDF is present."""
    result = {}
    try:
        doc = fitz.open(pdf_path)
    except Exception:
        return result
    by_page = {}
    for c in caps:
        by_page.setdefault(c["page"], []).append(c)
    for pno, pcaps in by_page.items():
        page = doc[pno - 1]
        info = page.get_image_info(xrefs=True) if hasattr(page, "get_image_info") else []
        used = set()
        for k, c in enumerate(pcaps):
            if c["kind"] == "table":
                continue
            best = None
            cap_y = None
            # caption bbox from page blocks is approximate: search text line rect
            for r in page.search_for(c["label"]):
                cap_y = r.y0
                break
            for ii, im in enumerate(info):
                if ii in used:
                    continue
                bbox = im.get("bbox")
                if not bbox:
                    continue
                dist = abs(bbox[1] - cap_y) if cap_y is not None else 0
                if best is None or dist < best[0]:
                    best = (dist, ii, im)
            if best and best[0] < page.rect.height * 0.55:
                _, ii, im = best
                used.add(ii)
                xref = im.get("xref")
                if xref:
                    try:
                        ext_img = doc.extract_image(xref)
                        ext = ext_img.get("ext", "png")
                        out = fig_dir / f"page{pno:03d}_{c['id'].replace(' ', '_')}.{ext}"
                        out.write_bytes(ext_img["image"])
                        result[c["id"] + f"@{pno}"] = {"image": str(out), "image_type": "raster_embedded",
                                                       "bbox": [round(float(v), 1) for v in im["bbox"]],
                                                       "extraction_quality": "high", "notes": "Extracted embedded image object."}
                    except Exception as exc:
                        result[c["id"] + f"@{pno}"] = {"image": None, "image_type": "none",
                                                       "extraction_quality": "low", "notes": f"extract failed: {exc}"}
    doc.close()
    return result


def extract_paper(paper_path, output_dir) -> dict:
    paper_path = Path(paper_path)
    output_dir = ensure_dir(Path(output_dir))
    fig_dir = ensure_dir(output_dir / "figures")
    doc = extract_document(paper_path)
    pages = doc["pages"]
    doc_meta = _extract_meta(pages)
    sections, flat = _build_sections(pages, doc_meta)
    caps = _find_captions(pages)
    cap_ids = {c["id"] for c in caps}
    mentions = _in_text_mentions(pages, cap_ids)

    # --- figure/table images -------------------------------------------------
    image_info = {}
    if paper_path.suffix.lower() == ".pdf" and fitz is not None:
        image_info = _extract_images_fitz(str(paper_path), caps, fig_dir, pages)

    # Region crops from vector page renders (works with poppler only): locate the caption
    # line in bbox-layout output and crop the whitespace gap above (figures) / below (tables).
    crop_info = {}
    if paper_path.suffix.lower() == ".pdf" and caps:
        bbox_pages = {p["page"]: p for p in pdf_word_boxes(paper_path)}
        for c in caps:
            bp = bbox_pages.get(c["page"])
            if not bp or not bp.get("lines") or not bp.get("width"):
                continue
            lines = bp["lines"]
            label_re = re.compile(r"^(?:fig(?:ure)?|table|tab\.?|图|表)\s*" + re.escape(str(c["number"])) + r"\b", re.I)
            cap_norm = normalize_match_text(c["caption"])

            def _caption_line_match(txt):
                txt_n = normalize_match_text(txt)
                if not label_re.match(txt_n):
                    return False
                rest = re.sub(r"^(?:fig(?:ure)?|table|tab\.?|图|表)\s*" + re.escape(str(c["number"])) + r"\b", "", txt_n, count=1).strip(" .:|-–—")
                if re.match(r"^(shows?|illustrates?|presents?|reports?|depicts?|summarizes?|compares?|gives?|lists?)\b", rest):
                    return False
                probe = cap_norm[:30]
                return bool(probe and (probe in rest or rest[:30] in cap_norm))
            cap_idx = next((i for i, l in enumerate(lines) if _caption_line_match(l["text"])), None)
            if cap_idx is None:
                continue
            cap_line = lines[cap_idx]
            W, H = bp["width"], bp["height"]

            def _is_body_line(l):
                """Long, wide text lines are body paragraphs; chart/table cell labels are not."""
                words = len(l["text"].split())
                width = l["x1"] - l["x0"]
                return words >= 5 and width >= 0.30 * W and l["x0"] <= 0.60 * W

            region = None
            if c["kind"] == "figure":
                above_idxs = [ii for ii in range(cap_idx) if lines[ii]["y1"] < cap_line["y0"] - 18 and _is_body_line(lines[ii])]
                if above_idxs:
                    prev_idx = above_idxs[-1]
                    prev = lines[prev_idx]
                    # include short trailing lines of the same paragraph (e.g. "evaluation metrics.")
                    j = prev_idx + 1
                    while j < cap_idx and lines[j]["y1"] < cap_line["y0"] - 8 and lines[j]["y0"] - prev["y1"] <= 22:
                        prev = lines[j]
                        j += 1
                    top, bottom = prev["y1"] + 5, cap_line["y0"] - 3
                    if bottom - top >= 40:
                        region = {"x0": 0.05 * W, "y0": top, "x1": 0.95 * W, "y1": bottom}
                if region is None:
                    # caption above the figure (some journals): crop below the caption
                    below = [l for l in lines[cap_idx + 1:] if l["y0"] > cap_line["y1"] + 25 and _is_body_line(l)]
                    if below:
                        top, bottom = cap_line["y1"] + 4, below[0]["y0"] - 5
                    else:
                        top, bottom = cap_line["y1"] + 4, 0.92 * H
                    if bottom - top >= 60:
                        region = {"x0": 0.05 * W, "y0": top, "x1": 0.95 * W, "y1": bottom}
            else:
                below = [l for l in lines[cap_idx + 1:] if l["y0"] > cap_line["y1"] + 25 and _is_body_line(l)]
                if below:
                    top, bottom = cap_line["y1"] + 4, below[0]["y0"] - 5
                else:
                    above = [l for l in lines[:cap_idx] if l["y1"] < cap_line["y0"] - 18 and _is_body_line(l)]
                    if above:
                        prev = above[-1]
                        top, bottom = prev["y1"] + 5, cap_line["y0"] - 3
                    else:
                        top = bottom = 0
                if bottom - top >= 35:
                    region = {"x0": 0.05 * W, "y0": top, "x1": 0.95 * W, "y1": bottom}
            if not region:
                continue
            key = c["id"] + f"@{c['page']}"
            if key in image_info and image_info[key].get("image"):
                continue
            out = fig_dir / f"page{c['page']:03d}_{c['id'].replace(' ', '_')}_crop.png"
            try:
                render_page_region(paper_path, c["page"], region, out, (W, H), dpi=180)
                crop_info[key] = {
                    "image": str(out), "image_type": "page_region_crop",
                    "bbox": [round(region["x0"], 1), round(region["y0"], 1),
                             round(region["x1"], 1), round(region["y1"], 1)],
                    "extraction_quality": "medium",
                    "notes": "Cropped from a vector page render using caption/text-line gaps; verify axes, legends and labels are fully included.",
                }
            except Exception as exc:
                doc.setdefault("warnings", []).append(f"region crop failed for {c['id']} p.{c['page']}: {exc}")

    pages_with_caps = {}
    for c in caps:
        pages_with_caps.setdefault(c["page"], []).append(c)
    page_render_cache: dict[int, str] = {}
    for pno in pages_with_caps:
        needs = any((c["id"] + f"@{pno}") not in image_info and (c["id"] + f"@{pno}") not in crop_info
                    for c in pages_with_caps[pno])
        if needs:
            try:
                out = fig_dir / f"page_{pno:03d}.png"
                if not out.exists():
                    render_page_png(paper_path, pno, out, dpi=120)
                page_render_cache[pno] = str(out)
            except Exception as exc:
                page_render_cache[pno] = ""
                doc.setdefault("warnings", []).append(f"page {pno} render failed: {exc}")

    figures = []
    for c in caps:
        key = c["id"] + f"@{c['page']}"
        rec = {
            "id": c["id"], "kind": c["kind"], "number": c["number"], "label": c["label"],
            "caption": c["caption"], "page": c["page"],
            "in_text_mentions": mentions.get(c["id"], []),
            "image": None, "image_type": "none", "extraction_quality": "none", "notes": "",
            "caption_bbox": c.get("bbox"),
        }
        if key in image_info and image_info[key].get("image"):
            rec.update(image_info[key])
        elif key in crop_info:
            rec.update(crop_info[key])
        elif page_render_cache.get(c["page"]):
            rec.update({"image": page_render_cache[c["page"]], "image_type": "page_render",
                        "extraction_quality": "medium" if c["kind"] == "figure" else "low",
                        "notes": "Full-page render; crop manually to the figure/table region before use."})
        else:
            rec["notes"] = "No image object or page render available."
        figures.append(rec)

    # ambiguous duplicate IDs (same figure label on multiple pages)
    id_counts = {}
    for f in figures:
        id_counts[f["id"]] = id_counts.get(f["id"], 0) + 1
    for f in figures:
        if id_counts[f["id"]] > 1:
            f.setdefault("notes", "")
            f["notes"] = (f["notes"] + " Duplicate label found on multiple pages; verify before use.").strip()
            f["extraction_quality"] = "low" if f["extraction_quality"] in ("high", "medium") else f["extraction_quality"]

    sample = " ".join(p.get("text", "") for p in pages[:2])
    language = "zh" if has_cjk(sample) and len(re.findall(r"[\u4e00-\u9fff]", sample)) > 50 else "en"

    paper_file = file_record(paper_path)
    paper_file["path"] = paper_path.name  # avoid embedding machine-specific absolute paths
    out_root = Path(output_dir).resolve()
    for f in figures:
        if f.get("image"):
            try:
                f["image"] = Path(f["image"]).resolve().relative_to(out_root).as_posix()
            except Exception:
                f["image"] = Path(f["image"]).name
    paper_text = {
        "document": paper_path.name,
        "file": paper_file,
        "title_guess": doc_meta["title_guess"],
        "authors_guess": doc_meta["authors_guess"],
        "language": language,
        "page_count": doc["page_count"],
        "extraction_method": doc["method"],
        "pages": pages,
        "sections": sections,
        "paragraphs": flat,
        "warnings": doc.get("warnings", []),
    }
    figure_index = {
        "document": paper_path.name,
        "figure_count": sum(1 for f in figures if f["kind"] == "figure"),
        "table_count": sum(1 for f in figures if f["kind"] == "table"),
        "figures": figures,
    }
    write_json(output_dir / "paper_text.json", paper_text)
    write_json(output_dir / "figure_index.json", figure_index)

    # readable text dump
    txt_pages = []
    for pg in pages:
        txt_pages.append(f"\n===== PAGE {pg['page']} =====\n{pg.get('text','')}")
    write_text(output_dir / "paper_text.txt", "".join(txt_pages))

    return {"paper_text": paper_text, "figure_index": figure_index,
            "summary": {"page_count": doc["page_count"], "method": doc["method"],
                        "sections": len(sections), "paragraphs": len(flat),
                        "figures": figure_index["figure_count"], "tables": figure_index["table_count"],
                        "title_guess": doc_meta["title_guess"]}}


def main(argv=None) -> int:
    ap = argparse.ArgumentParser(description="Extract paper text, sections, figure/table inventory and images.")
    ap.add_argument("--paper", required=True, help="paper .pdf/.docx")
    ap.add_argument("--output-dir", required=True, help="analysis output directory")
    args = ap.parse_args(argv)
    res = extract_paper(args.paper, args.output_dir)
    s = res["summary"]
    print(f"extract_paper ok: pages={s['page_count']} method={s['method']} sections={s['sections']} "
          f"paragraphs={s['paragraphs']} figures={s['figures']} tables={s['tables']}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
