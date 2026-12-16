#!/usr/bin/env python3
"""Stage 7 - Build audit_report.json / audit_report.md and the slide review sheet."""
from __future__ import annotations

import json
import sys
from pathlib import Path

SCRIPT_DIR = Path(__file__).resolve().parent
if str(SCRIPT_DIR) not in sys.path:
    sys.path.insert(0, str(SCRIPT_DIR))

from common import file_record, now_iso, read_json, write_json, write_text

SKILL_DIR = SCRIPT_DIR.parent
TEMPLATE = SKILL_DIR / "templates" / "report_template.md"


def _esc(s) -> str:
    return str(s if s is not None else "").replace("|", "\\|").replace("\n", " ")


def _audit_status(audit: dict) -> str:
    return (audit.get("summary") or {}).get("status", "unknown")


def _checks_of(audit: dict, *ids: str) -> list[dict]:
    return [c for c in audit.get("checks", []) if c.get("id") in ids]


def _status_of(audit: dict, cid: str) -> str:
    for c in audit.get("checks", []):
        if c.get("id") == cid:
            return c.get("status", "unknown")
    return "skipped"


def _build_hard_gates(pptx_ok: bool, pptx_msg: str, audits: dict) -> list[dict]:
    content = audits.get("content", {})
    template = audits.get("template", {})
    layout = audits.get("layout", {})
    export = audits.get("export", {})
    gates = []
    gates.append({"gate": "Final PPTX opens normally", "status": "pass" if pptx_ok else "fail", "detail": pptx_msg})
    t_ok = _status_of(template, "T1a") == "pass" and _status_of(template, "T1b") == "pass" and _status_of(template, "T2") != "fail"
    gates.append({"gate": "Template master/layout inheritance verified on every slide",
                  "status": "pass" if t_ok else "fail",
                  "detail": "T1a/T1b/T2 checks"})
    c5 = _status_of(content, "C5")
    gates.append({"gate": "No key numeric error", "status": "pass" if c5 == "pass" else ("fail" if c5 == "fail" else "not_verified"),
                  "detail": "C5 numeric check against cited evidence"})
    c4 = _status_of(content, "C4")
    gates.append({"gate": "Core claims carry traceable evidence", "status": "pass" if c4 == "pass" else ("fail" if c4 == "fail" else "not_verified"),
                  "detail": "C4 evidence ID coverage"})
    l1, l2 = _status_of(layout, "L1"), _status_of(layout, "L2")
    if l1 == "fail" or l2 == "fail":
        layout_gate = "fail"
        detail = f"L1 bounds={l1}, L2 overflow={l2}"
    elif l1 == "pass" and l2 == "pass":
        layout_gate = "pass"
        detail = "No out-of-bounds or overflow issues"
    else:
        layout_gate = "not_verified"
        detail = f"L1 bounds={l1}, L2 overflow={l2}"
    gates.append({"gate": "No severe content overflow or cut-off", "status": layout_gate, "detail": detail})
    x0, x1 = _status_of(export, "X0"), _status_of(export, "X1")
    if x0 == "fail" or x1 == "fail":
        ex_gate = "fail"
        detail = f"X0 export={x0}, X1 page parity={x1}"
    elif x0 == "pass" and x1 == "pass":
        ex_gate = "pass"
        detail = "PDF exported and page count matches slides"
    else:
        ex_gate = "not_verified"
        detail = f"X0 export={x0}, X1 page parity={x1}"
    gates.append({"gate": "Required export present and consistent", "status": ex_gate, "detail": detail})
    return gates


def _overall(gates: list[dict], audits: dict) -> str:
    if any(g["status"] == "fail" for g in gates):
        return "fail"
    # inspect all checks for major/critical failures/warnings
    has_major_issue = False
    for a in audits.values():
        for c in a.get("checks", []):
            if c.get("status") in ("fail", "warn") and c.get("severity") in ("critical", "major"):
                has_major_issue = True
    if any(g["status"] == "not_verified" for g in gates) or has_major_issue:
        return "warn"
    return "pass"


def _collect_residuals(audits: dict, repair_history: dict | None, extra_residuals=None) -> list[str]:
    res = []
    for a_name, audit in audits.items():
        for c in audit.get("checks", []):
            if c.get("status") == "fail":
                res.append(f"**{a_name}/{c['id']} FAIL**: {c.get('message', '')}")
    if repair_history:
        for r in repair_history.get("repairs", []):
            if r.get("status") == "residual":
                res.append(f"**repair residual ({r.get('issue')}, slide {r.get('slide')})**: {r.get('action')}")
    for x in (extra_residuals or []):
        res.append(str(x))
    if not res:
        res.append("No residual failures were reported by the automated checks. Subjective visual review of the rendered slides remains required.")
    return res


def generate_report(output_dir, *, run_id="", mode="autonomous", config=None, plan=None, evidence_db=None,
                    thread=None, profile=None, audits=None, repair_history=None, run_manifest=None,
                    extra_residuals=None, repro_command=None) -> dict:
    output_dir = Path(output_dir)
    config = config or {}
    plan = plan or {}
    evidence_db = evidence_db or {}
    thread = thread or {}
    profile = profile or {}
    audits = audits or {}

    # final pptx validity
    pptx_path = output_dir / "presentation" / "final.pptx"
    pptx_ok, pptx_msg = False, "final.pptx missing"
    if pptx_path.exists():
        try:
            from pptx import Presentation
            p = Presentation(str(pptx_path))
            pptx_ok = True
            pptx_msg = f"{len(p.slides)} slides open successfully"
        except Exception as exc:
            pptx_msg = f"cannot open final.pptx: {exc}"
    gates = _build_hard_gates(pptx_ok, pptx_msg, audits)
    overall = _overall(gates, audits)

    # --- JSON report ---
    dims = {}
    aggregate = {"total": 0, "passed": 0, "failed": 0, "warnings": 0, "skipped": 0}
    for name, audit in audits.items():
        s = audit.get("summary") or {}
        dims[name] = {"status": s.get("status"), "passed": s.get("passed", 0), "failed": s.get("failed", 0),
                      "warnings": s.get("warnings", 0), "skipped": s.get("skipped", 0),
                      "metrics": audit.get("metrics", {})}
        for k in aggregate:
            aggregate[k] += int(s.get({"passed": "passed", "failed": "failed", "warnings": "warnings", "skipped": "skipped"}.get(k, k), 0) or 0)
    residuals = _collect_residuals(audits, repair_history, extra_residuals)
    report_json = {
        "generated_at": now_iso(), "run_id": run_id, "mode": mode,
        "overall_status": overall, "hard_gates": gates, "dimensions": dims, "aggregate": aggregate,
        "residual_issues": residuals,
        "repair_rounds": (repair_history or {}).get("rounds", []),
        "artifacts": {
            "final_pptx": file_record(pptx_path) if pptx_path.exists() else None,
            "final_pdf": file_record(output_dir / "presentation" / "final.pdf") if (output_dir / "presentation" / "final.pdf").exists() else None,
            "speaker_script": str(output_dir / "presentation" / "speaker_script.md"),
            "audit_report": str(output_dir / "audit" / "audit_report.md"),
        },
    }
    write_json(output_dir / "audit" / "audit_report.json", report_json)

    # --- Markdown report ---
    paper_title = plan.get("meta", {}).get("paper_title") or thread.get("paper_title") or config.get("title") or "Research Presentation"
    paper = config.get("paper") or {}
    template = config.get("template") or {}

    def gate_table():
        lines = ["| Hard gate | Status | Detail |", "|---|---|---|"]
        icon = {"pass": "PASS", "fail": "FAIL", "not_verified": "NOT VERIFIED"}
        for g in gates:
            lines.append(f"| {_esc(g['gate'])} | {icon.get(g['status'], g['status'])} | {_esc(g['detail'])} |")
        return "\n".join(lines)

    def summary_table():
        lines = ["| Dimension | Status | Checks | Passed | Failed | Warnings | Skipped |", "|---|---|---|---|---|---|---|"]
        for name, d in dims.items():
            lines.append(f"| {name} | {d['status']} | {d['passed'] + d['failed'] + d['warnings'] + d['skipped']} | {d['passed']} | {d['failed']} | {d['warnings']} | {d['skipped']} |")
        lines.append(f"| **Total** | **{overall}** | **{aggregate['total']}** | **{aggregate['passed']}** | **{aggregate['failed']}** | **{aggregate['warnings']}** | **{aggregate['skipped']}** |")
        return "\n".join(lines)

    def checks_sections():
        out = []
        for name, audit in audits.items():
            s = audit.get("summary") or {}
            out.append(f"### {name} — {s.get('status')}")
            out.append("")
            for c in audit.get("checks", []):
                status = c.get("status")
                if status == "pass":
                    continue
                out.append(f"- **{c.get('id')} · {c.get('name')}** — `{status}` ({c.get('severity')}): {c.get('message', '')}")
                if c.get("details") and status in ("fail", "warn"):
                    detail = json.dumps(c["details"], ensure_ascii=False)
                    if len(detail) > 900:
                        detail = detail[:900] + " …"
                    out.append(f"  - `{detail}`")
            passed = [c for c in audit.get("checks", []) if c.get("status") == "pass"]
            if passed:
                out.append("")
                out.append("Passed checks: " + ", ".join(f"`{c.get('id')}`" for c in passed))
            if not audit.get("checks"):
                out.append("- No checks recorded.")
            out.append("")
        return "\n".join(out).strip()

    def evidence_summary():
        ev_count = len(evidence_db.get("evidence", []))
        content_metrics = audits.get("content", {}).get("metrics", {})
        referenced = content_metrics.get("referenced_evidence", 0)
        cov = content_metrics.get("evidence_coverage_ratio", "n/a")
        figs = content_metrics.get("figure_table_references", [])
        thread_counts = {k: len(thread.get(k) or []) for k in
                         ("background", "problem", "motivation", "research_questions", "methods", "experiments",
                          "key_results", "discussion", "limitations", "conclusions", "open_questions")}
        unverified = [e["evidence_id"] for e in evidence_db.get("evidence", [])
                      if (e.get("verification") or {}).get("status") in ("not_located", "partial_match")]
        lines = [
            f"- Evidence items in database: **{ev_count}**; referenced by slide plan: **{referenced}**; bullet-level evidence coverage: **{cov}**.",
            f"- Figure/table references used on slides: {', '.join(figs) if figs else 'none'}.",
            f"- Indexed figures/tables: **{len(evidence_db.get('figures', []))}**; evidence items not located verbatim: {len(unverified)}" + (f" ({', '.join(unverified[:10])})" if unverified else "."),
            "- Research thread counts: " + ", ".join(f"{k}={v}" for k, v in thread_counts.items()) + ".",
            f"- Thread missing sections: {', '.join(thread.get('missing_sections', [])) if thread.get('missing_sections') else 'none'}.",
            "- Evidence template: each item records `evidence_id`, `type`, verbatim `evidence_text`, `source.page/section/paragraph/figure/table`, `confidence`, `interpretation`, and verification status.",
        ]
        return "\n".join(lines)

    def repair_summary():
        rh = repair_history or {}
        rounds = rh.get("rounds", [])
        repairs = rh.get("repairs", [])
        if not rounds and not repairs:
            return "No automatic repair rounds were executed (no fixable layout issue was detected in the first audit)."
        lines = ["| Round | Applied | Residual | Changed |", "|---|---|---|---|"]
        for r in rounds:
            lines.append(f"| {r.get('round')} | {r.get('applied', 0)} | {r.get('residual', 0)} | {r.get('changed')} |")
        lines += ["", "Actions:"]
        for r in repairs:
            lines.append(f"- Round {r.get('round')} · slide {r.get('slide')} · `{r.get('issue')}` · {r.get('strategy')} ({r.get('status')}): {r.get('action')}")
        return "\n".join(lines)

    def residual_text():
        return "\n".join(f"- {r}" for r in residuals)

    def artifacts_text():
        items = [
            ("presentation/final.pptx", "final editable deck"),
            ("presentation/deck_v0.pptx", "initial generated deck before repair"),
            ("presentation/final.pdf", "exported PDF"),
            ("presentation/speaker_script.md", "speaker script / notes"),
            ("analysis/research_thread.json", "research thread"),
            ("analysis/evidence_database.json", "evidence database"),
            ("analysis/slide_plan.json", "final slide plan"),
            ("analysis/paper_text.json", "extracted paper text (page/section/paragraph)"),
            ("analysis/figure_index.json", "figure/table inventory and in-text mentions"),
            ("template/template_profile.json", "template profile (masters/layouts/theme/fonts)"),
            ("audit/audit_report.md", "this report"),
            ("audit/audit_report.json", "machine-readable report"),
            ("audit/evidence_check.json", "content/evidence audit"),
            ("audit/template_check.json", "template audit"),
            ("audit/layout_check.json", "layout audit"),
            ("audit/export_check.json", "export parity audit"),
            ("audit/render_manifest.json", "render manifest"),
            ("logs/run.json", "stage timings, commands, hashes, versions"),
            ("logs/repair_history.json", "bounded repair history"),
            ("render/", "rendered PNG pages"),
            ("review_sheet.md", "slide-by-slide claim/source/check sheet"),
        ]
        lines = []
        for rel, desc in items:
            p = output_dir / rel
            if p.exists():
                if p.is_dir():
                    n = len(list(p.glob("*.png"))) if rel == "render/" else len(list(p.iterdir()))
                    lines.append(f"- [{rel}]({rel}) — {desc} ({n} files)")
                else:
                    lines.append(f"- [{rel}]({rel}) — {desc} ({p.stat().st_size} bytes, SHA-256 `{(file_record(p)['sha256'] or '')[:16]}…`)")
            else:
                lines.append(f"- `{rel}` — {desc} — **not produced**")
        return "\n".join(lines)

    def assumptions_text():
        ans = config.get("assumptions") or []
        if not ans:
            return "- No implicit assumptions were recorded; all key parameters came from explicit inputs."
        return "\n".join(f"- **{a.get('item')}** = `{a.get('value')}` — {a.get('reason')}" for a in ans)

    verdict = (f"**Overall status: {overall.upper()}** — "
               f"{aggregate['passed']} passed, {aggregate['failed']} failed, {aggregate['warnings']} warnings, "
               f"{aggregate['skipped']} skipped across {len(audits)} audits. "
               f"Hard gates: {sum(1 for g in gates if g['status'] == 'pass')}/{len(gates)} passed"
               + (f"; not verified: {sum(1 for g in gates if g['status'] == 'not_verified')}" if any(g['status'] == 'not_verified' for g in gates) else "")
               + (f"; failed: {sum(1 for g in gates if g['status'] == 'fail')}" if any(g['status'] == 'fail' for g in gates) else "")
               + ".")

    tpl = TEMPLATE.read_text(encoding="utf-8") if TEMPLATE.exists() else "# Audit Report\n\n{{verdict}}\n"
    cmd = repro_command or (f"python scripts/run.py --paper input/paper.{paper.get('format', 'pdf')} "
                            f"--template input/template.pptx --output output --mode {mode}")
    md = (tpl.replace("{{paper_title}}", _esc(paper_title))
          .replace("{{run_id}}", _esc(run_id)).replace("{{mode}}", _esc(mode))
          .replace("{{generated_at}}", now_iso())
          .replace("{{paper_name}}", _esc(paper.get("original_name", paper.get("path", ""))))
          .replace("{{paper_sha256}}", _esc(paper.get("sha256", "")))
          .replace("{{template_name}}", _esc(template.get("original_name", template.get("path", ""))))
          .replace("{{template_sha256}}", _esc(template.get("sha256", "")))
          .replace("{{duration}}", str(config.get("duration_minutes", "")))
          .replace("{{language}}", _esc(config.get("language", "")))
          .replace("{{audience}}", _esc(config.get("audience", "")))
          .replace("{{citation_style}}", _esc(config.get("citation_style", "")))
          .replace("{{verdict}}", verdict).replace("{{hard_gates}}", gate_table())
          .replace("{{summary_table}}", summary_table()).replace("{{checks_sections}}", checks_sections())
          .replace("{{evidence_summary}}", evidence_summary()).replace("{{repair_summary}}", repair_summary())
          .replace("{{residual_issues}}", residual_text()).replace("{{artifacts}}", artifacts_text())
          .replace("{{repro_command}}", cmd).replace("{{assumptions}}", assumptions_text()))
    write_text(output_dir / "audit" / "audit_report.md", md)

    # --- slide review sheet ---
    _write_review_sheet(output_dir, plan, evidence_db, audits, pptx_path, profile)

    return report_json


def _write_review_sheet(output_dir: Path, plan: dict, evidence_db: dict, audits: dict, pptx_path: Path, profile: dict):
    ev = {e["evidence_id"]: e for e in evidence_db.get("evidence", []) if e.get("evidence_id")}
    layout = audits.get("layout", {})
    template = audits.get("template", {})
    content = audits.get("content", {})
    # per slide issues
    def issues_for(slide_no, audit, issue_keys):
        out = []
        for key in issue_keys:
            for it in (audit.get("issues") or {}).get(key, []):
                if int(it.get("slide", 0)) == slide_no:
                    out.append(key)
        return sorted(set(out))

    def check_status_for(slide_no, audit):
        bad = []
        for c in audit.get("checks", []):
            if c.get("status") in ("fail", "warn"):
                det = c.get("details")
                blob = json.dumps(det, ensure_ascii=False) if det is not None else ""
                if f'"slide": {slide_no}' in blob or f'"slide":{slide_no}' in blob:
                    bad.append(c.get("id"))
                elif isinstance(det, list):
                    for it in det:
                        if isinstance(it, dict) and it.get("slide") == slide_no:
                            bad.append(c.get("id"))
                            break
        return "pass" if not bad else "issue: " + ", ".join(sorted(set(bad)))

    lines = ["# Slide-by-slide review sheet", "",
             "| # | Thumbnail | Role | Title | Layout | Claims / sources | Content | Layout | Template |",
             "|---|---|---|---|---|---|---|---|---|"]
    slides = plan.get("slides", [])
    for i, spec in enumerate(slides, 1):
        png = output_dir / "render" / f"slide_{i:03d}.png"
        thumb = f"[png](../render/slide_{i:03d}.png)" if png.exists() else "—"
        claims = []
        for c in spec.get("content") or []:
            srcs = []
            for eid in c.get("evidence_ids") or []:
                e = ev.get(eid)
                if e:
                    s = e.get("source") or {}
                    loc = s.get("locator") or f"p.{s.get('page')} §{s.get('section') or ''} ¶{s.get('paragraph') or ''}"
                    srcs.append(f"{eid} ({loc})")
                else:
                    srcs.append(f"{eid} (missing)")
            claims.append(f"“{_esc(c.get('text', ''))}” — {', '.join(srcs) if srcs else 'NO EVIDENCE ID'}")
        if spec.get("visuals"):
            for v in spec.get("visuals"):
                eids = ", ".join(v.get("evidence_ids") or [])
                claims.append(f"[visual] {v.get('reference')} ({v.get('mode', 'contain')}) — {eids or 'no figure evidence'}")
        # layout name from build manifest or plan
        layout_name = ""
        for a_name, a in audits.items():
            pass
        layout_name = spec.get("layout_requirements", {}).get("preferred_layout", "")
        cstat = check_status_for(i, content)
        lstat = check_status_for(i, layout)
        if lstat == "pass":
            li = issues_for(i, layout, ("text_overflow", "overlaps", "aspect", "out_of_bounds", "small_fonts"))
            lstat = "pass" if not li else "issue: " + ", ".join(li)
        tstat = check_status_for(i, template)
        lines.append(f"| {i} | {thumb} | {_esc(spec.get('role', ''))} | {_esc(spec.get('title', ''))} | {_esc(layout_name)} | "
                     f"{'<br>'.join(claims) if claims else '—'} | {_esc(cstat)} | {_esc(lstat)} | {_esc(tstat)} |")
    lines += ["", "## Speaker notes and uncertainty per slide", ""]
    for i, spec in enumerate(slides, 1):
        notes = (spec.get("speaker_notes") or {}).get("script", "")
        lines.append(f"### Slide {i}: {spec.get('title', '')}")
        lines.append("")
        lines.append(f"- Notes: {notes or '(none)'}")
        unc = spec.get("uncertainty") or []
        lines.append(f"- Uncertainty: {', '.join(str(u) for u in unc) if unc else 'none recorded'}")
        lines.append("")
    write_text(output_dir / "review_sheet.md", "\n".join(lines) + "\n")


def main(argv=None) -> int:
    ap = argparse.ArgumentParser(description="Generate aggregate audit report and slide review sheet.")
    ap.add_argument("--output-dir", required=True, help="pipeline output directory")
    ap.add_argument("--run-id", default="")
    ap.add_argument("--mode", default="autonomous")
    args = ap.parse_args(argv)
    od = Path(args.output_dir)
    audits = {}
    for name, fn in (("content", "evidence_check.json"), ("template", "template_check.json"),
                     ("layout", "layout_check.json"), ("export", "export_check.json")):
        data = read_json(od / "audit" / fn)
        if data:
            audits[name] = data
    rep = generate_report(od, run_id=args.run_id or read_json(od / "config" / "task_config.json", {}).get("run_id", ""),
                          mode=args.mode, config=read_json(od / "config" / "task_config.json", {}),
                          plan=read_json(od / "analysis" / "slide_plan.json", {}),
                          evidence_db=read_json(od / "analysis" / "evidence_database.json", {}),
                          thread=read_json(od / "analysis" / "research_thread.json", {}),
                          profile=read_json(od / "template" / "template_profile.json", {}),
                          audits=audits, repair_history=read_json(od / "logs" / "repair_history.json"))
    print(f"report ok: overall_status={rep['overall_status']}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
