#!/usr/bin/env python3
"""Assemble the final deliverables under /app/output.

Files written:
  result.json              every output_contract field + case_id + honest status
  content_map.json         per-slide claims -> source locators, visual provenance
  compliance_checks.json   workorder / rubric checks from validate.py
  exceptions.json          degradations and open issues
  change_log.json / .md    per-slide ops for edit mode (or creation record)
  time_plan.json           per-slide timing vs the talk budget
  presentation_plan.md     human-readable slide plan (roles, claims, sources, notes)
  slide_plan.json          copy of the approved plan (editable input to build_deck.py)
"""
from __future__ import annotations

import argparse
import json
import shutil
import sys

sys.dont_write_bytecode = True
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
from common import PIPELINE_VERSION, read_json, squash, short, write_json  # noqa: E402

EXACT = {"case_id", "status", "editable_source", "export_artifact",
         "content_map", "compliance_checks", "exceptions"}
ALIASES = {
    "presentation": "editable_source", "deck": "editable_source", "editable_presentation": "editable_source",
    "pptx": "editable_source", "slide_deck": "editable_source", "presentation_file": "editable_source",
    "pdf": "export_artifact", "export": "export_artifact", "rendered_pdf": "export_artifact",
    "export_pdf": "export_artifact", "pdf_export": "export_artifact", "preview_pdf": "export_artifact",
    "slide_plan": "slide_plan.json", "plan": "slide_plan.json", "presentation_plan": "presentation_plan.md",
    "evidence_map": "content_map", "claim_source_map": "content_map", "claim_map": "content_map",
    "sources": "content_map", "source_map": "content_map", "provenance": "content_map",
    "change_log": "change_log", "changes": "change_log", "version_records": "change_log",
    "version_history": "change_log", "revision_log": "change_log",
    "time_plan": "time_plan", "timing": "time_plan", "time_budget": "time_plan",
    "timing_plan": "time_plan", "time_allocation": "time_plan",
    "compliance": "compliance_checks", "checks": "compliance_checks", "validation": "compliance_checks",
    "constraint_checks": "compliance_checks",
    "uncertainty": "exceptions", "limitations": "exceptions", "issues": "exceptions",
    "exceptions_and_uncertainty": "exceptions", "degradations": "exceptions",
    "speaker_notes": "speaker_notes", "notes": "speaker_notes",
    "render_report": "export_report", "render_check": "export_report", "export_report": "export_report",
    "template": "template", "template_path": "template", "base_deck": "base_deck",
}


def main() -> int:
    ap = argparse.ArgumentParser()
    ap.add_argument("--work", default="/app/work")
    ap.add_argument("--out", default="/app/output")
    args = ap.parse_args()
    work = Path(args.work)
    out = Path(args.out)
    out.mkdir(parents=True, exist_ok=True)

    wo = read_json(work / "workorder.json", {}) or {}
    plan = read_json(work / "slide_plan.json", {}) or {}
    final_plan = read_json(work / "deck_plan_final.json", {}) or {"slides": plan.get("slides", [])}
    build = read_json(work / "build_report.json", {}) or {}
    export = read_json(work / "export_report.json", {}) or {}
    validation = read_json(work / "validation.json", {}) or {}
    captions = read_json(work / "captions.json", {}) or {}
    sources = read_json(work / "sources.json", {}) or {}
    env = read_json(work / "env_report.json", {}) or {}
    base_model = read_json(work / "base_deck_model.json", {}) or {}
    meta = plan.get("meta") or {}
    mode = str(meta.get("mode") or wo.get("mode") or "generate").lower()
    case_id = str(wo.get("case_id") or meta.get("case_id") or "unknown-case")
    slides = [s for s in final_plan.get("slides", []) if isinstance(s, dict)]

    base_titles = {}
    for s in base_model.get("slides", []):
        t = ""
        for sh in s.get("shapes", []):
            if sh.get("ph_type") in ("TITLE", "CENTER_TITLE") and sh.get("text"):
                t = sh["text"].strip()
                break
        base_titles[s.get("index")] = t

    # ---------------- content map
    content_map = []
    for s in slides:
        n = s.get("n")
        claims = []
        if s.get("title"):
            claims.append({"text": s.get("title"), "kind": "title", "refs": s.get("source_refs") or []})
        for b in s.get("bullets") or []:
            if isinstance(b, dict):
                text = str(b.get("text", ""))
                refs = b.get("refs") or s.get("source_refs") or []
            else:
                text = str(b)
                refs = s.get("source_refs") or []
            claims.append({"text": text, "kind": "bullet", "refs": refs})
        v = s.get("visual") or {}
        visual = None
        if isinstance(v, dict) and str(v.get("kind", "none")).lower() not in ("", "none"):
            visual = {
                "kind": v.get("kind"), "source": v.get("source"), "caption": v.get("caption"),
                "image": v.get("image"), "table_rows": len(v.get("rows") or []) or None,
                "refs": [v.get("source")] if v.get("source") else (s.get("source_refs") or []),
            }
        content_map.append({
            "slide": n, "role": s.get("role"), "title": s.get("title"),
            "claims": claims, "source_refs": s.get("source_refs") or [],
            "visual": visual, "template_layout": _layout_for(build, n),
            "notes_excerpt": short(s.get("notes") or "", 160),
        })
    write_json(out / "content_map.json", {"case_id": case_id, "slides": content_map})

    # ---------------- time plan
    duration = meta.get("duration_min") or wo.get("duration_min")
    times = []
    for s in slides:
        try:
            t = float(s.get("time_min"))
        except Exception:
            t = None
        times.append(t)
    n = max(1, len(slides))
    explicit_sum = sum(t for t in times if t)
    missing_n = sum(1 for t in times if not t)
    remaining = max(0.0, float(duration) - explicit_sum) if duration else None
    default_t = (round(remaining / missing_n, 2) if (missing_n and remaining is not None) else None)
    alloc = []
    for s, t in zip(slides, times):
        alloc.append({"slide": s.get("n"), "role": s.get("role"), "title": s.get("title"),
                      "time_min": t if t is not None else default_t})
    total = round(sum(a["time_min"] or 0 for a in alloc), 2)
    time_plan = {
        "duration_min": float(duration) if duration else None,
        "total_allocated_min": total,
        "within_budget": (total <= float(duration) * 1.08) if duration else None,
        "per_slide": alloc,
    }
    write_json(out / "time_plan.json", time_plan)

    # ---------------- change log
    entries = []
    ops_by_index = {op.get("final_index"): op for op in build.get("ops", [])}
    for s in slides:
        n_idx = s.get("n")
        op = str(s.get("op") or "").lower()
        op_info = ops_by_index.get(n_idx, {})
        if op_info.get("op"):
            op = op_info["op"]
        src = s.get("source_slide")
        from_title = base_titles.get(int(src)) if src else None
        reason = s.get("change_reason") or s.get("reason")
        if not reason:
            if op == "keep":
                reason = "kept unchanged from the starting deck"
            elif op in ("replace", "edit"):
                reason = "rewritten per workorder (audience/time/claim alignment)" if mode == "edit" else "authored from the paper evidence"
            elif op in ("new", "insert"):
                reason = "added to meet the requested narrative and slide count"
            else:
                reason = "created from source evidence"
        entries.append({
            "slide": n_idx, "op": op or ("new" if mode == "generate" else "replace"),
            "source_slide": src, "from_title": from_title, "to_title": s.get("title"),
            "reason": reason, "role": s.get("role"),
        })
    dropped = build.get("dropped_base_slides") or []
    change_log = {
        "mode": mode,
        "template": wo.get("template_relpath"),
        "base_deck": wo.get("base_deck_relpath"),
        "entries": entries,
        "dropped_base_slides": [{"source_slide": i, "title": base_titles.get(i, "")} for i in dropped],
        "notes": build.get("warnings", []),
    }
    write_json(out / "change_log.json", change_log)
    md_lines = ["# Change log", "",
                f"- case: `{case_id}`",
                f"- mode: **{mode}**" + (" (starting deck adapted)" if mode == "edit" else " (built on template layouts)"),
                f"- template: `{wo.get('template_relpath')}`",
                (f"- starting deck: `{wo.get('base_deck_relpath')}`" if mode == "edit" else ""), "",
                "| Slide | Op | Source slide | From title | To title | Reason |",
                "|---:|---|---:|---|---|---|"]
    for e in entries:
        md_lines.append("| {} | {} | {} | {} | {} | {} |".format(
            e["slide"], e["op"], e["source_slide"] if e["source_slide"] is not None else "-",
            (e.get("from_title") or "-").replace("|", "/")[:60],
            (e.get("to_title") or "-").replace("|", "/")[:60],
            e["reason"].replace("|", "/")[:80]))
    if dropped:
        md_lines += ["", "Dropped base slides: " + ", ".join(str(i) for i in dropped)]
    (out / "change_log.md").write_text("\n".join(md_lines) + "\n", encoding="utf-8")

    # ---------------- validation / compliance / exceptions
    checks = validation.get("checks", [])
    compliance = [{"id": c.get("id"), "check": c.get("name"), "status": c.get("status"),
                   "detail": c.get("detail", "")} for c in checks]
    if not compliance:
        compliance = [{"id": "NO_VALIDATION", "check": "validation ran", "status": "warn",
                       "detail": "run validate.py --stage output before finalize.py"}]
    write_json(out / "compliance_checks.json", {"case_id": case_id, "checks": compliance})

    exceptions = []

    def add_exc(code, severity, message, detail="", action="", dedupe_code=False):
        item = {"code": code, "severity": severity, "message": message, "detail": detail, "action": action}
        key = (code, message)
        if any((e["code"], e["message"]) == key for e in exceptions):
            return
        if dedupe_code and any(e["code"] == code for e in exceptions):
            return
        exceptions.append(item)

    if export.get("method") == "fallback_text_pdf":
        add_exc("PDF_TEXT_FALLBACK", "warn",
                "No LibreOffice/unoconv available: presentation.pdf is a valid text-only fallback, not a true rendering",
                export.get("headless_error", ""),
                "Open presentation.pptx in PowerPoint/LibreOffice to verify layout; install soffice to get a rendered PDF")
    for w in build.get("warnings", []):
        code = "BUILD_WARNING"
        sev = "warn"
        if "no usable image" in w or "caption only" in w:
            code = "FIGURE_OR_TABLE_ASSET_UNAVAILABLE"
        elif "template not found" in w:
            code = "TEMPLATE_MISSING"
        elif "pre-existing slide" in w:
            code = "TEMPLATE_SLIDES_REMOVED"
            sev = "info"
        elif "target is" in w:
            code = "SLIDE_COUNT_MISMATCH"
        add_exc(code, sev, w)
    for w in (sources.get("warnings") or []):
        code = "SCANNED_PDF" if "scanned" in w.lower() else "SOURCE_EXTRACTION_WARNING"
        add_exc(code, "warn", w, action="Verify the quoted text/numbers manually against the PDF")
    for c in checks:
        if c.get("status") == "warn":
            code = {
                "P06_length": "TEXT_OVERFLOW_RISK", "P11b_allow_numbers": "ALLOWED_NUMBER",
                "P12_visuals": "VISUAL_CAPTION_ONLY", "P13_time": "TIME_BUDGET_WARN",
                "P15_language": "LANGUAGE_WARN", "O08_pdf": "PDF_TEXT_FALLBACK",
                "P03_slide_count": "SLIDE_COUNT_UNSPECIFIED", "O06b_template": "TEMPLATE_MISSING",
                "P07_roles": "DECK_OPENING_ROLE",
            }.get(c.get("id"), "VALIDATION_WARN")
            add_exc(code, "warn", f"{c.get('id')}: {c.get('detail', '')}")
    for x in (meta.get("exceptions") or []):
        if isinstance(x, dict):
            add_exc(str(x.get("code") or "AGENT_NOTE"), str(x.get("severity") or "info"),
                    str(x.get("message") or x.get("detail") or ""), str(x.get("detail") or ""),
                    str(x.get("action") or ""))
        elif isinstance(x, str):
            add_exc("AGENT_NOTE", "info", x)
    write_json(out / "exceptions.json", {"case_id": case_id, "exceptions": exceptions})

    n_fail = sum(1 for c in checks if c.get("status") == "fail")
    degraded = (
        export.get("method") == "fallback_text_pdf"
        or any(e["code"] in ("FIGURE_OR_TABLE_ASSET_UNAVAILABLE", "SCANNED_PDF", "PDF_TEXT_FALLBACK",
                             "SOURCE_EXTRACTION_WARNING", "TEMPLATE_MISSING") for e in exceptions)
        or bool(build.get("warnings"))
    )
    if n_fail:
        status = "failed"
    elif degraded or any(c.get("status") == "warn" for c in checks):
        status = "partial"
    else:
        status = "ok"
    if not (out / "presentation.pptx").exists() or not (out / "presentation.pdf").exists():
        status = "partial" if status == "ok" else status
        add_exc("ARTIFACT_MISSING", "error", "presentation.pptx or presentation.pdf is missing", "",
                "rebuild with build_deck.py and export_pdf.py")
        write_json(out / "exceptions.json", {"case_id": case_id, "exceptions": exceptions})

    # ---------------- plan markdown
    md = [f"# Presentation plan — {case_id}", "",
          f"- Mode: **{mode}**",
          f"- Target slides: {wo.get('target_slide_count')} (built {len(slides)})",
          f"- Audience: {meta.get('audience') or wo.get('audience') or 'not specified'}",
          f"- Duration: {duration or 'not specified'} min (allocated {total} min)",
          f"- Language: {meta.get('language') or wo.get('language')}",
          f"- Template: `{wo.get('template_relpath')}`" + (f" · Starting deck: `{wo.get('base_deck_relpath')}`" if mode == "edit" else ""),
          "", "| # | Role | Title | Time | Layout | Source refs |", "|---:|---|---|---:|---|---|"]
    for s, a in zip(slides, alloc):
        md.append("| {} | {} | {} | {} | {} | {} |".format(
            s.get("n"), s.get("role"), (s.get("title") or "").replace("|", "/"),
            a.get("time_min"), _layout_for(build, s.get("n")) or "-",
            ", ".join(str(r) for r in (s.get("source_refs") or [])) or "-"))
    md.append("")
    for s in slides:
        md.append(f"## Slide {s.get('n')} — {s.get('title') or ''}")
        if s.get("subtitle"):
            md.append(f"*{s.get('subtitle')}*")
        if s.get("bullets"):
            md.append("")
            for b in s["bullets"]:
                if isinstance(b, dict):
                    lvl = int(b.get("level", 0) or 0)
                    refs = ", ".join(str(r) for r in (b.get("refs") or []))
                    md.append("  " * lvl + f"- {b.get('text', '')}" + (f"  _[{refs}]_" if refs else ""))
                else:
                    md.append(f"- {b}")
        v = s.get("visual") or {}
        if isinstance(v, dict) and str(v.get("kind", "none")).lower() not in ("", "none"):
            md.append("")
            md.append(f"Visual: {v.get('kind')} {v.get('source') or ''} — {v.get('caption') or ''}".strip())
        if s.get("notes"):
            md.append("")
            md.append(f"**Speaker notes:** {s.get('notes')}")
        if s.get("source_refs"):
            md.append("")
            md.append("Sources: " + "; ".join(str(r) for r in s["source_refs"]))
        md.append("")
    (out / "presentation_plan.md").write_text("\n".join(md) + "\n", encoding="utf-8")

    # copy the plan for editing / re-runs
    try:
        if (work / "slide_plan.json").exists():
            shutil.copyfile(work / "slide_plan.json", out / "slide_plan.json")
    except Exception:
        pass

    # ---------------- result.json
    cmap = {
        "case_id": case_id,
        "status": status,
        "editable_source": "presentation.pptx",
        "export_artifact": "presentation.pdf",
        "content_map": content_map,
        "compliance_checks": compliance,
        "exceptions": exceptions,
        "slide_plan.json": "slide_plan.json",
        "presentation_plan.md": "presentation_plan.md",
        "change_log": change_log,
        "time_plan": time_plan,
        "export_report": export,
        "template": wo.get("template_relpath"),
        "base_deck": wo.get("base_deck_relpath"),
        "speaker_notes": [{"slide": s.get("n"), "notes": s.get("notes") or ""} for s in slides],
    }
    contract = list(wo.get("output_contract_fields") or ["case_id", "status", "editable_source",
                                                         "export_artifact", "content_map",
                                                         "compliance_checks", "exceptions"])
    result = {}
    unmapped = []
    for key in contract:
        if key in EXACT:
            result[key] = cmap[key]
            continue
        alias = ALIASES.get(key.lower())
        if alias and alias in cmap:
            result[key] = cmap[alias]
        elif key in meta:
            result[key] = meta[key]
        elif key in ("slide_count", "target_slide_count"):
            result[key] = len(slides)
        elif key in ("audience", "duration_min", "language"):
            result[key] = meta.get(key) or wo.get(key)
        else:
            result[key] = None
            unmapped.append(key)
    for key in ("case_id", "status", "editable_source", "export_artifact", "content_map",
                "compliance_checks", "exceptions"):
        result.setdefault(key, cmap[key])
    if unmapped:
        for k in unmapped:
            add_exc("UNMAPPED_CONTRACT_FIELD", "warn",
                    f"output_contract field {k!r} has no automatic mapping; value set to null",
                    action="add it to plan.meta or extend ALIASES in finalize.py")
        write_json(out / "exceptions.json", {"case_id": case_id, "exceptions": exceptions})
        result["exceptions"] = exceptions
    result.update({
        "pipeline_version": PIPELINE_VERSION,
        "mode": mode,
        "slide_count": len(slides),
        "artifacts": {
            "editable": "presentation.pptx", "pdf": "presentation.pdf",
            "plan": "presentation_plan.md", "plan_json": "slide_plan.json",
            "content_map": "content_map.json", "compliance_checks": "compliance_checks.json",
            "exceptions": "exceptions.json", "change_log": "change_log.json",
            "change_log_md": "change_log.md", "time_plan": "time_plan.json",
        },
        "summary": {
            "checks_pass": sum(1 for c in checks if c.get("status") == "pass"),
            "checks_warn": sum(1 for c in checks if c.get("status") == "warn"),
            "checks_fail": n_fail,
            "export_method": export.get("method"),
            "slides": len(slides),
        },
    })
    write_json(out / "result.json", result)

    # ---------------- self-validate the assembled output (result fields included)
    warn_codes = {
        "P06_length": "TEXT_OVERFLOW_RISK", "P11b_allow_numbers": "ALLOWED_NUMBER",
        "P12_visuals": "VISUAL_CAPTION_ONLY", "P13_time": "TIME_BUDGET_WARN",
        "P15_language": "LANGUAGE_WARN", "O08_pdf": "PDF_TEXT_FALLBACK",
        "P03_slide_count": "SLIDE_COUNT_UNSPECIFIED", "O06b_template": "TEMPLATE_MISSING",
        "P07_roles": "DECK_OPENING_ROLE", "O09_result": "RESULT_PENDING",
    }
    final_checks = checks
    try:
        import validate as vmod  # local module shipped with the Skill
    except Exception:
        vmod = None
    for _ in range(3):
        if vmod is not None:
            vc = vmod.Checks()
            vmod.check_plan(work, vc)
            vmod.check_output(work, out, vc)
            final_checks = vc.items
            va = vc.summary()
            write_json(work / "validation.json", {"stage": "output", "checks": final_checks,
                                                  "summary": va, "status": va["status"]})
        for c in final_checks:
            if c.get("status") == "warn":
                code = warn_codes.get(c.get("id"), "VALIDATION_WARN")
                add_exc(code, "warn", f"{c.get('id')}: {c.get('detail', '')}", dedupe_code=True)
        n_fail = sum(1 for c in final_checks if c.get("status") == "fail")
        degraded = (
            export.get("method") == "fallback_text_pdf"
            or any(e["code"] in ("FIGURE_OR_TABLE_ASSET_UNAVAILABLE", "SCANNED_PDF", "PDF_TEXT_FALLBACK",
                                 "SOURCE_EXTRACTION_WARNING", "TEMPLATE_MISSING", "ARTIFACT_MISSING")
                   for e in exceptions)
            or bool(build.get("warnings"))
        )
        new_status = "failed" if n_fail else ("partial" if degraded or any(c.get("status") == "warn" for c in final_checks) else "ok")
        compliance = [{"id": c.get("id"), "check": c.get("name"), "status": c.get("status"),
                       "detail": c.get("detail", "")} for c in final_checks]
        write_json(out / "compliance_checks.json", {"case_id": case_id, "checks": compliance})
        write_json(out / "exceptions.json", {"case_id": case_id, "exceptions": exceptions})
        result["status"] = new_status
        result["compliance_checks"] = compliance
        result["exceptions"] = exceptions
        result["summary"] = {
            "checks_pass": sum(1 for c in final_checks if c.get("status") == "pass"),
            "checks_warn": sum(1 for c in final_checks if c.get("status") == "warn"),
            "checks_fail": n_fail,
            "export_method": export.get("method"),
            "slides": len(slides),
        }
        write_json(out / "result.json", result)
        if new_status == status and (vmod is not None):
            # one more pass only if the status changed; otherwise checks after writing result are final
            status = new_status
            break
        status = new_status
    print(json.dumps({
        "case_id": case_id, "status": status, "slides": len(slides),
        "checks": result["summary"], "exceptions": len(exceptions),
        "outputs": sorted(p.name for p in out.iterdir() if p.is_file()),
    }, ensure_ascii=False, indent=2))
    return 0 if status != "failed" else 2


def _layout_for(build, n):
    for op in build.get("ops", []):
        if op.get("final_index") == n:
            return op.get("layout")
    return None


if __name__ == "__main__":
    raise SystemExit(main())
