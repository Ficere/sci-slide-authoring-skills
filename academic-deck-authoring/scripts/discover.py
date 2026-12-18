#!/usr/bin/env python3
"""Discover the case layout, the work-order, the template and the starting deck.

Reads /input (or --input), writes <work>/discovery.json and <work>/workorder.json.
The normalised workorder is the single source of truth for mode, slide count,
audience, duration, language, template inheritance and output contract fields.
"""
from __future__ import annotations

import argparse
import json
import re
import sys

sys.dont_write_bytecode = True
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
from common import (  # noqa: E402
    find_files, guess_kind, norm_text, read_json, read_text, relpath, sha256_file, short, write_json,
)

DEFAULT_CONTRACT = ["case_id", "status", "editable_source", "export_artifact",
                    "content_map", "compliance_checks", "exceptions"]
EDIT_WORDS = r"\b(edit|editing|adapt|adaptation|revise|revision|modify|update|shorten|condense|reframe|rework|transform)\b|改编|修改|编辑|精简|压缩|改版|调整|修订"
GEN_WORDS = r"\b(generate|create|build|draft|compose|produce|from scratch|make)\b|生成|制作|新建|起草|创建"


def walk_keys(obj, path=""):
    if isinstance(obj, dict):
        for k, v in obj.items():
            yield (f"{path}.{k}" if path else str(k)), k.lower(), v
            yield from walk_keys(v, f"{path}.{k}" if path else str(k))
    elif isinstance(obj, list):
        for i, v in enumerate(obj):
            yield from walk_keys(v, f"{path}[{i}]")


def pick_string(obj, keys):
    """Find first non-empty string/bool/number value for any matching key name (case-insensitive)."""
    hits = []
    for p, k, v in walk_keys(obj):
        if k in keys and not isinstance(v, (dict, list)) and v not in ("", None):
            hits.append((p, v))
    return hits


def first(hits, default=None):
    return hits[0][1] if hits else default


def parse_int(value):
    if isinstance(value, bool):
        return None
    if isinstance(value, int):
        return value
    if isinstance(value, float):
        return int(value)
    if isinstance(value, str):
        m = re.search(r"\d+", value)
        if m:
            return int(m.group(0))
    return None


def parse_instruction_text(case, wo):
    parts = []
    for obj in (wo, case):
        for p, k, v in walk_keys(obj):
            if isinstance(v, str) and k in (
                "instruction", "instructions", "task_instruction", "request", "edit_request",
                "description", "prompt", "brief", "notes", "user_request", "objective",
                "task_description", "change_request", "requested_change",
            ):
                parts.append(v)
    # a top-level "task" string is common; avoid giant task.md dumps (>6000 chars)
    for obj in (wo, case):
        if isinstance(obj, dict) and isinstance(obj.get("task"), str) and len(obj["task"]) < 6000:
            parts.append(obj["task"])
    return "\n".join(parts)


def parse_slide_count(wo, case, text):
    explicit = pick_string(wo, {
        "slide_count", "slides", "total_slides", "target_slide_count", "num_slides",
        "number_of_slides", "slide_total", "target_slides", "page_count", "pages",
    })
    n = parse_int(first(explicit))
    if n:
        return n, "explicit workorder field"
    n = parse_int(first(pick_string(case, {"slide_count", "total_slides", "target_slide_count", "num_slides"})))
    if n:
        return n, "explicit case.json field"
    patterns = [
        r"(?:exactly|total(?:\s+of)?|to|into|with|in)\s+(\d{1,2})\s*(?:slides?|pages?)",
        r"(\d{1,2})\s*(?:slides?|pages?)\s*(?:in total|total|only|exactly|maximum|max)?",
        r"(?:slide count|total slides|number of slides|页数|总页数)\s*[:：=]?\s*(\d{1,2})",
        r"(?:共|总共|一共|限制在|控制在)\s*(\d{1,2})\s*页",
        r"(\d{1,2})\s*页",
    ]
    for pat in patterns:
        m = re.search(pat, text or "", re.I)
        if m:
            val = int(m.group(1))
            if 1 <= val <= 60:
                return val, f"instruction text ({m.group(0)!r})"
    return None, "not found"


def parse_duration(wo, case, text):
    hits = pick_string(wo, {"duration_min", "duration_minutes", "minutes", "time_min", "time_limit_min",
                            "time_limit", "talk_minutes", "duration", "timing"})
    for _, v in hits:
        n = parse_int(v)
        if n and 1 <= n <= 240:
            return n, "explicit workorder field"
    n = parse_int(first(pick_string(case, {"duration_min", "duration_minutes", "minutes", "time_limit_min"})))
    if n:
        return n, "explicit case.json field"
    m = re.search(r"(\d{1,3})\s*(?:min(?:ute)?s?|分钟)", text or "", re.I)
    if m:
        return int(m.group(1)), f"instruction text ({m.group(0)!r})"
    return None, "not found"


def parse_audience(wo, case, text):
    hits = pick_string(wo, {"audience", "target_audience", "audience_type", "listeners", "for_audience", "受众"})
    if hits:
        return str(hits[0][1]), "explicit workorder field"
    hits = pick_string(case, {"audience", "target_audience"})
    if hits:
        return str(hits[0][1]), "explicit case.json field"
    m = re.search(r"audience\s*[:：]\s*([^\n.;]{2,80})", text or "", re.I)
    if m:
        return m.group(1).strip(), "instruction text"
    return None, "not found"


def parse_language(wo, case, text):
    hits = pick_string(wo, {"language", "lang", "locale", "output_language", "语言"})
    if hits:
        return str(hits[0][1]).lower(), "explicit workorder field"
    hits = pick_string(case, {"language", "lang", "locale", "output_language"})
    if hits:
        return str(hits[0][1]).lower(), "explicit case.json field"
    if re.search(r"bilingual|双语", text or "", re.I):
        return "bilingual", "instruction text"
    if re.search(r"[\u4e00-\u9fff]", text or "") and not re.search(r"English|英文", text or "", re.I):
        return "zh", "instruction text (CJK)"
    if re.search(r"\b(Chinese|中文)\b", text or "", re.I):
        return "zh", "instruction text"
    return "en", "default (English) unless slides are written in a CJK language"


def find_case_file(input_dir):
    for cand in [input_dir / "case.json", input_dir / "input" / "case.json"]:
        if cand.exists():
            return cand
    files = find_files(input_dir, {".json"})
    for f in files:
        if f.name.lower() == "case.json":
            return f
    return None


def find_workorder(input_dir, case):
    names = ("slide-workorder.json", "slide_workorder.json", "workorder.json", "work-order.json",
             "work_order.json", "edit-workorder.json", "edit_workorder.json")
    files = find_files(input_dir, {".json"})
    for f in files:
        if f.name.lower() in names:
            return f, read_json(f, {})
    for f in files:
        if "workorder" in f.name.lower() or "work-order" in f.name.lower():
            return f, read_json(f, {})
    for key in ("slide_workorder", "workorder", "work_order"):
        if isinstance(case, dict) and isinstance(case.get(key), dict):
            return None, case[key]
    return None, {}


def find_pptx(input_dir, workorder):
    files = find_files(input_dir, {".ppt", ".pptx"})
    template = None
    base = None
    wo_text = json.dumps(workorder, ensure_ascii=False).lower()
    for f in files:
        name = f.name.lower()
        rel = relpath(f, input_dir).lower()
        if template is None and ("template" in name or "target-template" in rel or "template" in rel):
            template = f
        if base is None and any(s in name or s in rel for s in ("starting", "starting-deck", "base-deck",
                                                               "adaptation", "source-deck", "to-edit")):
            base = f
    # explicit paths in workorder
    for p, k, v in walk_keys(workorder):
        if not isinstance(v, str) or not v.lower().endswith((".pptx", ".ppt")):
            continue
        cand = Path(v)
        if not cand.is_absolute():
            cand = input_dir / v
        if not cand.exists():
            cand2 = input_dir / Path(v).name
            cand = cand2 if cand2.exists() else cand
        if "template" in k or "master" in k:
            if cand.exists():
                template = cand
        if any(s in k for s in ("starting", "base", "source_deck", "edit")):
            if cand.exists():
                base = cand
    if template is None:
        # fall back: a pptx that is not the base deck
        for f in files:
            if f != base:
                template = f
                break
    if base is None:
        # an "editing/" folder deck (excluding the template) is the starting deck
        for f in files:
            if f != template and ("edit" in relpath(f, input_dir).lower()):
                base = f
                break
    return template, base, files


def main() -> int:
    ap = argparse.ArgumentParser()
    ap.add_argument("--input", default="/input")
    ap.add_argument("--work", default="/app/work")
    args = ap.parse_args()
    input_dir = Path(args.input)
    work = Path(args.work)
    work.mkdir(parents=True, exist_ok=True)
    warnings = []

    case_path = find_case_file(input_dir)
    case = read_json(case_path, {}) if case_path else {}
    if case is None:
        case = {}
    wo_path, wo = find_workorder(input_dir, case)
    if wo is None:
        wo = {}
    task_md = input_dir / "task.md"
    task_text = read_text(task_md) if task_md.exists() else ""

    template, base_deck, pptx_files = find_pptx(input_dir, wo)

    instruction_text = parse_instruction_text(case, wo)
    if not instruction_text:
        # case.json may hold the instruction under an unusual key: use the whole case text
        instruction_text = json.dumps(case, ensure_ascii=False)[:4000] if case else ""
    combined = instruction_text + "\n" + json.dumps(wo, ensure_ascii=False)
    combined_low = combined.lower()

    explicit_mode = str(first(pick_string(wo, {"mode", "operation", "task_type", "intent", "action", "work_mode"})) or "").lower()
    explicit_mode += " " + str(first(pick_string(case, {"mode", "operation", "task_type", "intent"})) or "").lower()
    if re.search(r"\b(edit|adapt|revise|modify|update)\b|编辑|改编|修改", explicit_mode):
        mode = "edit"
        mode_src = "explicit mode field"
    elif re.search(r"\b(generate|create|build|draft|new)\b|生成|新建", explicit_mode):
        mode = "generate"
        mode_src = "explicit mode field"
    elif base_deck is not None and re.search(EDIT_WORDS, combined_low):
        mode = "edit"
        mode_src = "starting deck present + edit wording in instruction"
    elif re.search(EDIT_WORDS, combined_low) and base_deck is not None:
        mode = "edit"
        mode_src = "edit wording + starting deck"
    else:
        mode = "generate"
        mode_src = "no edit request / no starting deck"
    if mode == "edit" and base_deck is None:
        warnings.append("Edit mode requested but no starting-deck PPTX was found; falling back to generate with the template.")
        mode = "generate"
        mode_src += " (downgraded: base deck missing)"

    slide_count, slide_src = parse_slide_count(wo, case, instruction_text)
    duration, duration_src = parse_duration(wo, case, instruction_text)
    audience, audience_src = parse_audience(wo, case, instruction_text)
    language, language_src = parse_language(wo, case, instruction_text)

    inheritance_hits = pick_string(wo, {"template_inheritance", "inherit_template", "inherit_master",
                                        "preserve_template", "use_template", "template_required"})
    inherit_template = bool(inheritance_hits[0][1]) if inheritance_hits else True
    if isinstance(first(inheritance_hits), str) and str(first(inheritance_hits)).lower() in ("false", "no", "none", "optional"):
        inherit_template = False

    preserve_hits = pick_string(wo, {"source_preservation", "preserve", "preservation", "preserve_facts",
                                     "preserve_numbers", "keep_source", "fact_policy", "preservation_rules"})
    preserve_rules = [v for _, v in preserve_hits]
    keep_template_slides = bool(first(pick_string(wo, {"keep_template_slides", "retain_template_slides",
                                                       "keep_existing_slides"})) or False)

    preserve_strings = []
    for p, k, v in walk_keys(wo):
        if isinstance(v, list) and any(s in k for s in ("must_keep", "must_preserve", "keep_text",
                                                         "preserve_strings", "required_text", "must_include")):
            preserve_strings.extend([str(x) for x in v if isinstance(x, (str, int, float))])
    for p, k, v in walk_keys(case):
        if isinstance(v, list) and k in ("must_keep", "must_preserve", "required_text", "must_include"):
            preserve_strings.extend([str(x) for x in v if isinstance(x, (str, int, float))])

    required_sections = []
    for p, k, v in walk_keys(wo):
        if isinstance(v, list) and k in ("required_sections", "must_cover", "required_slides", "sections", "topics"):
            required_sections.extend([str(x) for x in v if isinstance(x, str)])

    # output contract
    contract_fields = list(DEFAULT_CONTRACT)
    contract_raw = {}
    for obj in (case, wo):
        oc = obj.get("output_contract") if isinstance(obj, dict) else None
        if isinstance(oc, dict):
            contract_raw.update(oc)
            for k in oc:
                if k not in contract_fields:
                    contract_fields.append(k)
        elif isinstance(oc, list):
            for k in oc:
                if isinstance(k, str) and k not in contract_fields:
                    contract_fields.append(k)

    case_id = (case.get("case_id") if isinstance(case, dict) else None) or first(pick_string(wo, {"case_id"}))
    if not case_id:
        case_id = first(pick_string(case, {"id", "example_id"})) or "unknown-case"
        warnings.append("No case_id in case.json/workorder; using %r." % case_id)

    inventory = []
    for f in find_files(input_dir):
        item = {"relpath": relpath(f, input_dir), "path": str(f), "kind": guess_kind(f),
                "bytes": f.stat().st_size, "sha256": sha256_file(f)[:16]}
        inventory.append(item)

    template_rel = relpath(template, input_dir) if template else None
    base_rel = relpath(base_deck, input_dir) if base_deck else None

    workorder = {
        "case_id": str(case_id),
        "mode": mode,
        "mode_source": mode_src,
        "target_slide_count": slide_count,
        "slide_count_source": slide_src,
        "audience": audience,
        "audience_source": audience_src,
        "duration_min": duration,
        "duration_source": duration_src,
        "language": language,
        "language_source": language_src,
        "inherit_template": inherit_template,
        "keep_template_slides": keep_template_slides,
        "template_path": str(template) if template else None,
        "template_relpath": template_rel,
        "base_deck_path": str(base_deck) if base_deck else None,
        "base_deck_relpath": base_rel,
        "preserve_rules": preserve_rules,
        "preserve_strings": preserve_strings,
        "required_sections": required_sections,
        "output_contract_fields": contract_fields,
        "output_contract_raw": contract_raw,
        "instruction_text": instruction_text[:6000],
        "raw_workorder_path": str(wo_path) if wo_path else None,
        "raw_workorder": wo,
        "raw_case_path": str(case_path) if case_path else None,
        "raw_case": case,
        "task_md_path": str(task_md) if task_md.exists() else None,
        "warnings": warnings,
    }
    write_json(work / "workorder.json", workorder)
    discovery = {
        "input_dir": str(input_dir),
        "inventory": inventory,
        "pptx_files": [relpath(f, input_dir) for f in pptx_files],
        "template": template_rel,
        "base_deck": base_rel,
        "mode": mode,
        "target_slide_count": slide_count,
        "duration_min": duration,
        "audience": audience,
        "language": language,
        "contract_fields": contract_fields,
        "warnings": warnings,
    }
    write_json(work / "discovery.json", discovery)
    print(json.dumps({
        "case_id": workorder["case_id"], "mode": mode, "target_slide_count": slide_count,
        "duration_min": duration, "audience": audience, "language": language,
        "template": template_rel, "base_deck": base_rel,
        "contract_fields": contract_fields, "warnings": warnings,
        "n_input_files": len(inventory),
    }, ensure_ascii=False, indent=2))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
