#!/usr/bin/env python3
"""Validate the slide plan (--stage plan) and the built artifacts (--stage output).

Hard checks fail with a non-zero exit code and precise fix hints; warnings are
degradations that must be reported in result.json exceptions.
"""
from __future__ import annotations

import argparse
import json
import re
import sys

sys.dont_write_bytecode = True
import zipfile
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
from common import (  # noqa: E402
    extract_numbers, norm_number, norm_text, number_forms, read_json, read_text, squash, write_json,
)

TITLE_ROLES = {"title", "section", "outline", "thankyou", "acknowledgements"}
CONTENT_ROLES = {"background", "question", "methods", "results", "figure", "table", "discussion",
                 "limitations", "conclusion", "references", "other", "motivation"}
PLACEHOLDER_RE = re.compile(r"\b(lorem ipsum|todo|tbd|placeholder|xxx+|\[insert[^\]]*\]|\{\{[^}]+\}\})\b", re.I)


class Checks:
    def __init__(self):
        self.items = []

    def add(self, cid, name, status, detail=""):
        self.items.append({"id": cid, "name": name, "status": status, "detail": detail})

    def ok(self, cid, name, detail=""):
        self.add(cid, name, "pass", detail)

    def warn(self, cid, name, detail=""):
        self.add(cid, name, "warn", detail)

    def fail(self, cid, name, detail=""):
        self.add(cid, name, "fail", detail)

    def summary(self):
        c = {"pass": 0, "warn": 0, "fail": 0}
        for it in self.items:
            c[it["status"]] = c.get(it["status"], 0) + 1
        status = "failed" if c["fail"] else ("partial" if c["warn"] else "ok")
        return {"counts": c, "status": status}


# --------------------------------------------------------------------------- ref resolution
class RefIndex:
    def __init__(self, work: Path):
        st = read_json(work / "structure.json", {}) or {}
        self.paragraphs = {str(p["id"]).lower(): p for p in st.get("paragraphs", [])}
        self.sections = [s.get("heading", "") for s in st.get("sections", [])]
        caps = read_json(work / "captions.json", {}) or {}
        self.captions = caps.get("captions", [])
        refs = read_json(work / "references.json", {}) or {}
        self.references = refs.get("references", [])
        srcs = read_json(work / "sources.json", {}) or {}
        self.sources = {str(s["id"]).lower(): s for s in srcs.get("sources", [])}
        self.corpus = read_text(work / "corpus.txt") if (work / "corpus.txt").exists() else ""

    @staticmethod
    def norm_label(x):
        x = norm_text(x).lower().replace("figure", "fig").replace("table", "tab")
        x = re.sub(r"[.\s]+", " ", x).strip()
        x = x.replace("fig ", "fig").replace("tab ", "tab")
        return x

    def resolve(self, ref):
        if not isinstance(ref, str) or not ref.strip():
            return False, "", "empty ref"
        raw = norm_text(ref).strip()
        s = raw.lower()
        m = re.match(r"^(?:s(\d+)\s*)?#?p(\d+)$", s)
        if m:
            pid = f"p{m.group(2)}"
            if pid in self.paragraphs:
                return True, "paragraph", self.paragraphs[pid]["locator"]
            return False, "paragraph", f"paragraph {pid} not found"
        m = re.match(r"^r(\d+)$", s)
        if m:
            rid = f"r{m.group(1)}"
            for r in self.references:
                if str(r.get("id", "")).lower() == rid:
                    return True, "reference", r.get("locator", rid)
            return False, "reference", f"reference {rid} not found"
        m = re.match(r"^\[?(\d{1,3})\]?$", s)
        if m:
            num = m.group(1)
            for r in self.references:
                if str(r.get("label", "")).strip("[].") == num:
                    return True, "reference", r.get("locator", num)
            return False, "reference", f"reference [{num}] not found"
        m = re.match(r"^(?:fig(?:ure)?|table|tab)\.?\s*([a-z0-9]+)$", s)
        if m:
            kind = "fig" if s.startswith("fig") else "tab"
            target = self.norm_label(f"{kind}{m.group(1)}")
            for c in self.captions:
                if self.norm_label(c.get("label", "")) == target:
                    return True, "caption", c.get("locator") or c.get("label")
            return False, "caption", f"no caption for {raw!r}"
        if s.startswith("§"):
            head = s.lstrip("§ ").strip()
            for h in self.sections:
                if head == h.lower() or head in h.lower():
                    return True, "section", h
            return False, "section", f"section {raw!r} not found"
        m = re.match(r"^s(\d+)(?:\s*(?:p\.?|page)\s*(\d+))?$", s)
        if m:
            sid = f"s{m.group(1)}"
            if sid in self.sources:
                src = self.sources[sid]
                pages = src.get("pages")
                if m.group(2) and pages and int(m.group(2)) > int(pages):
                    return False, "source", f"page {m.group(2)} out of range for {sid}"
                return True, "source", f"{sid} {src.get('relpath', '')}".strip()
            return False, "source", f"source {sid} not found"
        # heading name without §, or explicit source#paragraph/relpath locator
        for h in self.sections:
            if s and (s == h.lower() or (len(s) >= 4 and s in h.lower())):
                return True, "section", h
        for sid, src in self.sources.items():
            if sid in s:
                return True, "source", src.get("relpath", sid)
        # a quoted fragment that exists verbatim in the corpus is acceptable evidence
        if len(s) >= 12 and squash(raw) in squash(self.corpus):
            return True, "quote", raw[:80]
        return False, "unknown", f"unresolved ref {raw!r}"


def _num_ok(value):
    try:
        return float(value) > 0
    except Exception:
        return False


def iter_bullets(slide):
    for b in slide.get("bullets") or []:
        if isinstance(b, dict):
            yield b.get("text", ""), b
        else:
            yield str(b), {}


def slide_texts(slide):
    parts = [str(slide.get("title") or ""), str(slide.get("subtitle") or "")]
    for text, _ in iter_bullets(slide):
        parts.append(text)
    return "\n".join(parts)


def check_plan(work: Path, checks: Checks):
    wo = read_json(work / "workorder.json", {}) or {}
    plan = read_json(work / "slide_plan.json")
    if not isinstance(plan, dict) or not isinstance(plan.get("slides"), list):
        checks.fail("P01_plan_present", "slide_plan.json present and well-formed",
                    "work/slide_plan.json missing or has no 'slides' list")
        return None
    meta = plan.get("meta") or {}
    mode = str(meta.get("mode") or wo.get("mode") or "generate").lower()
    target = meta.get("target_slide_count") or wo.get("target_slide_count")
    slides_all = [s for s in plan["slides"] if isinstance(s, dict)]
    slides = [s for s in slides_all if str(s.get("op", "")).lower() != "delete"]
    checks.ok("P01_plan_present", "slide_plan.json present and well-formed",
              f"{len(slides)} final slides ({len(slides_all) - len(slides)} delete ops)")

    # case id
    plan_case = str(meta.get("case_id") or plan.get("case_id") or wo.get("case_id"))
    if str(wo.get("case_id")) and plan_case != str(wo.get("case_id")):
        checks.fail("P02_case_id", "meta.case_id matches workorder case_id",
                    f"plan={plan_case!r} workorder={wo.get('case_id')!r}")
    else:
        checks.ok("P02_case_id", "meta.case_id matches workorder case_id", plan_case)

    # slide count
    if target is not None:
        try:
            target_n = int(target)
        except Exception:
            target_n = None
        if target_n is None:
            checks.warn("P03_slide_count", "target slide count", f"non-numeric target {target!r}")
        elif len(slides) == target_n:
            checks.ok("P03_slide_count", "final slide count matches the workorder", f"{len(slides)} == {target_n}")
        else:
            checks.fail("P03_slide_count", "final slide count matches the workorder",
                        f"plan has {len(slides)} final slides, workorder requires {target_n}; "
                        "add/remove entries in slides or fix meta.target_slide_count")
    else:
        checks.warn("P03_slide_count", "target slide count",
                    "workorder does not state a slide count; plan meta.target_slide_count is empty")

    ref_index = RefIndex(work)
    captions = read_json(work / "captions.json", {}) or {}
    caption_labels = {RefIndex.norm_label(c.get("label", "")) for c in captions.get("captions", [])}
    refs_data = read_json(work / "references.json", {}) or {}
    ref_years = {str(r.get("year")) for r in refs_data.get("references", []) if r.get("year")}
    facts = read_json(work / "facts.json", {}) or {}
    corpus = read_text(work / "corpus.txt") if (work / "corpus.txt").exists() else ""
    corpus_numbers = set()
    for tok in extract_numbers(corpus):
        corpus_numbers |= number_forms(tok["raw"])
    for f in facts.get("facts", []):
        corpus_numbers |= number_forms(f.get("raw", ""))
    allow_numbers = set()
    for x in (meta.get("allow_numbers") or []):
        allow_numbers.add(norm_number(str(x.get("value") if isinstance(x, dict) else x)))

    # schema / style
    schema_issues, notes_missing, length_warns, role_list = [], [], [], []
    for i, s in enumerate(slides, start=1):
        role = str(s.get("role") or "").lower()
        role_list.append(role)
        if not role:
            schema_issues.append(f"slide {i}: missing role")
        op = str(s.get("op") or ("keep" if mode == "edit" and s.get("source_slide") else "new")).lower()
        title = str(s.get("title") or "").strip()
        if not title and not (mode == "edit" and op == "keep"):
            schema_issues.append(f"slide {i}: missing title")
        if len(title) > 140:
            length_warns.append(f"slide {i}: title has {len(title)} chars (>140)")
        if PLACEHOLDER_RE.search(title) or PLACEHOLDER_RE.search(slide_texts(s)):
            schema_issues.append(f"slide {i}: placeholder text (TODO/TBD/lorem) in content")
        n_b = 0
        for text, _ in iter_bullets(s):
            n_b += 1
            if len(text) > 220:
                schema_issues.append(f"slide {i}: bullet has {len(text)} chars (>220); split or shorten")
            elif len(text) > 150:
                length_warns.append(f"slide {i}: bullet has {len(text)} chars (>150)")
        if n_b > 7:
            schema_issues.append(f"slide {i}: {n_b} bullets (>7); split across slides or compress to <=5")
        if role in CONTENT_ROLES or role not in TITLE_ROLES:
            if not str(s.get("notes") or "").strip():
                notes_missing.append(f"slide {i} ({role})")
        if len(str(s.get("notes") or "")) > 1500:
            length_warns.append(f"slide {i}: notes have {len(str(s.get('notes')))} chars (>1500)")
    if schema_issues:
        checks.fail("P04_plan_schema", "slide schema, titles, bullet limits", "; ".join(schema_issues[:8]))
    else:
        checks.ok("P04_plan_schema", "slide schema, titles, bullet limits", f"{len(slides)} slides")
    if notes_missing:
        checks.fail("P05_notes", "speaker notes on every content slide",
                    "missing notes: " + ", ".join(notes_missing[:10]))
    else:
        checks.ok("P05_notes", "speaker notes on every content slide")
    if length_warns:
        checks.warn("P06_length", "text length / overflow risk", "; ".join(length_warns[:8]))
    else:
        checks.ok("P06_length", "text length / overflow risk")

    # roles and required sections
    if role_list and role_list[0] != "title":
        checks.warn("P07_roles", "deck opens with a title slide", f"first role is {role_list[0]!r}")
    else:
        checks.ok("P07_roles", "deck opens with a title slide")
    req = wo.get("required_sections") or []
    if req:
        deck_text = " ".join([slide_texts(s) + " " + str(s.get("notes") or "") for s in slides]).lower()
        miss = [r for r in req if str(r).lower() not in deck_text]
        if miss:
            checks.fail("P08_required_sections", "workorder required sections covered", "missing: " + ", ".join(miss))
        else:
            checks.ok("P08_required_sections", "workorder required sections covered", f"{len(req)} covered")
    else:
        checks.ok("P08_required_sections", "workorder required sections covered", "none specified")
    must_keep = wo.get("preserve_strings") or []
    if must_keep:
        deck_text = squash(" ".join(slide_texts(s) for s in slides))
        miss = [m for m in must_keep if squash(m) not in deck_text]
        if miss:
            checks.fail("P09_preserve_strings", "required preserved text present", "missing: " + "; ".join(miss[:8]))
        else:
            checks.ok("P09_preserve_strings", "required preserved text present", f"{len(must_keep)} items")

    # evidence refs
    bad_refs, missing_refs = [], []
    for i, s in enumerate(slides, start=1):
        role = str(s.get("role") or "").lower()
        refs = list(s.get("source_refs") or [])
        refs += [r for _, b in iter_bullets(s) for r in (b.get("refs") or [])]
        for q in (s.get("quotes") or []):
            if not (isinstance(q, str) and len(q.strip()) >= 12 and squash(q) in squash(corpus)):
                bad_refs.append(f"slide {i}: quote not found verbatim in sources: {str(q)[:60]!r}")
        if not refs and role not in ("title", "outline", "thankyou", "acknowledgements") and str(s.get("op", "new")).lower() != "keep":
            missing_refs.append(f"slide {i} ({role})")
        for r in refs:
            ok, kind, detail = ref_index.resolve(r)
            if not ok:
                bad_refs.append(f"slide {i}: {r!r} -> {detail}")
    if bad_refs:
        checks.fail("P10_evidence_refs", "every source ref resolves to the actual material", "; ".join(bad_refs[:10]))
    elif missing_refs:
        checks.fail("P10_evidence_refs", "every content slide maps to a source locator",
                    "no source_refs on slides: " + ", ".join(missing_refs[:10]))
    else:
        checks.ok("P10_evidence_refs", "every content slide maps to a source locator")

    # numbers traced
    unknown, allowed_hits = [], []
    for i, s in enumerate(slides, start=1):
        text = slide_texts(s)
        toks = extract_numbers(text)
        for tok in toks:
            forms = number_forms(tok["raw"])
            if forms & corpus_numbers:
                continue
            if tok["norm"] in allow_numbers:
                allowed_hits.append(f"slide {i}: {tok['raw']} (allow_numbers)")
                continue
            # structural labels (Fig. 2 / Table 1 / Section 3) resolved against real captions
            ctx = tok["context"]
            if re.search(r"(?:^|[^A-Za-z])(?:Fig(?:ure)?\.?|Table|Tab\.?)\s*$", ctx, re.I):
                label = RefIndex.norm_label(("fig" if re.search(r"fig", ctx, re.I) else "tab") + tok["norm"])
                if label in caption_labels:
                    continue
                unknown.append(f"slide {i}: {tok['raw']} refers to a missing caption ({ctx[-20:]!r})")
                continue
            if re.search(r"(?:^|[^A-Za-z])(?:Section|Sec\.|§|Step|Ref\.?|\[|pp?\.|page|minutes?|min\b|图|表)\s*$", ctx, re.I):
                continue
            if re.match(r"^\s*" + re.escape(tok["raw"]) + r"\s*[.)]", text) and tok["norm"].isdigit() and 1 <= int(float(tok["norm"])) <= 20:
                continue  # section numbering at the start of a title
            unknown.append(f"slide {i}: {tok['raw']} not found in sources (context: {tok['context'][-50:]!r})")
        for n in (s.get("numbers") or []):
            forms = number_forms(str(n))
            if not (forms & corpus_numbers):
                unknown.append(f"slide {i}: declared number {n!r} not found in sources")
    if unknown:
        checks.fail("P11_numbers", "numbers on slides trace to source material", "; ".join(unknown[:12]))
    else:
        checks.ok("P11_numbers", "numbers on slides trace to source material",
                  (", ".join(allowed_hits[:4]) if allowed_hits else ""))
    if allowed_hits:
        checks.warn("P11b_allow_numbers", "numbers explicitly allowed without source match",
                    "; ".join(allowed_hits[:8]))

    # visual captions
    visual_issues, visual_warns = [], []
    for i, s in enumerate(slides, start=1):
        v = s.get("visual") or {}
        if not isinstance(v, dict):
            continue
        kind = str(v.get("kind", "none")).lower()
        if kind in ("none", ""):
            continue
        src = str(v.get("source") or "")
        label = None
        m = re.search(r"(fig(?:ure)?|tab(?:le)?)\.?\s*([0-9]+[a-z]?)", src, re.I)
        if m:
            label = RefIndex.norm_label(("fig" if m.group(1).lower().startswith("fig") else "tab") + m.group(2))
        if label and label not in caption_labels:
            visual_issues.append(f"slide {i}: visual source {src!r} has no matching caption in the material")
        img = v.get("image")
        if kind in ("figure", "image", "table") and not (img and Path(str(img)).exists()) and not v.get("rows"):
            visual_warns.append(f"slide {i}: {kind} has no image/data -> caption-only slide (document as exception)")
    if visual_issues:
        checks.fail("P12_visuals", "visual sources match actual figures/tables", "; ".join(visual_issues[:8]))
    elif visual_warns:
        checks.warn("P12_visuals", "visual sources match actual figures/tables", "; ".join(visual_warns[:8]))
    else:
        checks.ok("P12_visuals", "visual sources match actual figures/tables")

    # time budget
    duration = meta.get("duration_min") or wo.get("duration_min")
    times = []
    for s in slides:
        try:
            t = float(s.get("time_min"))
            if t > 0:
                times.append(t)
        except Exception:
            pass
    if duration:
        explicit = [float(s.get("time_min")) for s in slides if _num_ok(s.get("time_min"))]
        missing = len(slides) - len(explicit)
        if not explicit:
            checks.warn("P13_time", "talk fits the time budget",
                        "no per-slide time_min set; allocate the talk time in slide_plan.json")
        else:
            remaining = max(0.0, float(duration) - sum(explicit)) if missing else 0.0
            total = sum(explicit) + (remaining if missing else 0.0)
            if total > float(duration) * 1.08:
                checks.fail("P13_time", "talk fits the time budget",
                            f"slide times sum to {total:.1f} min > {duration} min")
            elif total < float(duration) * 0.6:
                checks.warn("P13_time", "talk fits the time budget",
                            f"slide times sum to {total:.1f} min, well under {duration} min")
            else:
                checks.ok("P13_time", "talk fits the time budget",
                          f"{total:.1f}/{duration} min" + (f" ({missing} slide(s) share the remainder)" if missing else ""))
    else:
        checks.warn("P13_time", "talk fits the time budget", "duration or per-slide time_min not set")

    # edit mode traceability
    if mode == "edit":
        base_model = read_json(work / "base_deck_model.json", {}) or {}
        base_n = len(base_model.get("slides", []))
        used, issues = set(), []
        for i, s in enumerate(slides, start=1):
            if s.get("source_slide") is not None:
                try:
                    idx = int(s["source_slide"])
                except Exception:
                    idx = -1
                if not (1 <= idx <= base_n):
                    issues.append(f"slide {i}: source_slide {s.get('source_slide')} outside base deck (1..{base_n})")
                elif idx in used:
                    issues.append(f"slide {i}: source_slide {idx} used twice")
                used.add(idx)
        if base_n == 0:
            issues.append("base deck model has no slides")
        if issues:
            checks.fail("P14_edit_sources", "edit-mode source slide references", "; ".join(issues[:8]))
        else:
            dropped = sorted(set(range(1, base_n + 1)) - used)
            checks.ok("P14_edit_sources", "edit-mode source slide references",
                      f"reused {len(used)}/{base_n}; dropped {dropped}")

    # language heuristics
    lang = str(meta.get("language") or wo.get("language") or "").lower()
    if lang in ("zh", "chinese"):
        all_text = " ".join(slide_texts(s) for s in slides)
        cjk = len(re.findall(r"[\u4e00-\u9fff]", all_text))
        if cjk < 20:
            checks.warn("P15_language", "output language matches workorder",
                        "workorder language is zh but slides have little CJK text")
        else:
            checks.ok("P15_language", "output language matches workorder", f"{cjk} CJK chars")
    elif lang in ("en", "english"):
        checks.ok("P15_language", "output language matches workorder", "en (technical terms allowed)")
    else:
        checks.ok("P15_language", "output language matches workorder", lang or "unspecified")

    return {"plan": plan, "slides": slides, "mode": mode, "target": target}


def check_output(work: Path, out: Path, checks: Checks):
    wo = read_json(work / "workorder.json", {}) or {}
    plan = read_json(work / "slide_plan.json", {}) or {}
    slides = [s for s in plan.get("slides", []) if isinstance(s, dict) and str(s.get("op", "")).lower() != "delete"]
    meta = plan.get("meta") or {}
    mode = str(meta.get("mode") or wo.get("mode") or "generate").lower()
    target = meta.get("target_slide_count") or wo.get("target_slide_count")
    deck = out / "presentation.pptx"
    pdf = out / "presentation.pdf"
    build = read_json(work / "build_report.json", {}) or {}
    export = read_json(work / "export_report.json", {}) or {}

    if not deck.exists() or deck.stat().st_size < 1000:
        checks.fail("O01_deck_exists", "editable presentation.pptx exists", f"{deck} missing or too small")
        return
    try:
        with zipfile.ZipFile(deck) as z:
            names = z.namelist()
            has_pres = "ppt/presentation.xml" in names
        if not has_pres:
            checks.fail("O01_deck_exists", "editable presentation.pptx exists", "not a valid PPTX package")
            return
        checks.ok("O01_deck_exists", "editable presentation.pptx exists",
                  f"{deck.stat().st_size} bytes, {sum(1 for n in names if n.startswith('ppt/slides/slide'))} slide parts")
    except Exception as exc:
        checks.fail("O01_deck_exists", "editable presentation.pptx exists", f"zip error: {exc}")
        return

    try:
        from pptx import Presentation  # type: ignore
        prs = Presentation(str(deck))
        slides_deck = list(prs.slides)
    except Exception as exc:
        checks.fail("O02_deck_opens", "deck opens with python-pptx", str(exc)[:200])
        return
    checks.ok("O02_deck_opens", "deck opens with python-pptx", f"{len(slides_deck)} slides")

    if target is not None and len(slides_deck) != int(target):
        checks.fail("O03_slide_count", "deck slide count equals the workorder target",
                    f"deck has {len(slides_deck)}, target {target}")
    else:
        checks.ok("O03_slide_count", "deck slide count equals the workorder target",
                  f"{len(slides_deck)} slides")

    # per-slide content vs plan
    title_mismatch, notes_missing, bullets_short = [], [], []
    text_by_slide = []
    for i, (s, planned) in enumerate(zip(slides_deck, slides), start=1):
        title = ""
        try:
            if s.shapes.title is not None:
                title = s.shapes.title.text_frame.text.strip()
        except Exception:
            pass
        notes = ""
        try:
            if s.has_notes_slide:
                notes = s.notes_slide.notes_text_frame.text.strip()
        except Exception:
            pass
        body_texts = []
        for sh in s.shapes:
            if getattr(sh, "has_text_frame", False):
                body_texts.append(sh.text_frame.text)
        text_by_slide.append("\n".join(body_texts))
        planned_title = str(planned.get("title") or "").strip()
        op = str(planned.get("op") or ("keep" if mode == "edit" and planned.get("source_slide") else "new")).lower()
        if planned_title and squash(title) != squash(planned_title):
            title_mismatch.append(f"slide {i}: deck title {title[:50]!r} != plan {planned_title[:50]!r}")
        if not notes and op != "keep":
            role = str(planned.get("role") or "").lower()
            if role not in TITLE_ROLES:
                notes_missing.append(f"slide {i} ({role})")
        n_b = len(planned.get("bullets") or [])
        if n_b > 0 and op != "keep":
            # each planned bullet's first 18 chars should appear in the slide text
            joined = squash(text_by_slide[-1])
            missing = 0
            for text, _ in iter_bullets(planned):
                frag = squash(text)[:24]
                if frag and frag not in joined:
                    missing += 1
            if missing > 0:
                bullets_short.append(f"slide {i}: {missing}/{n_b} planned bullets not found in the deck")
    if title_mismatch:
        checks.fail("O04_content", "deck content matches the approved plan", "; ".join(title_mismatch[:8]))
    elif bullets_short:
        checks.fail("O04_content", "deck content matches the approved plan", "; ".join(bullets_short[:8]))
    else:
        checks.ok("O04_content", "deck content matches the approved plan", f"{len(slides_deck)} slides")
    if notes_missing:
        checks.fail("O05_notes", "speaker notes present in the deck", "missing: " + ", ".join(notes_missing[:10]))
    else:
        checks.ok("O05_notes", "speaker notes present in the deck")

    # template inheritance
    tmpl = read_json(work / "template_model.json", {}) or {}
    base = read_json(work / "base_deck_model.json", {}) or {}
    ref_model = base if mode == "edit" and base.get("slides") else tmpl
    ref_layouts = {l["name"] for l in ref_model.get("layouts", []) if isinstance(l, dict)} or set(ref_model.get("layout_names") or [])
    used_layouts = []
    try:
        used_layouts = [s.slide_layout.name for s in slides_deck]
    except Exception:
        pass
    bad_layouts = sorted({l for l in used_layouts if ref_layouts and l not in ref_layouts})
    size_ok = True
    try:
        if ref_model.get("slide_width_in") and abs(round(prs.slide_width / 914400, 2) - float(ref_model["slide_width_in"])) > 0.02:
            size_ok = False
        if ref_model.get("slide_height_in") and abs(round(prs.slide_height / 914400, 2) - float(ref_model["slide_height_in"])) > 0.02:
            size_ok = False
    except Exception:
        pass
    if bad_layouts:
        checks.fail("O06_template", "deck inherits the target template/base deck layouts",
                    "layouts not in reference deck: " + ", ".join(bad_layouts))
    elif not size_ok:
        checks.fail("O06_template", "deck inherits the target template/base deck layouts",
                    "slide size differs from the reference deck")
    else:
        checks.ok("O06_template", "deck inherits the target template/base deck layouts",
                  f"layouts used: {sorted(set(used_layouts))}; size kept")
    if mode == "generate" and not tmpl.get("exists", tmpl.get("slides") is not None):
        checks.warn("O06b_template", "template supplied by the case", "no template model (template missing)")

    # visuals: pictures/tables only for planned visuals
    planned_img = 0
    for s in slides:
        v = s.get("visual") or {}
        if isinstance(v, dict) and v.get("image") and Path(str(v.get("image"))).exists():
            planned_img += 1
    actual_pics = 0
    actual_tables = 0
    try:
        from pptx.enum.shapes import MSO_SHAPE_TYPE  # type: ignore
        for s in slides_deck:
            for sh in s.shapes:
                if sh.shape_type == MSO_SHAPE_TYPE.PICTURE:
                    actual_pics += 1
                if getattr(sh, "has_table", False):
                    actual_tables += 1
    except Exception:
        pass
    if actual_pics > planned_img:
        checks.fail("O07_visuals", "no invented pictures/charts",
                    f"deck has {actual_pics} pictures but plan authorises {planned_img}")
    else:
        checks.ok("O07_visuals", "no invented pictures/charts",
                  f"{actual_pics} pictures, {actual_tables} tables (planned images {planned_img})")

    # pdf
    if not pdf.exists() or pdf.stat().st_size < 100:
        checks.fail("O08_pdf", "exported PDF exists", f"{pdf} missing")
    else:
        head = pdf.read_bytes()[:8]
        if head.startswith(b"%PDF"):
            method = export.get("method", "unknown")
            if method == "fallback_text_pdf":
                checks.warn("O08_pdf", "exported PDF exists",
                            f"{pdf.stat().st_size} bytes; text-only fallback (no LibreOffice)")
            else:
                checks.ok("O08_pdf", "exported PDF exists", f"{pdf.stat().st_size} bytes; {method}")
        else:
            checks.fail("O08_pdf", "exported PDF exists", "file is not a PDF (bad magic)")

    # result.json
    result = read_json(out / "result.json")
    contract = list(wo.get("output_contract_fields") or ["case_id", "status", "editable_source",
                                                         "export_artifact", "content_map",
                                                         "compliance_checks", "exceptions"])
    if not isinstance(result, dict):
        checks.warn("O09_result", "result.json present with all contract fields",
                    "result.json not written yet (run finalize.py; re-run this check afterwards)")
        return
    missing = [k for k in contract if k not in result]
    if missing:
        checks.fail("O09_result", "result.json present with all contract fields", "missing: " + ", ".join(missing))
    else:
        checks.ok("O09_result", "result.json present with all contract fields", f"{len(contract)} fields")
    if str(result.get("case_id")) != str(wo.get("case_id")):
        checks.fail("O10_case_id", "result.case_id matches the input case_id",
                    f"{result.get('case_id')!r} != {wo.get('case_id')!r}")
    else:
        checks.ok("O10_case_id", "result.case_id matches the input case_id")
    status = str(result.get("status", ""))
    if export.get("method") == "fallback_text_pdf" and status == "ok":
        checks.fail("O11_status", "result.status is honest about degradations",
                    "PDF export used the text fallback but status is 'ok'; set status='partial'")
    elif status not in ("ok", "partial", "failed"):
        checks.fail("O11_status", "result.status is honest about degradations", f"status={status!r}")
    else:
        checks.ok("O11_status", "result.status is honest about degradations", status)
    for key in ("editable_source", "export_artifact"):
        val = result.get(key)
        if isinstance(val, str) and val:
            if not (out / val).exists() and not Path(val).exists():
                checks.fail("O12_artifacts", "declared artifacts exist", f"{key}={val!r} not found")
    if result.get("editable_source") and result.get("export_artifact"):
        checks.ok("O12_artifacts", "declared artifacts exist",
                  f"{result.get('editable_source')}, {result.get('export_artifact')}")
    cm = result.get("content_map")
    if not cm:
        checks.fail("O13_content_map", "content_map has per-slide evidence", "content_map empty")
    else:
        checks.ok("O13_content_map", "content_map has per-slide evidence",
                  f"{len(cm) if hasattr(cm, '__len__') else 'n/a'} entries")
    cc = result.get("compliance_checks")
    if not cc:
        checks.fail("O14_compliance", "compliance_checks present", "compliance_checks empty")
    else:
        checks.ok("O14_compliance", "compliance_checks present",
                  f"{len(cc) if hasattr(cc, '__len__') else 'n/a'} items")
    if not isinstance(result.get("exceptions"), list):
        checks.fail("O15_exceptions", "exceptions is a list (possibly empty)",
                    f"type={type(result.get('exceptions')).__name__}")
    else:
        checks.ok("O15_exceptions", "exceptions is a list (possibly empty)", f"{len(result['exceptions'])} items")


def main() -> int:
    ap = argparse.ArgumentParser()
    ap.add_argument("--work", default="/app/work")
    ap.add_argument("--out", default="/app/output")
    ap.add_argument("--stage", choices=["plan", "output"], default="plan")
    args = ap.parse_args()
    work = Path(args.work)
    out = Path(args.out)
    checks = Checks()
    plan_info = check_plan(work, checks)
    if args.stage == "output":
        check_output(work, out, checks)
    summary = checks.summary()
    report = {"stage": args.stage, "checks": checks.items, "summary": summary,
              "status": summary["status"]}
    if args.stage == "plan":
        write_json(work / "plan_validation.json", report)
    write_json(work / "validation.json", report)
    print(json.dumps({"stage": args.stage, "status": summary["status"], "counts": summary["counts"],
                      "failed": [c["id"] + ": " + c["detail"] for c in checks.items if c["status"] == "fail"],
                      "warned": [c["id"] + ": " + c["detail"] for c in checks.items if c["status"] == "warn"]},
                     ensure_ascii=False, indent=2))
    return 0 if summary["counts"]["fail"] == 0 else 2


if __name__ == "__main__":
    raise SystemExit(main())
