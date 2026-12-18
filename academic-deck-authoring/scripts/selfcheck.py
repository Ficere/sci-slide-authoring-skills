#!/usr/bin/env python3
"""End-to-end self-check on synthetic cases (never the hidden cases).

Creates under <work>/_selfcheck:
  gen/   generate mode: template + sample slide + docx/csv/png material, 8-slide plan
  edit/  edit mode: 6-slide starting deck adapted to a 6-slide funding-review deck
and negative tests (invented number, unresolved ref, fabricated quote, wrong slide count,
missing notes).

Run with a Python that has python-pptx (and optionally python-docx/Pillow):
  python3 scripts/selfcheck.py --work work
"""
from __future__ import annotations

import argparse
import json
import os
import shutil
import subprocess
import sys

sys.dont_write_bytecode = True
from pathlib import Path

HERE = Path(__file__).resolve().parent
sys.path.insert(0, str(HERE))
from common import read_json, write_json  # noqa: E402

RESULTS = []


def check(cond, name, detail=""):
    RESULTS.append({"name": name, "ok": bool(cond), "detail": str(detail)[:400]})
    print(("PASS " if cond else "FAIL ") + name + ((" :: " + str(detail)[:300]) if detail and not cond else ""))
    return bool(cond)


def run(script, *args, expect=0):
    cmd = [sys.executable, str(HERE / script)] + [str(a) for a in args]
    proc = subprocess.run(cmd, capture_output=True, text=True, timeout=600,
                           env=dict(os.environ, PYTHONDONTWRITEBYTECODE="1"))
    if expect is not None and proc.returncode not in ((expect,) if isinstance(expect, int) else expect):
        print("CMD FAILED:", " ".join(cmd))
        print("STDOUT:", proc.stdout[-2500:])
        print("STDERR:", proc.stderr[-2500:])
    return proc


def make_paper_text():
    return """# Sleep and Memory Consolidation: A Randomized Crossover Study

## Abstract
We tested whether a night of sleep improves recall of learned material. Forty-eight healthy adults (n = 48, aged 19 to 34 years) completed two conditions in a randomized crossover design. Recall accuracy was 0.82 after sleep and 0.71 after wake (p = 0.003). Sleep therefore improved recall in this sample.

## Introduction
Sleep is thought to support memory consolidation. Prior work reported a benefit of sleep for declarative recall, but sample sizes were small and the duration of follow-up varied.

## Methods
Participants completed 8 weeks of testing in a controlled laboratory setting. Each participant learned a list of words and was tested after a night of sleep or a night of wake. Recall accuracy was the proportion of words correctly recalled. Statistical testing used a paired t-test.

## Results
Recall accuracy after sleep was 0.82 compared with 0.71 after wake (p = 0.003, n = 48). The difference was consistent across the 8 weeks of testing.

Fig. 1: Recall accuracy (mean proportion correct) after sleep and wake conditions.

Table 1: Participant characteristics by condition.

## Discussion
The results are consistent with a role for sleep in memory consolidation. The effect may reflect reduced interference during sleep rather than active consolidation.

## Limitations
Our sample was small and came from a single site. The 8 weeks of testing may not reflect long-term retention, and the study did not measure sleep architecture.

## Conclusion
In this sample, sleep was associated with higher recall accuracy than wake. Larger multi-site studies are needed before causal claims about consolidation are made.

## References
[1] Smith, A. (2019). Sleep and memory consolidation. Nature Neuroscience. doi:10.1038/s41593-019-0001-2
[2] Jones, B. (2021). Cue reactivity in memory. Cell Reports. doi:10.1016/j.celrep.2021.000001
"""


def build_materials(root: Path):
    """Create template, starting deck, docx, csv and a PNG chart under root/artifacts."""
    from pptx import Presentation
    from pptx.util import Inches, Pt

    artifacts = root / "artifacts"
    artifacts.mkdir(parents=True, exist_ok=True)
    template = artifacts / "target-template.pptx"
    prs = Presentation()
    prs.save(str(template))

    # starting deck: 6 slides with notes
    base = artifacts / "starting-deck.pptx"
    prs = Presentation(str(template))
    layouts = list(prs.slide_layouts)
    title_layout = next(l for l in layouts if "Title Slide" in l.name)
    content_layout = next(l for l in layouts if "Title and Content" in l.name)
    s = prs.slides.add_slide(title_layout)
    s.shapes.title.text = "Sleep and Recall: Internal Lab Update"
    if len(s.placeholders) > 1:
        s.placeholders[1].text = "Weekly lab meeting · 10 minutes"
    s.notes_slide.notes_text_frame.text = "Introduce the study and the question."
    content = [
        ("Background", ["Sleep supports memory consolidation.", "Prior samples were small."]),
        ("Methods", ["48 adults, randomized crossover.", "8 weeks of testing."]),
        ("Results", ["Recall 0.82 after sleep vs 0.71 after wake.", "p = 0.003."]),
        ("Conclusion", ["Sleep was associated with higher recall.", "Larger studies are needed."]),
        ("References", ["Smith 2019", "Jones 2021"]),
    ]
    for title, bullets in content:
        s = prs.slides.add_slide(content_layout)
        s.shapes.title.text = title
        body = s.placeholders[1].text_frame
        body.text = bullets[0]
        for b in bullets[1:]:
            body.add_paragraph().text = b
        s.notes_slide.notes_text_frame.text = f"Talk through the {title.lower()} slide."
    prs.save(str(base))

    # add a pre-existing sample slide to the template to test removal in generate mode
    prs = Presentation(str(template))
    s = prs.slides.add_slide(content_layout)
    s.shapes.title.text = "Template sample (should be removed)"
    s.placeholders[1].text = "Sample body"
    prs.save(str(template))

    # material: docx paper + csv table + png figure
    paper_text = make_paper_text()
    (root / "paper.md").write_text(paper_text, encoding="utf-8")
    try:
        from docx import Document  # type: ignore
        doc = Document()
        for block in paper_text.split("\n\n"):
            block = block.strip()
            if not block:
                continue
            if block.startswith("# "):
                doc.add_heading(block[2:], level=1)
            elif block.startswith("## "):
                doc.add_heading(block[3:], level=2)
            else:
                doc.add_paragraph(block)
        doc.save(str(artifacts / "paper.docx"))
    except Exception:
        pass
    (artifacts / "data.csv").write_text("condition,mean,se\nsleep,0.82,0.03\nwake,0.71,0.04\n", encoding="utf-8")
    try:
        from PIL import Image, ImageDraw  # type: ignore
        img = Image.new("RGB", (720, 420), "white")
        d = ImageDraw.Draw(img)
        d.rectangle([80, 60, 340, 300], outline="black", fill="#4C78A8")
        d.rectangle([400, 130, 660, 300], outline="black", fill="#F58518")
        d.text((150, 320), "sleep", fill="black")
        d.text((490, 320), "wake", fill="black")
        d.text((60, 20), "Recall accuracy (synthetic)", fill="black")
        img.save(artifacts / "figure1.png")
    except Exception:
        pass
    return template, base, artifacts / "figure1.png"


def find_pid(work: Path, substr):
    st = read_json(work / "structure.json", {}) or {}
    for p in st.get("paragraphs", []):
        if substr.lower() in p.get("text", "").lower():
            return p["id"]
    return "P1"


def setup_gen(base: Path, image: Path):
    root = base / "gen"
    inp = root / "input"
    inp.mkdir(parents=True, exist_ok=True)
    work = root / "work"
    out = root / "output"
    for d in (work, out):
        d.mkdir(parents=True, exist_ok=True)
    template, deck, _ = build_materials(inp)
    write_json(inp / "case.json", {
        "case_id": "SYN-GEN-001",
        "task_instruction": "Turn the paper into an 8-slide lab-meeting deck for 10 minutes using the supplied template.",
        "output_contract": ["case_id", "status", "editable_source", "export_artifact", "content_map",
                            "compliance_checks", "exceptions", "slide_plan", "time_plan", "change_log"],
    })
    (inp / "task.md").write_text("Synthetic generate case (not a hidden case).\n", encoding="utf-8")
    write_json(inp / "artifacts" / "slide-workorder.json", {
        "case_id": "SYN-GEN-001",
        "mode": "generate",
        "slide_count": 8,
        "audience": "internal lab meeting",
        "duration_min": 10,
        "language": "en",
        "template": "artifacts/target-template.pptx",
        "template_inheritance": True,
        "source_preservation": ["numbers and figure captions must match the paper"],
        "must_include": ["limitations"],
        "output_contract": ["case_id", "status", "editable_source", "export_artifact", "content_map",
                            "compliance_checks", "exceptions", "slide_plan", "time_plan", "change_log"],
    })
    run("probe_env.py", "--work", work)
    run("discover.py", "--input", inp, "--work", work)
    run("extract_sources.py", "--input", inp, "--work", work)
    run("inspect_deck.py", "--work", work)
    p = lambda s: find_pid(work, s)
    pid_results = p("Recall accuracy after sleep was 0.82")
    pid_methods = p("Participants completed 8 weeks")
    pid_lim = p("Our sample was small")
    pid_intro = p("Sleep is thought to support")
    pid_concl = p("In this sample")
    pid_title = p("Sleep and Memory Consolidation")
    image_path = str(image) if image.exists() else None
    slides = [
        {"role": "title", "title": "Sleep and Memory Consolidation", "subtitle": "Synthetic randomized crossover study · lab meeting",
         "notes": "Introduce the study and why sleep matters for memory.", "source_refs": [pid_title], "time_min": 0.8},
        {"role": "background", "title": "Sleep is thought to support memory consolidation",
         "bullets": [{"text": "Prior work reported a sleep benefit for declarative recall.", "refs": [pid_intro]},
                     {"text": "Earlier samples were small and follow-up varied.", "refs": [pid_intro]}],
         "notes": "Frame the open question with the two prior limitations.", "source_refs": [pid_intro], "time_min": 1.2},
        {"role": "question", "title": "Does a night of sleep improve recall?",
         "bullets": [{"text": "Compare recall after sleep vs wake in the same adults.", "refs": [pid_results]},
                     {"text": "Measure recall accuracy as proportion correct.", "refs": [pid_methods]}],
         "notes": "State the question in one sentence before methods.", "source_refs": [pid_results, pid_methods], "time_min": 1.0},
        {"role": "methods", "title": "Randomized crossover with 8 weeks of testing",
         "bullets": [{"text": "48 healthy adults completed both conditions.", "refs": [pid_methods]},
                     {"text": "Each participant learned a word list before sleep or wake.", "refs": [pid_methods]},
                     {"text": "Paired t-test compared recall accuracy.", "refs": [pid_methods]}],
         "notes": "Keep methods to three points; mention the crossover design.", "source_refs": [pid_methods],
         "numbers": ["48", "8"], "time_min": 1.4},
        {"role": "results", "title": "Sleep was associated with higher recall",
         "bullets": [{"text": "Recall accuracy was 0.82 after sleep and 0.71 after wake.", "refs": [pid_results]},
                     {"text": "The difference was significant (p = 0.003, n = 48).", "refs": [pid_results]},
                     {"text": "The direction was consistent across the 8 weeks.", "refs": [pid_results]}],
         "notes": "Read the two means first, then the p value; do not say 'proves'.", "source_refs": [pid_results],
         "numbers": ["0.82", "0.71", "0.003", "48"], "time_min": 1.8},
        {"role": "figure", "title": "Recall accuracy by condition",
         "bullets": [{"text": "Sleep condition 0.82 vs wake 0.71.", "refs": [pid_results]},
                     {"text": "Bars show mean recall accuracy.", "refs": ["Fig. 1"]}],
         "visual": {"kind": "figure", "source": "Fig. 1", "caption": "Fig. 1: Recall accuracy (mean proportion correct) after sleep and wake conditions.",
                    "image": image_path},
         "notes": "Point to the figure; the synthetic bars are illustrative of the reported means.", "source_refs": [pid_results, "Fig. 1"],
         "time_min": 1.4},
        {"role": "limitations", "title": "Limitations: small, single-site, short follow-up",
         "bullets": [{"text": "Sample was small and from one site.", "refs": [pid_lim]},
                     {"text": "8 weeks may not reflect long-term retention.", "refs": [pid_lim]},
                     {"text": "Sleep architecture was not measured.", "refs": [pid_lim]}],
         "notes": "Be explicit that the data are associational and the sample is small.", "source_refs": [pid_lim],
         "time_min": 1.2},
        {"role": "conclusion", "title": "Sleep was associated with higher recall in this sample",
         "bullets": [{"text": "Larger multi-site studies are needed before causal claims.", "refs": [pid_concl]},
                     {"text": "The next step is measuring sleep architecture.", "refs": [pid_lim]}],
         "notes": "Close on the claim boundary and the next study.", "source_refs": [pid_concl, pid_lim],
         "time_min": 1.2},
    ]
    plan = {"meta": {"case_id": "SYN-GEN-001", "mode": "generate", "target_slide_count": 8,
                     "audience": "internal lab meeting", "duration_min": 10, "language": "en",
                     "template": str(template), "case_id_note": "synthetic",
                     "globals": {"page_numbers": True}},
            "slides": slides}
    write_json(work / "slide_plan.json", plan)
    return {"input": inp, "work": work, "out": out, "template": template, "deck": out / "presentation.pptx",
            "pdf": out / "presentation.pdf", "root": root, "slides": slides}


def setup_edit(base: Path, image: Path):
    root = base / "edit"
    inp = root / "input"
    inp.mkdir(parents=True, exist_ok=True)
    work = root / "work"
    out = root / "output"
    for d in (work, out):
        d.mkdir(parents=True, exist_ok=True)
    template, deck, _ = build_materials(inp)
    write_json(inp / "case.json", {
        "case_id": "SYN-EDIT-001",
        "task_instruction": "Adapt the 6-slide internal lab deck into a 6-slide deck for funding reviewers in 6 minutes.",
        "output_contract": ["case_id", "status", "editable_source", "export_artifact", "content_map",
                            "compliance_checks", "exceptions", "slide_plan", "time_plan", "change_log"],
    })
    (inp / "task.md").write_text("Synthetic edit case (not a hidden case).\n", encoding="utf-8")
    write_json(inp / "artifacts" / "slide-workorder.json", {
        "case_id": "SYN-EDIT-001", "mode": "edit", "slide_count": 6,
        "audience": "funding reviewers", "duration_min": 6, "language": "en",
        "template": "artifacts/target-template.pptx", "base_deck": "artifacts/starting-deck.pptx",
        "instruction": "Adapt the starting deck for funding reviewers in 6 minutes: rewrite background and results, add a limitations slide, keep the title, drop the references slide.",
        "source_preservation": ["do not change reported numbers"],
        "output_contract": ["case_id", "status", "editable_source", "export_artifact", "content_map",
                            "compliance_checks", "exceptions", "slide_plan", "time_plan", "change_log"],
    })
    run("probe_env.py", "--work", work)
    run("discover.py", "--input", inp, "--work", work)
    run("extract_sources.py", "--input", inp, "--work", work)
    run("inspect_deck.py", "--work", work)
    p = lambda s: find_pid(work, s)
    pid_results = p("Recall accuracy after sleep was 0.82")
    pid_methods = p("Participants completed 8 weeks")
    pid_lim = p("Our sample was small")
    pid_intro = p("Sleep is thought to support")
    pid_concl = p("In this sample")
    image_path = str(image) if image.exists() else None
    slides = [
        {"source_slide": 1, "op": "keep", "role": "title",
         "notes": "Open with the question and the funding relevance.",
         "change_reason": "title slide kept; only the speaker notes were refreshed"},
        {"source_slide": 2, "op": "replace", "role": "background",
         "title": "Why memory consolidation matters to reviewers",
         "bullets": [{"text": "Sleep is thought to support memory consolidation.", "refs": [pid_intro]},
                     {"text": "Earlier samples were small and follow-up varied.", "refs": [pid_intro]}],
         "notes": "Frame the gap in two sentences, then move to the design.",
         "change_reason": "retitled and shortened for reviewers", "source_refs": [pid_intro], "time_min": 1.0},
        {"source_slide": 3, "op": "replace", "role": "methods",
         "title": "Methods in one slide",
         "bullets": [{"text": "48 adults, randomized crossover, 8 weeks of testing.", "refs": [pid_methods]},
                     {"text": "Recall accuracy measured as proportion correct.", "refs": [pid_methods]},
                     {"text": "Paired t-test; same participants in both conditions.", "refs": [pid_methods]}],
         "notes": "Reviewers only need design, sample and outcome measure.",
         "change_reason": "compressed to three bullets; numbers unchanged", "source_refs": [pid_methods],
         "numbers": ["48", "8"], "time_min": 1.2},
        {"source_slide": 4, "op": "replace", "role": "results",
         "title": "What the data show",
         "bullets": [{"text": "Recall accuracy was 0.82 after sleep and 0.71 after wake.", "refs": [pid_results]},
                     {"text": "Difference significant (p = 0.003, n = 48).", "refs": [pid_results]},
                     {"text": "Direction consistent across 8 weeks.", "refs": [pid_results]}],
         "visual": {"kind": "figure", "source": "Fig. 1", "caption": "Fig. 1: Recall accuracy (mean proportion correct) after sleep and wake conditions.",
                    "image": image_path},
         "notes": "Lead with the effect size; do not say the study proves consolidation.",
         "change_reason": "results retitled, bullets tightened, reported figure added", "source_refs": [pid_results, "Fig. 1"],
         "numbers": ["0.82", "0.71", "0.003", "48"], "time_min": 1.6},
        {"op": "insert", "role": "limitations", "title": "Limitations and what we do not claim",
         "bullets": [{"text": "Small single-site sample.", "refs": [pid_lim]},
                     {"text": "8 weeks may not reflect long-term retention.", "refs": [pid_lim]},
                     {"text": "Sleep architecture was not measured.", "refs": [pid_lim]},
                     {"text": "Findings are associational, not causal.", "refs": [pid_concl]}],
         "notes": "Funding reviewers expect explicit scope limits; say them plainly.",
         "change_reason": "new slide added for the funding-review audience", "source_refs": [pid_lim, pid_concl],
         "time_min": 1.2},
        {"source_slide": 5, "op": "replace", "role": "conclusion",
         "title": "Next step: measure sleep architecture in a multi-site sample",
         "bullets": [{"text": "Sleep was associated with higher recall in this sample.", "refs": [pid_concl]},
                     {"text": "Larger multi-site studies are needed before causal claims.", "refs": [pid_concl]}],
         "notes": "Close on the next experiment and the ask.",
         "change_reason": "conclusion rewritten as a funding-relevant next step", "source_refs": [pid_concl],
         "time_min": 1.0},
    ]
    plan = {"meta": {"case_id": "SYN-EDIT-001", "mode": "edit", "target_slide_count": 6,
                     "audience": "funding reviewers", "duration_min": 6, "language": "en",
                     "template": str(template), "base_deck": str(deck),
                     "globals": {"page_numbers": True}}, "slides": slides}
    write_json(work / "slide_plan.json", plan)
    return {"input": inp, "work": work, "out": out, "template": template, "base": deck,
            "deck": out / "presentation.pptx", "pdf": out / "presentation.pdf", "root": root, "slides": slides}


def run_pipeline(ctx):
    w, o = ctx["work"], ctx["out"]
    plan = ctx["work"] / "slide_plan.json"
    r = run("validate.py", "--work", w, "--out", o, "--stage", "plan", expect=(0, 2))
    if r.returncode != 0:
        print("plan validation failed:", r.stdout[-1500:])
    run("build_deck.py", "--work", w, "--out", o)
    run("export_pdf.py", "--work", w, "--out", o)
    run("finalize.py", "--work", w, "--out", o, expect=(0, 2))
    run("validate.py", "--work", w, "--out", o, "--stage", "output", expect=(0, 2))
    return plan


def slide_texts(deck_path):
    from pptx import Presentation
    prs = Presentation(str(deck_path))
    out = []
    for s in prs.slides:
        title = ""
        if s.shapes.title is not None:
            title = s.shapes.title.text_frame.text.strip()
        texts = []
        for sh in s.shapes:
            if getattr(sh, "has_text_frame", False):
                texts.append(sh.text_frame.text)
        notes = ""
        try:
            if s.has_notes_slide:
                notes = s.notes_slide.notes_text_frame.text
        except Exception:
            pass
        out.append({"title": title, "text": "\n".join(texts), "notes": notes,
                    "layout": s.slide_layout.name, "pictures": sum(1 for sh in s.shapes if sh.shape_type == 13),
                    "tables": sum(1 for sh in s.shapes if getattr(sh, "has_table", False))})
    return out


def main() -> int:
    ap = argparse.ArgumentParser()
    ap.add_argument("--work", default="work")
    args = ap.parse_args()
    work = Path(args.work).resolve()
    base = work / "_selfcheck"
    if base.exists():
        shutil.rmtree(base)
    base.mkdir(parents=True, exist_ok=True)
    try:
        import pptx  # noqa: F401
    except Exception as exc:
        print("RESULT: FAIL (python-pptx missing: %s)" % exc)
        return 2

    # ============================ generate mode
    gen = setup_gen(base, base / "gen" / "input" / "artifacts" / "figure1.png")
    # material files are recreated by build_materials: get real paths
    gen["image"] = gen["input"] / "artifacts" / "figure1.png"
    # plan image path may point at the first (deleted) root; patch it to the actual artifact path
    plan = read_json(gen["work"] / "slide_plan.json")
    for s in plan["slides"]:
        v = s.get("visual") or {}
        if v.get("image") and not Path(str(v["image"])).exists():
            v["image"] = str(gen["image"])
    write_json(gen["work"] / "slide_plan.json", plan)
    run_pipeline(gen)
    wo = read_json(gen["work"] / "workorder.json", {})
    check(wo.get("mode") == "generate", "gen: mode parsed as generate", wo.get("mode"))
    check(wo.get("target_slide_count") == 8, "gen: slide count parsed from workorder", wo.get("target_slide_count"))
    check(wo.get("duration_min") == 10, "gen: duration parsed", wo.get("duration_min"))

    check(gen["deck"].exists(), "gen: presentation.pptx built")
    check(gen["pdf"].exists() and gen["pdf"].read_bytes()[:4] == b"%PDF", "gen: presentation.pdf is a valid PDF")
    texts = slide_texts(gen["deck"])
    check(len(texts) == 8, "gen: deck has exactly 8 slides", len(texts))
    check(texts[0]["title"].startswith("Sleep and Memory"), "gen: title slide title", texts[0]["title"])
    check(all(t["notes"] for t in texts[1:]), "gen: speaker notes on content slides")
    check(any(t["pictures"] >= 1 for t in texts), "gen: real figure image inserted")
    tmpl_model = read_json(gen["work"] / "template_model.json", {})
    layout_names = {l["name"] for l in tmpl_model.get("layouts", [])}
    check(all(t["layout"] in layout_names for t in texts), "gen: all slides use template layouts",
          [t["layout"] for t in texts])
    check(any("removed 1 pre-existing" in w for w in read_json(gen["work"] / "build_report.json", {}).get("warnings", [])),
          "gen: template sample slide removed")
    result = read_json(gen["out"] / "result.json", {})
    for k in ["case_id", "status", "editable_source", "export_artifact", "content_map", "compliance_checks",
              "exceptions", "slide_plan", "time_plan", "change_log"]:
        check(k in result, f"gen: result has contract field {k}")
    check(result.get("case_id") == "SYN-GEN-001", "gen: result.case_id preserved", result.get("case_id"))
    check(result.get("status") in ("ok", "partial"), "gen: result.status honest", result.get("status"))
    check(bool(result.get("content_map")) and len(result["content_map"]) == 8, "gen: content_map covers all slides")
    check(all(cm.get("source_refs") for cm in result["content_map"][1:]), "gen: source refs on content slides")
    check((gen["out"] / "change_log.md").exists() and len((gen["out"] / "change_log.md").read_text()) > 100,
          "gen: change log written")
    check((gen["out"] / "presentation_plan.md").exists(), "gen: presentation plan markdown written")
    ex_codes = {e["code"] for e in result.get("exceptions", [])}
    export_method = read_json(gen["work"] / "export_report.json", {}).get("method")
    if export_method == "fallback_text_pdf":
        check("PDF_TEXT_FALLBACK" in ex_codes and result.get("status") == "partial",
              "gen: fallback PDF documented and status partial")
    check(read_json(gen["out"] / "time_plan.json", {}).get("total_allocated_min") == 10.0,
          "gen: time plan sums to the budget")

    # ============================ edit mode
    edit = setup_edit(base, base / "edit" / "input" / "artifacts" / "figure1.png")
    edit["image"] = edit["input"] / "artifacts" / "figure1.png"
    plan = read_json(edit["work"] / "slide_plan.json")
    for s in plan["slides"]:
        v = s.get("visual") or {}
        if v.get("image") and not Path(str(v["image"])).exists():
            v["image"] = str(edit["image"])
    write_json(edit["work"] / "slide_plan.json", plan)
    run_pipeline(edit)
    wo_e = read_json(edit["work"] / "workorder.json", {})
    check(wo_e.get("mode") == "edit", "edit: mode parsed as edit", wo_e.get("mode"))
    check(wo_e.get("base_deck_relpath") == "artifacts/starting-deck.pptx", "edit: starting deck discovered",
          wo_e.get("base_deck_relpath"))
    check(edit["deck"].exists(), "edit: presentation.pptx built")
    texts_e = slide_texts(edit["deck"])
    base_model = read_json(edit["work"] / "base_deck_model.json", {})
    base_titles = []
    for s in base_model.get("slides", []):
        t = ""
        for sh in s["shapes"]:
            if sh.get("ph_type") in ("TITLE", "CENTER_TITLE"):
                t = sh.get("text", "").strip()
        base_titles.append(t)
    check(len(texts_e) == 6, "edit: deck has exactly 6 slides", len(texts_e))
    check(texts_e[0]["title"] == base_titles[0], "edit: kept title slide unchanged",
          f"{texts_e[0]['title']!r} vs {base_titles[0]!r}")
    check(texts_e[1]["title"] == "Why memory consolidation matters to reviewers", "edit: background replaced",
          texts_e[1]["title"])
    check(texts_e[2]["title"] == "Methods in one slide", "edit: methods slide replaced using base slide 3",
          texts_e[2]["title"])
    check(texts_e[3]["title"] == "What the data show", "edit: results replaced", texts_e[3]["title"])
    check(texts_e[3]["pictures"] >= 1, "edit: figure added to results slide")
    check(texts_e[4]["title"] == "Limitations and what we do not claim", "edit: new limitations slide inserted",
          texts_e[4]["title"])
    check(texts_e[5]["title"].startswith("Next step"), "edit: conclusion replaced", texts_e[5]["title"])
    check(all(t["notes"] for t in texts_e), "edit: every slide has notes")
    check(all(t["layout"] in {l["name"] for l in base_model.get("layouts", [])} for t in texts_e),
          "edit: slides keep base deck layouts", [t["layout"] for t in texts_e])
    check(read_json(edit["work"] / "build_report.json", {}).get("dropped_base_slides") == [6],
          "edit: references slide dropped", read_json(edit["work"] / "build_report.json", {}).get("dropped_base_slides"))
    cl = read_json(edit["out"] / "change_log.json", {})
    ops = [e["op"] for e in cl.get("entries", [])]
    check(ops == ["keep", "replace", "replace", "replace", "insert", "replace"],
          "edit: change log records per-slide ops", ops)
    res_e = read_json(edit["out"] / "result.json", {})
    check(res_e.get("status") in ("ok", "partial"), "edit: result status honest", res_e.get("status"))
    check(any(e["code"] == "PDF_TEXT_FALLBACK" for e in res_e.get("exceptions", [])) or
          res_e.get("status") == "ok", "edit: export degradation handled")
    check((edit["out"] / "change_log.md").exists(), "edit: change log markdown written")

    # ============================ negative tests
    def neg(name, mutate, expect_ids):
        nroot = base / f"neg_{name}"
        if nroot.exists():
            shutil.rmtree(nroot)
        shutil.copytree(gen["work"], nroot / "work")
        p = read_json(nroot / "work" / "slide_plan.json")
        mutate(p)
        write_json(nroot / "work" / "slide_plan.json", p)
        r = run("validate.py", "--work", nroot / "work", "--out", nroot / "out", "--stage", "plan", expect=2)
        rep = read_json(nroot / "work" / "plan_validation.json", {})
        fails = [c["id"] for c in rep.get("checks", []) if c["status"] == "fail"]
        check(r.returncode == 2 and any(f in fails for f in expect_ids),
              f"neg: {name} rejected", f"rc={r.returncode} fails={fails}")

    def mut_number(p):
        p["slides"][4]["bullets"].append({"text": "Recall reached 0.97 after sleep.", "refs": [p["slides"][4]["source_refs"][0]]})

    def mut_ref(p):
        p["slides"][1]["source_refs"] = []
        for b in p["slides"][1].get("bullets", []):
            if isinstance(b, dict):
                b["refs"] = []

    def mut_count(p):
        p["slides"].pop()

    def mut_quote(p):
        p["slides"][1]["quotes"] = ["The authors proved that sleep fully restores memory in every participant."]

    def mut_notes(p):
        p["slides"][2]["notes"] = ""

    neg("invented_number", mut_number, ["P11_numbers"])
    neg("missing_refs", mut_ref, ["P10_evidence_refs"])
    neg("wrong_count", mut_count, ["P03_slide_count"])
    neg("fabricated_quote", mut_quote, ["P10_evidence_refs"])
    neg("missing_notes", mut_notes, ["P05_notes"])

    passed = sum(1 for r in RESULTS if r["ok"])
    total = len(RESULTS)
    write_json(base / "selfcheck_report.json", {"passed": passed, "total": total, "checks": RESULTS})
    print(f"\nRESULT: {'PASS' if passed == total else 'FAIL'} ({passed}/{total} checks)")
    if passed != total:
        print("Failed checks:", [r["name"] for r in RESULTS if not r["ok"]])
    return 0 if passed == total else 2


if __name__ == "__main__":
    raise SystemExit(main())
