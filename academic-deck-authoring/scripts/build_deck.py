#!/usr/bin/env python3
"""Build /app/output/presentation.pptx from work/slide_plan.json.

Generate mode: creates slides on layouts of the supplied template (master/theme preserved).
Edit mode: reuses the starting deck; kept slides are untouched, replaced slides keep their
layout and non-text shapes, new slides use the matching template layout; deleted slides are
removed and the final order follows the plan.

Requires python-pptx (python3 -m pip install python-pptx if missing).
"""
from __future__ import annotations

import argparse
import copy
import json
import re
import sys

sys.dont_write_bytecode = True
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
from common import read_json, sha256_file, short, write_json  # noqa: E402

try:
    from pptx import Presentation  # type: ignore
    from pptx.util import Inches, Pt  # type: ignore
    from pptx.enum.shapes import PP_PLACEHOLDER  # type: ignore
    from pptx.dml.color import RGBColor  # type: ignore
    PPTX_OK = True
except Exception as exc:  # pragma: no cover
    PPTX_OK = False
    PPTX_IMPORT_ERROR = str(exc)

TITLE_TYPES = {"TITLE", "CENTER_TITLE"}
SUBTITLE_TYPES = {"SUBTITLE"}
BODY_TYPES = {"BODY", "OBJECT", "VERTICAL_BODY", "VERTICAL_OBJECT"}
SKIP_TYPES = {"DATE", "FOOTER", "SLIDE_NUMBER", "HEADER", "PICTURE", "CHART", "TABLE", "MEDIA_CLIP"}


def ph_type(ph):
    try:
        return str(ph.placeholder_format.type).split(".")[-1].split(" ")[0]
    except Exception:
        return ""


def layout_names(prs):
    return [l.name for l in prs.slide_layouts]


def pick_layout(prs, entry, role):
    layouts = list(prs.slide_layouts)
    desired = entry.get("layout")
    if isinstance(desired, int) and 0 <= desired < len(layouts):
        return layouts[desired]
    if isinstance(desired, str) and desired.strip():
        d = desired.strip().lower()
        for l in layouts:
            if l.name.lower() == d:
                return l
        for l in layouts:
            if d in l.name.lower():
                return l
        m = re.match(r"^\d+$", d)
        if m and int(d) < len(layouts):
            return layouts[int(d)]
    role = (role or "").lower()

    def sig(l):
        types = [ph_type(p) for p in l.placeholders]
        return types

    def has(types, names):
        return any(t in names for t in types)

    cands = layouts
    if role in ("title",):
        ranked = [l for l in layouts if has(sig(l), TITLE_TYPES) and has(sig(l), SUBTITLE_TYPES)]
        if not ranked:
            ranked = [l for l in layouts if has(sig(l), TITLE_TYPES)]
        ranked.sort(key=lambda l: (0 if "title slide" in l.name.lower() else 1))
        if ranked:
            return ranked[0]
    if role in ("section", "outline", "acknowledgements", "thankyou"):
        ranked = [l for l in layouts if has(sig(l), TITLE_TYPES) and not has(sig(l), BODY_TYPES) and not has(sig(l), SUBTITLE_TYPES)]
        ranked.sort(key=lambda l: (0 if "section" in l.name.lower() else 1))
        if ranked:
            return ranked[0]
    # content-like roles: title + body placeholder
    ranked = [l for l in layouts if has(sig(l), TITLE_TYPES) and has(sig(l), BODY_TYPES)]
    def score(l):
        name = l.name.lower()
        n = len(sig(l))
        s = 10
        if "title and content" in name:
            s = 0
        elif "two content" in name or "comparison" in name:
            s = 1
        elif "content" in name:
            s = 2
        elif "blank" in name:
            s = 50
        return (s, abs(n - 2))
    ranked.sort(key=score)
    if ranked:
        return ranked[0]
    if layouts:
        return layouts[1] if len(layouts) > 1 else layouts[0]
    raise RuntimeError("template has no slide layout")


def find_title(slide):
    for sh in slide.shapes:
        if sh.is_placeholder and ph_type(sh) in TITLE_TYPES:
            return sh
    return slide.shapes.title


def find_subtitle(slide):
    for sh in slide.shapes:
        if sh.is_placeholder and ph_type(sh) in SUBTITLE_TYPES:
            return sh
    return None


def find_body(slide, skip=()):
    best = None
    for ph in slide.placeholders:
        t = ph_type(ph)
        if t in TITLE_TYPES or t in SUBTITLE_TYPES or t in SKIP_TYPES:
            continue
        if ph.placeholder_format.idx in skip:
            continue
        if not getattr(ph, "has_text_frame", False):
            continue
        if t in BODY_TYPES:
            return ph
        if best is None:
            best = ph
    return best


def set_text_shape(shape, text):
    if shape is None:
        return False
    try:
        tf = shape.text_frame
    except Exception:
        return False
    tf.text = "" if text is None else str(text)
    return True


def set_bullets(tf, bullets, default_level=0):
    """Replace the text frame content with bullet paragraphs. Accepts str or dict items."""
    tf.clear()
    first = True
    for item in bullets:
        if isinstance(item, dict):
            text = str(item.get("text", ""))
            level = int(item.get("level", default_level) or 0)
            bold = bool(item.get("bold", False))
        else:
            text, level, bold = str(item), default_level, False
        text = text.strip()
        if not text:
            continue
        p = tf.paragraphs[0] if first else tf.add_paragraph()
        first = False
        p.text = text
        try:
            p.level = max(0, min(level, 8))
        except Exception:
            pass
        if bold:
            for r in p.runs:
                r.font.bold = True


def add_bullets_textbox(slide, bullets, left, top, width, height, font_pt=18):
    tb = slide.shapes.add_textbox(left, top, width, height)
    tf = tb.text_frame
    tf.word_wrap = True
    set_bullets(tf, bullets)
    for p in tf.paragraphs:
        for r in p.runs:
            r.font.size = Pt(font_pt)
    return tb


def set_notes(slide, text):
    if text is None:
        return False
    try:
        slide.notes_slide.notes_text_frame.text = str(text)
        return True
    except Exception:
        return False


def add_page_number(slide, number, slide_w, slide_h):
    for ph in slide.placeholders:
        if ph_type(ph) == "SLIDE_NUMBER":
            try:
                ph.text_frame.text = str(number)
                return "placeholder"
            except Exception:
                pass
    # avoid duplicating an existing small textbox in the bottom-right corner with the same text
    for sh in slide.shapes:
        if not sh.is_placeholder and getattr(sh, "has_text_frame", False) and sh.text_frame.text.strip() == str(number):
            if sh.top is not None and sh.top > slide_h * 0.8:
                return "existing"
    tb = slide.shapes.add_textbox(slide_w - Inches(0.9), slide_h - Inches(0.42), Inches(0.55), Inches(0.28))
    tf = tb.text_frame
    tf.text = str(number)
    for p in tf.paragraphs:
        for r in p.runs:
            r.font.size = Pt(10)
            r.font.color.rgb = RGBColor(0x80, 0x80, 0x80)
    return "textbox"


def add_footer(slide, text, slide_w, slide_h):
    if not text:
        return
    tb = slide.shapes.add_textbox(Inches(0.5), slide_h - Inches(0.42), slide_w - Inches(1.7), Inches(0.28))
    tf = tb.text_frame
    tf.text = str(text)
    for p in tf.paragraphs:
        for r in p.runs:
            r.font.size = Pt(10)
            r.font.color.rgb = RGBColor(0x80, 0x80, 0x80)


def rect_of(shape, slide_w, slide_h):
    try:
        l, t, w, h = int(shape.left), int(shape.top), int(shape.width), int(shape.height)
        if w > 0 and h > 0:
            return l, t, w, h
    except Exception:
        pass
    return int(Inches(0.6)), int(Inches(1.45)), int(slide_w - Inches(1.2)), int(slide_h - Inches(2.1))


def add_caption(slide, text, left, top, width, font_pt=11):
    if not text:
        return
    tb = slide.shapes.add_textbox(left, top, width, Inches(0.5))
    tf = tb.text_frame
    tf.word_wrap = True
    tf.text = str(text)
    for p in tf.paragraphs:
        for r in p.runs:
            r.font.size = Pt(font_pt)
            r.font.color.rgb = RGBColor(0x40, 0x40, 0x40)


def add_image_fit(slide, image_path, left, top, width, height):
    pic = slide.shapes.add_picture(str(image_path), int(left), int(top), width=int(width))
    native_w = max(1, int(pic.width))
    native_h = max(1, int(pic.height))
    scale = min(width / native_w, height / native_h)
    new_w = int(native_w * scale)
    new_h = int(native_h * scale)
    pic.width = new_w
    pic.height = new_h
    pic.left = int(left + (width - new_w) / 2)
    pic.top = int(top + (height - new_h) / 2)
    return pic


def add_table(slide, rows, left, top, width, height):
    nrows = len(rows)
    ncols = max(len(r) for r in rows)
    shape = slide.shapes.add_table(nrows, ncols, int(left), int(top), int(width), int(height))
    table = shape.table
    for ri, row in enumerate(rows):
        for ci in range(ncols):
            cell = table.cell(ri, ci)
            cell.text = str(row[ci]) if ci < len(row) else ""
            for p in cell.text_frame.paragraphs:
                for r in p.runs:
                    r.font.size = Pt(11)
                    if ri == 0:
                        r.font.bold = True
    return shape


def apply_content(slide, entry, slide_w, slide_h, role, has_bullets_key=True, is_new=False, warnings=None, slide_index=1):
    """Apply title/subtitle/bullets/visual/notes to one slide. Returns info dict."""
    warnings = warnings if warnings is not None else []
    info = {"title_set": False, "bullets_set": False, "visual": None, "notes_set": False}
    title_text = entry.get("title")
    subtitle_text = entry.get("subtitle")
    bullets = entry.get("bullets")
    if title_text is not None and str(title_text).strip() != "":
        title_shape = find_title(slide)
        used_textbox = False
        if title_shape is not None and getattr(title_shape, "has_text_frame", False):
            set_text_shape(title_shape, title_text)
            info["title_set"] = "placeholder"
        else:
            tb = slide.shapes.add_textbox(Inches(0.6), Inches(0.4), slide_w - Inches(1.2), Inches(0.9))
            tb.text_frame.word_wrap = True
            tb.text_frame.text = str(title_text)
            for p in tb.text_frame.paragraphs:
                for r in p.runs:
                    r.font.size = Pt(28)
                    r.font.bold = True
            info["title_set"] = "textbox"
            used_textbox = True
        if subtitle_text is not None and str(subtitle_text).strip() != "":
            sub = find_subtitle(slide)
            if sub is not None:
                set_text_shape(sub, subtitle_text)
            else:
                tb = slide.shapes.add_textbox(Inches(0.8), Inches(1.35), slide_w - Inches(1.6), Inches(0.8))
                tb.text_frame.word_wrap = True
                tb.text_frame.text = str(subtitle_text)
                for p in tb.text_frame.paragraphs:
                    for r in p.runs:
                        r.font.size = Pt(20)
    elif subtitle_text is not None and str(subtitle_text).strip() != "":
        sub = find_subtitle(slide)
        if sub is not None:
            set_text_shape(sub, subtitle_text)

    # body / bullets
    body = find_body(slide)
    if bullets is not None and (has_bullets_key or is_new):
        if body is not None:
            set_bullets(body.text_frame, bullets)
            info["bullets_set"] = "placeholder"
        else:
            rect = (Inches(0.6), Inches(1.5), slide_w - Inches(1.2), slide_h - Inches(2.2))
            add_bullets_textbox(slide, bullets, *rect)
            info["bullets_set"] = "textbox"

    # visual
    visual = entry.get("visual") or {}
    kind = str(visual.get("kind", "none")).lower() if isinstance(visual, dict) else "none"
    if kind and kind != "none":
        content_shape = body if body is not None else None
        l, t, w, h = rect_of(content_shape, slide_w, slide_h) if content_shape is not None else (
            int(Inches(0.6)), int(Inches(1.5)), int(slide_w - Inches(1.2)), int(slide_h - Inches(2.2)))
        has_bullets = bool(bullets) and body is not None
        caption_text = visual.get("caption") or ""
        image_path = visual.get("image")
        rows = visual.get("rows")
        placed = None
        if kind in ("figure", "image", "table") and image_path and Path(str(image_path)).exists():
            if has_bullets:
                # shrink the body placeholder to the left half, put the image on the right
                try:
                    body.width = int(w * 0.52)
                except Exception:
                    pass
                img_rect = (l + int(w * 0.55), t, int(w * 0.45), int(h * 0.9))
            else:
                img_rect = (l, t, w, int(h * 0.86) if caption_text else h)
            try:
                add_image_fit(slide, str(image_path), *img_rect)
                placed = "image"
            except Exception as exc:
                warnings.append(f"slide {slide_index}: image insert failed ({str(exc)[:100]}); caption kept")
                if caption_text:
                    add_caption(slide, caption_text, l, t + h - Inches(0.55), w)
                placed = "caption"
        elif kind == "table" and isinstance(rows, list) and rows:
            tbl_h = min(int(h * 0.78), int(Inches(0.32) * (len(rows) + 1)))
            if has_bullets:
                add_caption(slide, caption_text, l, t + h - Inches(0.5), w) if caption_text else None
                warnings.append(f"slide {slide_index}: table rows + bullets both present; table not placed to avoid overlap")
                placed = "caption"
            else:
                try:
                    add_table(slide, rows, l, t, w, tbl_h)
                    placed = "table"
                    if caption_text:
                        add_caption(slide, caption_text, l, t + tbl_h + int(Inches(0.08)), w)
                except Exception as exc:
                    warnings.append(f"slide {slide_index}: table insert failed ({str(exc)[:100]})")
                    placed = "caption"
        else:
            # no real image/data: never invent a chart or a placeholder picture; keep a source caption
            if caption_text:
                add_caption(slide, caption_text, l, t + h - Inches(0.55), w)
            warnings.append(
                f"slide {slide_index}: visual '{kind}' has no usable image/table rows; placed caption only "
                "(exception FIGURE_OR_TABLE_ASSET_UNAVAILABLE)")
            placed = "caption"
        info["visual"] = placed
        if placed == "caption":
            info["visual_degraded"] = True

    # notes
    if entry.get("notes") is not None:
        info["notes_set"] = set_notes(slide, entry["notes"])
    return info


def drop_slide(prs, sldId):
    rId = sldId.rId
    prs.slides._sldIdLst.remove(sldId)
    try:
        prs.part.drop_rel(rId)
    except Exception:
        pass


def remove_all_slides(prs):
    for sldId in list(prs.slides._sldIdLst):
        drop_slide(prs, sldId)


def main() -> int:
    ap = argparse.ArgumentParser()
    ap.add_argument("--work", default="/app/work")
    ap.add_argument("--out", default="/app/output")
    ap.add_argument("--deck", default=None)
    args = ap.parse_args()
    if not PPTX_OK:
        print(json.dumps({"error": "E_PPTX_LIBRARY_MISSING", "detail": PPTX_IMPORT_ERROR,
                          "fix": "python3 -m pip install --quiet python-pptx"}, ensure_ascii=False), file=sys.stderr)
        return 3

    work = Path(args.work)
    out = Path(args.out)
    out.mkdir(parents=True, exist_ok=True)
    wo = read_json(work / "workorder.json", {}) or {}
    plan = read_json(work / "slide_plan.json")
    if not isinstance(plan, dict) or not isinstance(plan.get("slides"), list) or not plan["slides"]:
        print("ERROR: work/slide_plan.json missing or has no slides list.", file=sys.stderr)
        return 2
    meta = dict(plan.get("meta") or {})
    mode = str(meta.get("mode") or wo.get("mode") or "generate").lower()
    if mode not in ("generate", "edit"):
        mode = "generate"
    template = meta.get("template") or wo.get("template_path")
    base_deck = meta.get("base_deck") or wo.get("base_deck_path")
    inherit_template = meta.get("inherit_template")
    if inherit_template is None:
        inherit_template = wo.get("inherit_template", True)
    keep_template_slides = meta.get("keep_template_slides")
    if keep_template_slides is None:
        keep_template_slides = wo.get("keep_template_slides", False)
    globs = meta.get("globals") or {}
    footer_text = meta.get("footer_text") or globs.get("footer_text") or wo.get("footer_text") or ""
    add_page_numbers = globs.get("page_numbers", True)
    warnings = []
    slides_plan = [s for s in plan["slides"] if isinstance(s, dict) and str(s.get("op", "")).lower() != "delete"]
    plan_target = meta.get("target_slide_count") or wo.get("target_slide_count")
    deck_path = Path(args.deck) if args.deck else out / "presentation.pptx"

    ops = []
    layouts_used = []
    dropped = []

    if mode == "generate":
        if template and Path(str(template)).exists() and Path(str(template)).suffix.lower() == ".pptx":
            prs = Presentation(str(template))
            if not keep_template_slides and len(prs.slides) > 0:
                removed = len(prs.slides)
                remove_all_slides(prs)
                warnings.append(f"removed {removed} pre-existing slide(s) from the template (keep_template_slides=false)")
        else:
            if template:
                warnings.append(f"template not found or not a .pptx: {template}; using python-pptx default template")
            prs = Presentation()
        slide_w, slide_h = int(prs.slide_width), int(prs.slide_height)
        for i, entry in enumerate(slides_plan, start=1):
            role = entry.get("role", "content")
            layout = pick_layout(prs, entry, role)
            slide = prs.slides.add_slide(layout)
            layouts_used.append(layout.name)
            info = apply_content(slide, entry, slide_w, slide_h, role, has_bullets_key=("bullets" in entry),
                                 is_new=True, warnings=warnings, slide_index=i)
            ops.append({"final_index": i, "op": "new", "source_slide": None, "role": role,
                        "title": entry.get("title", ""), "layout": layout.name,
                        "bullets": len(entry.get("bullets") or []),
                        "has_notes": bool(entry.get("notes")), "visual": info.get("visual"),
                        "visual_degraded": bool(info.get("visual_degraded"))})
    else:
        if not base_deck or not Path(str(base_deck)).exists():
            print(json.dumps({"error": "E_BASE_DECK_MISSING", "base_deck": base_deck,
                              "hint": "edit mode needs the starting-deck PPTX; switch mode to generate and use the template"},
                             ensure_ascii=False), file=sys.stderr)
            return 2
        prs = Presentation(str(base_deck))
        slide_w, slide_h = int(prs.slide_width), int(prs.slide_height)
        base_ids = list(prs.slides._sldIdLst)
        base_n = len(base_ids)
        final_ids = []
        meta_final = []
        used_base = set()
        for entry in slides_plan:
            src = entry.get("source_slide")
            if src is None:
                src = entry.get("base_slide")
            if src is not None:
                try:
                    src_idx = int(src)
                except Exception:
                    src_idx = None
                if src_idx is None or not (1 <= src_idx <= base_n):
                    print(json.dumps({"error": "E_BAD_SOURCE_SLIDE", "source_slide": src, "base_slides": base_n},
                                     ensure_ascii=False), file=sys.stderr)
                    return 2
                if src_idx in used_base:
                    print(json.dumps({"error": "E_DUPLICATE_SOURCE_SLIDE", "source_slide": src_idx},
                                     ensure_ascii=False), file=sys.stderr)
                    return 2
                used_base.add(src_idx)
                final_ids.append(base_ids[src_idx - 1])
                meta_final.append({"source_slide": src_idx, "is_new": False, "entry": entry})
            else:
                role = entry.get("role", "content")
                layout = pick_layout(prs, entry, role)
                prs.slides.add_slide(layout)
                sldId = prs.slides._sldIdLst[-1]
                layouts_used.append(layout.name)
                final_ids.append(sldId)
                meta_final.append({"source_slide": None, "is_new": True, "entry": entry})
        # drop unreferenced base slides
        for idx, sldId in enumerate(base_ids, start=1):
            if idx not in used_base:
                dropped.append(idx)
                drop_slide(prs, sldId)
        # reorder final ids
        lst = prs.slides._sldIdLst
        for child in list(lst):
            lst.remove(child)
        for sldId in final_ids:
            lst.append(sldId)
        # apply content in final order
        for i, (sldId, m) in enumerate(zip(final_ids, meta_final), start=1):
            slide = prs.slides[i - 1]
            entry = m["entry"]
            role = entry.get("role", "content")
            if m["is_new"]:
                info = apply_content(slide, entry, slide_w, slide_h, role, has_bullets_key=("bullets" in entry),
                                     is_new=True, warnings=warnings, slide_index=i)
                op = entry.get("op") or "new"
                ops.append({"final_index": i, "op": "insert" if op in ("insert", "new") else op,
                            "source_slide": None, "role": role, "title": entry.get("title", ""),
                            "layout": slide.slide_layout.name, "bullets": len(entry.get("bullets") or []),
                            "has_notes": bool(entry.get("notes")), "visual": info.get("visual"),
                            "visual_degraded": bool(info.get("visual_degraded"))})
            else:
                has_title = entry.get("title") not in (None, "")
                has_bullets = "bullets" in entry
                op = str(entry.get("op") or "").lower()
                if op not in ("keep", "replace", "edit"):
                    op = "replace" if (has_title or has_bullets) else "keep"
                if op == "keep" and not (has_title or has_bullets) and entry.get("notes") is None and not entry.get("visual"):
                    info = {"visual": None}
                    ops.append({"final_index": i, "op": "keep", "source_slide": m["source_slide"], "role": role,
                                "title": _slide_title(slide), "layout": slide.slide_layout.name,
                                "bullets": None, "has_notes": bool(_slide_notes(slide)), "visual": None})
                else:
                    info = apply_content(slide, entry, slide_w, slide_h, role, has_bullets_key=has_bullets,
                                         is_new=False, warnings=warnings, slide_index=i)
                    ops.append({"final_index": i, "op": op, "source_slide": m["source_slide"], "role": role,
                                "title": entry.get("title") or _slide_title(slide),
                                "layout": slide.slide_layout.name,
                                "bullets": len(entry.get("bullets") or []),
                                "has_notes": bool(entry.get("notes") or _slide_notes(slide)),
                                "visual": info.get("visual"), "visual_degraded": bool(info.get("visual_degraded"))})

    # page numbers and footer on final slides
    for i, slide in enumerate(prs.slides, start=1):
        if add_page_numbers:
            add_page_number(slide, i, slide_w, slide_h)
        if footer_text:
            add_footer(slide, footer_text, slide_w, slide_h)

    n_final = len(prs.slides)
    if plan_target is not None and int(plan_target) != n_final:
        warnings.append(f"built {n_final} slides but workorder target is {plan_target}; adjust slide_plan.json")
    deck_path.parent.mkdir(parents=True, exist_ok=True)
    prs.save(str(deck_path))

    report = {
        "mode": mode,
        "deck": str(deck_path),
        "sha256": sha256_file(deck_path),
        "slide_count": n_final,
        "target_slide_count": plan_target,
        "template": str(template) if template else None,
        "base_deck": str(base_deck) if base_deck else None,
        "layout_names": layout_names(prs),
        "layouts_used": layouts_used,
        "dropped_base_slides": dropped,
        "ops": ops,
        "warnings": warnings,
        "python_pptx": PPTX_OK,
    }
    write_json(work / "build_report.json", report)
    # final slide content dump (from the plan, in final order) for content map assembly
    final_plan = []
    for i, s in enumerate(slides_plan, start=1):
        final_plan.append({
            "n": i, "role": s.get("role"), "title": s.get("title"), "subtitle": s.get("subtitle"),
            "bullets": s.get("bullets") or [], "notes": s.get("notes"),
            "visual": s.get("visual"), "source_refs": s.get("source_refs") or [],
            "numbers": s.get("numbers") or [], "time_min": s.get("time_min"),
            "op": s.get("op") or ("keep" if mode == "edit" and s.get("source_slide") else "new"),
            "source_slide": s.get("source_slide"), "change_reason": s.get("change_reason"),
        })
    write_json(work / "deck_plan_final.json", {"mode": mode, "slides": final_plan})
    print(json.dumps({
        "deck": str(deck_path), "mode": mode, "slides": n_final, "target": plan_target,
        "layouts_used": layouts_used, "dropped_base_slides": dropped,
        "warnings": warnings, "sha256": report["sha256"][:16],
    }, ensure_ascii=False, indent=2))
    return 0


def _slide_title(slide):
    try:
        t = find_title(slide)
        if t is not None and getattr(t, "has_text_frame", False):
            return t.text_frame.text.strip()
    except Exception:
        pass
    return ""


def _slide_notes(slide):
    try:
        if slide.has_notes_slide:
            return slide.notes_slide.notes_text_frame.text
    except Exception:
        pass
    return ""


if __name__ == "__main__":
    raise SystemExit(main())
