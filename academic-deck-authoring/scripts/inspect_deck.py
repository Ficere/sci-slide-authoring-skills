#!/usr/bin/env python3
"""Inspect the template PPTX and (in edit mode) the starting deck.

Writes <work>/template_model.json and <work>/base_deck_model.json with slide size,
layouts + placeholders, theme fonts, per-slide text/placeholder/notes inventory.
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
from common import read_json, write_json  # noqa: E402


def ph_type_name(ph):
    try:
        t = ph.placeholder_format.type
        return str(t).split(".")[-1].split(" ")[0] if t is not None else ""
    except Exception:
        return ""


def theme_fonts(path):
    out = {}
    try:
        with zipfile.ZipFile(path) as z:
            for name in z.namelist():
                if re.match(r"ppt/theme/theme\d+\.xml$", name) and "theme_fonts" not in out:
                    xml = z.read(name).decode("utf-8", errors="replace")
                    mj = re.search(r'<a:majorFont>.*?<a:latin typeface="([^"]*)"', xml, re.S)
                    mn = re.search(r'<a:minorFont>.*?<a:latin typeface="([^"]*)"', xml, re.S)
                    out["theme_fonts"] = {"major": mj.group(1) if mj else None,
                                          "minor": mn.group(1) if mn else None}
                    out["theme_file"] = name
                if re.match(r"ppt/theme/theme\d+\.xml$", name) and "theme_colors" not in out:
                    xml = z.read(name).decode("utf-8", errors="replace")
                    cs = re.search(r"<a:clrScheme.*?</a:clrScheme>", xml, re.S)
                    if cs:
                        colors = {}
                        for cm in re.finditer(r'<a:(\w+)>\s*<a:(?:srgbClr val="([0-9A-Fa-f]{6})"|sysClr[^>]*lastClr="([0-9A-Fa-f]{6})")', cs.group(0)):
                            colors[cm.group(1)] = cm.group(2) or cm.group(3)
                        out["theme_colors"] = colors
    except Exception:
        pass
    return out


def inspect_pptx(path):
    model = {"path": str(path), "exists": Path(path).exists(), "python_pptx": False}
    if not Path(path).exists():
        return model
    try:
        from pptx import Presentation  # type: ignore
        from pptx.util import Emu
        prs = Presentation(str(path))
        model["python_pptx"] = True
        model["slide_width_in"] = round(Emu(prs.slide_width).inches, 3)
        model["slide_height_in"] = round(Emu(prs.slide_height).inches, 3)
        model["masters"] = len(prs.slide_masters)
        layouts = []
        for i, layout in enumerate(prs.slide_layouts):
            phs = []
            for ph in layout.placeholders:
                phs.append({"idx": ph.placeholder_format.idx, "type": ph_type_name(ph), "name": ph.name,
                            "has_text_frame": bool(getattr(ph, "has_text_frame", False))})
            layouts.append({"index": i, "name": layout.name, "placeholders": phs})
        model["layouts"] = layouts
        slides = []
        for i, slide in enumerate(prs.slides, start=1):
            shapes = []
            for sh in slide.shapes:
                txt = ""
                if getattr(sh, "has_text_frame", False):
                    txt = sh.text_frame.text
                shapes.append({
                    "name": sh.name, "shape_type": str(sh.shape_type),
                    "is_placeholder": bool(getattr(sh, "is_placeholder", False)),
                    "ph_type": ph_type_name(sh) if getattr(sh, "is_placeholder", False) else "",
                    "ph_idx": (sh.placeholder_format.idx if getattr(sh, "is_placeholder", False) else None),
                    "text": txt,
                    "has_text_frame": bool(getattr(sh, "has_text_frame", False)),
                    "left": sh.left, "top": sh.top, "width": sh.width, "height": sh.height,
                })
            notes = ""
            try:
                if slide.has_notes_slide:
                    notes = slide.notes_slide.notes_text_frame.text
            except Exception:
                pass
            slides.append({"index": i, "layout": slide.slide_layout.name, "shapes": shapes, "notes": notes})
        model["slides"] = slides
    except Exception as exc:
        model["error"] = str(exc)[:300]
        # stdlib fallback: list slide XML text and layout names from the zip
        try:
            with zipfile.ZipFile(path) as z:
                names = [n for n in z.namelist() if re.match(r"ppt/slides/slide\d+\.xml$", n)]
                model["slide_count"] = len(names)
                model["layout_names"] = []
                layout_names = []
                for n in sorted(z.namelist()):
                    if re.match(r"ppt/slideLayouts/slideLayout\d+\.xml$", n):
                        xml = z.read(n).decode("utf-8", errors="replace")
                        m = re.search(r'<p:cSld name="([^"]*)"', xml)
                        if m:
                            layout_names.append(m.group(1))
                model["layout_names"] = layout_names
                model["slides"] = [{"index": i + 1, "layout": "unknown",
                                    "shapes": [{"text": " ".join(re.findall(r"<a:t>([^<]*)</a:t>", z.read(n).decode("utf-8", errors="replace")))}],
                                    "notes": ""} for i, n in enumerate(sorted(names))]
        except Exception as exc2:
            model["zip_error"] = str(exc2)[:200]
    model.update(theme_fonts(path))
    return model


def main() -> int:
    ap = argparse.ArgumentParser()
    ap.add_argument("--work", default="/app/work")
    args = ap.parse_args()
    work = Path(args.work)
    wo = read_json(work / "workorder.json", {}) or {}
    out = {}
    for key, path in (("template_model", wo.get("template_path")),
                      ("base_deck_model", wo.get("base_deck_path"))):
        if path:
            model = inspect_pptx(path)
            write_json(work / f"{key}.json", model)
            out[key] = {
                "path": path, "slides": len(model.get("slides", [])),
                "layouts": [l["name"] for l in model.get("layouts", [])] if model.get("layouts") else model.get("layout_names"),
                "python_pptx": model.get("python_pptx"), "error": model.get("error"),
                "slide_size_in": [model.get("slide_width_in"), model.get("slide_height_in")],
                "theme_fonts": model.get("theme_fonts"),
            }
        else:
            write_json(work / f"{key}.json", {"exists": False, "slides": []})
            out[key] = None
    print(json.dumps(out, ensure_ascii=False, indent=2))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
