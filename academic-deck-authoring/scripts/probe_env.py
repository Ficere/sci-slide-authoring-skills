#!/usr/bin/env python3
"""Probe the runtime: available libraries, converters and fonts.

Writes <work>/env_report.json and prints a short summary. Never installs anything;
if a library/tool is missing the Skill selects a documented fallback route.
"""
from __future__ import annotations

import argparse
import importlib
import json
import platform
import shutil
import subprocess
import sys

sys.dont_write_bytecode = True
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
from common import write_json  # noqa: E402

WANT_MODULES = ["pptx", "docx", "PIL", "fitz", "pdfplumber", "pypdf", "lxml", "markdown"]
WANT_BINS = ["soffice", "libreoffice", "pdftotext", "pdftoppm", "pdftocairo", "unoconv",
             "convert", "magick", "fc-list", "pandoc"]


def main() -> int:
    ap = argparse.ArgumentParser()
    ap.add_argument("--work", default="/app/work")
    args = ap.parse_args()
    work = Path(args.work)
    work.mkdir(parents=True, exist_ok=True)

    modules = {}
    for name in WANT_MODULES:
        try:
            mod = importlib.import_module(name)
            modules[name] = {"available": True, "version": str(getattr(mod, "__version__", ""))[:40]}
        except Exception as exc:  # pragma: no cover - depends on runtime
            modules[name] = {"available": False, "error": str(exc)[:120]}
    bins = {}
    for name in WANT_BINS:
        found = shutil.which(name)
        bins[name] = found or None

    # font families (best effort): fc-list when present
    fonts = []
    if bins.get("fc-list"):
        try:
            out = subprocess.run(["fc-list", ":", "family"], capture_output=True, text=True, timeout=20)
            seen = []
            for line in out.stdout.splitlines():
                for fam in line.split(","):
                    fam = fam.strip()
                    if fam and fam not in seen:
                        seen.append(fam)
            fonts = seen[:60]
        except Exception:
            pass

    pptx_ok = modules.get("pptx", {}).get("available", False)
    if bins.get("soffice"):
        render_route = "libreoffice-headless"
    elif bins.get("libreoffice"):
        render_route = "libreoffice-headless"
    elif bins.get("unoconv"):
        render_route = "unoconv"
    else:
        render_route = "none (fallback_text_pdf will be used)"

    if modules.get("fitz", {}).get("available"):
        pdf_route = "pymupdf"
    elif bins.get("pdftotext"):
        pdf_route = "pdftotext"
    elif modules.get("pypdf", {}).get("available"):
        pdf_route = "pypdf"
    elif modules.get("pdfplumber", {}).get("available"):
        pdf_route = "pdfplumber"
    else:
        pdf_route = "builtin-regex (simple uncompressed PDFs only)"

    report = {
        "python": sys.version.split()[0],
        "platform": platform.platform(),
        "modules": modules,
        "bins": bins,
        "fonts": fonts,
        "python_pptx": pptx_ok,
        "docx": modules.get("docx", {}).get("available", False),
        "pillow": modules.get("PIL", {}).get("available", False),
        "pdf_text_route": pdf_route,
        "pdf_export_route": render_route,
        "notes": [
            "If python_pptx is missing: try `python3 -m pip install --quiet python-pptx`; if that still fails, record E_PPTX_LIBRARY_MISSING and keep the plan/content_map artifacts, then use the harness office tools to build the deck if available.",
            "If no LibreOffice: export_pdf.py writes a valid text PDF (export_method=fallback_text_pdf) and marks status=partial; do not claim a rendered PDF.",
        ],
    }
    write_json(work / "env_report.json", report)
    print(json.dumps({
        "python_pptx": report["python_pptx"],
        "docx": report["docx"],
        "pillow": report["pillow"],
        "pdf_text_route": report["pdf_text_route"],
        "pdf_export_route": report["pdf_export_route"],
        "libreoffice": bool(bins.get("soffice") or bins.get("libreoffice")),
    }, ensure_ascii=False))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
