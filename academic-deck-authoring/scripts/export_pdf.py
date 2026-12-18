#!/usr/bin/env python3
"""Export the built deck to PDF.

Route 1: LibreOffice / unoconv headless conversion (true rendered PDF).
Route 2 (no converter): a valid text-only PDF rendered from the final slide plan
(export_method=fallback_text_pdf; finalise marks status=partial and records the exception).
"""
from __future__ import annotations

import argparse
import json
import os
import shutil
import subprocess
import sys

sys.dont_write_bytecode = True
import tempfile
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
from common import read_json, sha256_file, write_json  # noqa: E402


def try_headless_convert(deck: Path, out_pdf: Path, work: Path, timeout=240):
    tools = [t for t in ("soffice", "libreoffice") if shutil.which(t)]
    if not tools:
        return None, "no soffice/libreoffice on PATH"
    tmpdir = Path(tempfile.mkdtemp(prefix="lo_pdf_", dir=str(work)))
    profile = Path(work) / ".lo_profile"
    env = os.environ.copy()
    try:
        env.setdefault("HOME", str(work))
        for tool in tools:
            cmd = [tool, "--headless", "--norestore", "--convert-to", "pdf", "--outdir", str(tmpdir),
                   f"-env:UserInstallation=file://{profile}", str(deck)]
            try:
                proc = subprocess.run(cmd, capture_output=True, text=True, timeout=timeout, env=env)
            except Exception as exc:
                last = f"{tool}: {str(exc)[:160]}"
                continue
            produced = sorted(tmpdir.glob("*.pdf"))
            if produced and produced[0].stat().st_size > 100:
                out_pdf.parent.mkdir(parents=True, exist_ok=True)
                shutil.copyfile(produced[0], out_pdf)
                return {"method": f"{tool}-headless", "detail": (proc.stdout or proc.stderr or "")[:300]}, None
            last = f"{tool}: rc={proc.returncode} {(proc.stderr or proc.stdout or '')[:200]}"
    finally:
        shutil.rmtree(tmpdir, ignore_errors=True)
    return None, last or "conversion produced no PDF"


def pdf_escape(text):
    return text.replace("\\", "\\\\").replace("(", "\\(").replace(")", "\\)")


def wrap_line(text, width=92):
    lines = []
    for raw in text.split("\n"):
        raw = raw.rstrip()
        while len(raw) > width:
            cut = raw.rfind(" ", 0, width)
            if cut < width * 0.5:
                cut = width
            lines.append(raw[:cut])
            raw = raw[cut:].lstrip()
        lines.append(raw)
    return lines or [""]


def fallback_text_pdf(work: Path, out_pdf: Path):
    final = read_json(work / "deck_plan_final.json", {}) or {}
    m = final if final.get("slides") else (read_json(work / "slide_plan.json", {}) or {})
    slides = m.get("slides", [])
    pages = []
    for s in slides:
        head = f"Slide {s.get('n', len(pages) + 1)} | {s.get('role', '')} | {s.get('title') or ''}"
        body = [head, "=" * min(80, len(head))]
        if s.get("subtitle"):
            body.append(str(s["subtitle"]))
        for b in s.get("bullets") or []:
            text = b.get("text") if isinstance(b, dict) else str(b)
            lvl = int(b.get("level", 0)) if isinstance(b, dict) else 0
            body.append(("  " * lvl) + "- " + str(text))
        vis = s.get("visual") or {}
        if isinstance(vis, dict) and vis.get("caption"):
            body.append(f"[{vis.get('kind', 'visual')}] {vis.get('source', '')}: {vis.get('caption')}")
        if s.get("notes"):
            body.append("")
            body.append("Speaker notes: " + str(s["notes"]))
        if s.get("source_refs"):
            body.append("Sources: " + "; ".join(str(r) for r in s["source_refs"]))
        pages.append(body)
    if not pages:
        pages = [["(no slide plan available)"]]

    def lb(s):
        return s.encode("latin-1", errors="replace").decode("latin-1")

    objects = []
    objects.append("<< /Type /Catalog /Pages 2 0 R >>")
    objects.append("<< /Type /Pages /Kids [] /Count 0 >>")
    objects.append("<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>")
    page_ids = []
    content_ids = []
    for page in pages:
        lines = []
        for block in page:
            lines.extend(wrap_line(lb(str(block))))
        lines = lines[:55]
        stream = ["BT", "/F1 11 Tf", "50 770 Td", "14 TL"]
        for line in lines:
            stream.append(f"({pdf_escape(line)}) Tj T*")
        stream.append("ET")
        content = "\n".join(stream)
        content_ids.append(len(objects) + 2)
        page_ids.append(len(objects) + 1)
        objects.append("<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] "
                       f"/Resources << /Font << /F1 3 0 R >> >> /Contents {len(objects) + 2} 0 R >>")
        objects.append(f"<< /Length {len(content.encode('latin-1'))} >>\nstream\n{content}\nendstream")
    kids = " ".join(f"{pid} 0 R" for pid in page_ids)
    objects[1] = f"<< /Type /Pages /Kids [{kids}] /Count {len(page_ids)} >>"

    header = b"%PDF-1.4\n%\xe2\xe3\xcf\xd3\n"
    out = bytearray(header)
    offsets = [0]
    for i, obj in enumerate(objects, start=1):
        offsets.append(len(out))
        out.extend(f"{i} 0 obj\n{obj}\nendobj\n".encode("latin-1", errors="replace"))
    xref_pos = len(out)
    out.extend(f"xref\n0 {len(objects) + 1}\n".encode("latin-1"))
    out.extend(b"0000000000 65535 f \n")
    for off in offsets[1:]:
        out.extend(f"{off:010d} 00000 n \n".encode("latin-1"))
    out.extend(f"trailer\n<< /Size {len(objects) + 1} /Root 1 0 R >>\nstartxref\n{xref_pos}\n%%EOF\n".encode("latin-1"))
    out_pdf.parent.mkdir(parents=True, exist_ok=True)
    out_pdf.write_bytes(bytes(out))
    return {"method": "fallback_text_pdf", "pages": len(page_ids),
            "note": "text-only PDF rendered from slide_plan.json; layout/fonts are NOT a true rendering"}


def main() -> int:
    ap = argparse.ArgumentParser()
    ap.add_argument("--work", default="/app/work")
    ap.add_argument("--out", default="/app/output")
    ap.add_argument("--deck", default=None)
    ap.add_argument("--pdf", default=None)
    ap.add_argument("--no-fallback", action="store_true")
    args = ap.parse_args()
    work = Path(args.work)
    out = Path(args.out)
    deck = Path(args.deck) if args.deck else out / "presentation.pptx"
    pdf = Path(args.pdf) if args.pdf else out / "presentation.pdf"
    if not deck.exists():
        print(json.dumps({"error": "E_DECK_MISSING", "deck": str(deck)}, ensure_ascii=False), file=sys.stderr)
        return 2
    info, err = try_headless_convert(deck, pdf, work)
    if info:
        info["source_deck"] = str(deck)
        info["pdf"] = str(pdf)
        info["sha256"] = sha256_file(pdf)
        write_json(work / "export_report.json", info)
        print(json.dumps({k: info[k] for k in ("method", "pdf", "sha256")}, ensure_ascii=False, indent=2))
        return 0
    if args.no_fallback:
        print(json.dumps({"error": "E_PDF_EXPORT_FAILED", "detail": err}, ensure_ascii=False), file=sys.stderr)
        return 4
    fb = fallback_text_pdf(work, pdf)
    fb.update({"source_deck": str(deck), "pdf": str(pdf), "sha256": sha256_file(pdf),
               "headless_error": err})
    write_json(work / "export_report.json", fb)
    print(json.dumps({"method": fb["method"], "pdf": str(pdf), "sha256": fb["sha256"],
                      "headless_error": err}, ensure_ascii=False, indent=2))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
