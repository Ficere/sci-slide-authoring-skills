#!/usr/bin/env python3
"""Extract the scientific material into a locator-addressable structure.

Outputs (under <work>):
  sources.json     one record per source file (id S1.., kind, pages, chars, sha)
  structure.json   paragraphs P1.. with section, source locator, page, style
  facts.json       numeric facts F1.. with raw value, context, paragraph locator
  captions.json    figure/table captions (Fig. N / Table N) with locators + image candidates
  references.json  reference entries R1.. (label, text, doi, year)
  corpus.txt       normalized plain text used for quote / number membership checks
  figures/         extracted figure images (runtime working copies, never shipped)
"""
from __future__ import annotations

import argparse
import csv
import io
import json
import re
import sys

sys.dont_write_bytecode = True
import zipfile
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
from common import (  # noqa: E402
    FIGURE_RE, TABLE_RE, extract_numbers, find_files, guess_kind, norm_text, read_json, read_text,
    relpath, sha256_file, short, write_json,
)

SKIP_NAMES = {"case.json", "task.md", "slide-workorder.json", "slide_workorder.json", "workorder.json",
              "work-order.json", "work_order.json", "edit-workorder.json", "edit_workorder.json",
              "public-manifest.json", "result.json", "discovery.json", "environment.json"}
SECTION_WORDS = re.compile(
    r"^(?:\d+(?:\.\d+)*[.)]?\s+)?(?:abstract|introduction|background|related work|motivation|"
    r"methods?|materials and methods|methodology|experimental(?: section| setup)?|results?|"
    r"discussion|conclusions?|limitations?|future work|references|bibliography|acknowledg(?:e)?ments?|"
    r"appendix|supplementary(?: information| material)?|data availability|author contributions|"
    r"摘要|关键词|引言|前言|背景|相关工作|方法|材料与方法|实验|结果|讨论|结论|局限|未来工作|参考文献|致谢|附录)$",
    re.I,
)


# ----------------------------------------------------------------------------- text extraction
def pdf_simple_text(data: bytes) -> str:
    """Very small PDF text extractor for uncompressed text objects (fallback only)."""
    text = data.decode("latin-1", errors="replace")
    out = []
    for m in re.finditer(r"\((?:\\.|[^\\()])*\)\s*Tj|\[(.*?)\]\s*TJ", text, re.S):
        chunk = m.group(0)
        if "TJ" in chunk and "Tj" not in chunk:
            parts = re.findall(r"\((?:\\.|[^\\()])*\)", chunk)
        else:
            parts = [chunk[: chunk.rfind(")") + 1]]
        for p in parts:
            s = p[1:-1]
            s = re.sub(r"\\([()\\])", r"\1", s).replace("\\n", "\n").replace("\\r", "").replace("\\t", " ")
            if s:
                out.append(s)
    return "\n".join(out)


def extract_pdf(path: Path):
    pages = []
    route = None
    try:
        import fitz  # type: ignore
        doc = fitz.open(str(path))
        for i, page in enumerate(doc):
            pages.append({"page": i + 1, "text": page.get_text("text") or ""})
        route = "pymupdf"
    except Exception:
        pass
    if not pages:
        import shutil
        import subprocess
        if shutil.which("pdftotext"):
            try:
                out = subprocess.run(["pdftotext", "-layout", str(path), "-"],
                                     capture_output=True, text=True, timeout=120)
                raw = out.stdout or ""
                chunks = raw.split("\f")
                pages = [{"page": i + 1, "text": t} for i, t in enumerate(chunks) if t.strip()]
                route = "pdftotext"
            except Exception:
                pages = []
    if not pages:
        try:
            from pypdf import PdfReader  # type: ignore
            reader = PdfReader(str(path))
            pages = [{"page": i + 1, "text": (pg.extract_text() or "")} for i, pg in enumerate(reader.pages)]
            route = "pypdf"
        except Exception:
            pass
    if not pages:
        try:
            import pdfplumber  # type: ignore
            with pdfplumber.open(str(path)) as pdf:
                pages = [{"page": i + 1, "text": (pg.extract_text() or "")} for i, pg in enumerate(pdf.pages)]
            route = "pdfplumber"
        except Exception:
            pass
    if not pages:
        try:
            raw = pdf_simple_text(path.read_bytes())
            if raw.strip():
                pages = [{"page": 1, "text": raw}]
                route = "builtin-simple-pdf"
        except Exception:
            pass
    if not pages:
        return [], "failed"
    return pages, route


def extract_docx(path: Path):
    blocks = []
    pages = None
    try:
        from docx import Document  # type: ignore
        doc = Document(str(path))
        for p in doc.paragraphs:
            text = norm_text(p.text)
            if not text:
                continue
            style = ""
            try:
                style = p.style.name or ""
            except Exception:
                style = ""
            blocks.append({"text": text, "style": style})
        for t in doc.tables:
            rows = []
            for row in t.rows:
                cells = [norm_text(c.text) for c in row.cells]
                rows.append(" | ".join(cells))
            txt = "\n".join(r for r in rows if r.strip())
            if txt.strip():
                blocks.append({"text": txt, "style": "Table"})
        return blocks, "python-docx"
    except Exception:
        pass
    try:
        with zipfile.ZipFile(path) as z:
            xml = z.read("word/document.xml").decode("utf-8", errors="replace")
        xml = xml.replace("</w:p>", "\n").replace("</w:tr>", "\n").replace("</w:tc>", " | ")
        for m in re.finditer(r"<w:p[ >].*?</w:p>", xml, re.S):
            frag = m.group(0)
            texts = re.findall(r"<w:t[^>]*>(.*?)</w:t>", frag, re.S)
            text = norm_text("".join(texts))
            if not text:
                continue
            style = ""
            sm = re.search(r'w:pStyle w:val="([^"]+)"', frag)
            if sm:
                style = sm.group(1)
            blocks.append({"text": text, "style": style})
        return blocks, "zip-xml"
    except Exception:
        return [], "failed"


def extract_plain(text: str):
    blocks = []
    lines = text.replace("\r\n", "\n").replace("\r", "\n").split("\n")
    buf = []
    for line in lines:
        s = line.strip()
        if not s:
            if buf:
                blocks.append({"text": " ".join(buf), "style": ""})
                buf = []
            continue
        if re.match(r"^#{1,6}\s+\S", s):
            if buf:
                blocks.append({"text": " ".join(buf), "style": ""})
                buf = []
            blocks.append({"text": s, "style": "Heading"})
            continue
        if len(s) < 90 and SECTION_WORDS.match(s.rstrip(" .:：")) and not s.endswith((".", "。")):
            if buf:
                blocks.append({"text": " ".join(buf), "style": ""})
                buf = []
            blocks.append({"text": s, "style": "Heading"})
            continue
        buf.append(s)
    if buf:
        blocks.append({"text": " ".join(buf), "style": ""})
    return blocks


def extract_csv(path: Path):
    raw = read_text(path)
    delim = "\t" if path.suffix.lower() == ".tsv" else ","
    rows = list(csv.reader(io.StringIO(raw), delimiter=delim))
    if not rows:
        return [], "csv"
    header = rows[0]
    blocks = []
    for r in rows[1:2000]:
        if not any(c.strip() for c in r):
            continue
        cells = []
        for i, c in enumerate(r):
            key = header[i] if i < len(header) and header[i].strip() else f"col{i + 1}"
            cells.append(f"{key}={c.strip()}")
        blocks.append({"text": "; ".join(cells), "style": "TableRow"})
    return blocks, "csv"


def extract_json(path: Path):
    obj = read_json(path)
    if obj is None:
        return [], "failed"
    blocks = []

    def walk(x, prefix=""):
        if isinstance(x, dict):
            for k, v in x.items():
                walk(v, f"{prefix}.{k}" if prefix else str(k))
        elif isinstance(x, list):
            for i, v in enumerate(x):
                walk(v, f"{prefix}[{i}]")
        elif x not in (None, ""):
            s = norm_text(str(x))
            if s:
                blocks.append({"text": f"{prefix}: {s}" if prefix else s, "style": ""})

    walk(obj)
    return blocks[:1500], "json"


def extract_html(text: str):
    text = re.sub(r"(?is)<(script|style).*?</\1>", " ", text)
    text = re.sub(r"(?i)<br\s*/?>|</p>|</div>|</li>|</h[1-6]>", "\n", text)
    text = re.sub(r"<[^>]+>", " ", text)
    import html as html_mod
    return extract_plain(html_mod.unescape(text))


def is_heading(block):
    style = (block.get("style") or "").lower()
    text = block.get("text") or ""
    if style.startswith("heading") or style == "heading" or style.startswith("title"):
        return True
    if re.match(r"^#{1,6}\s+\S", text):
        return True
    cand = re.sub(r"^#{1,6}\s+", "", text).strip()
    if len(cand) <= 90 and SECTION_WORDS.match(cand.rstrip(" .:：")) and not cand.endswith((".", "。")):
        return True
    return False


def clean_heading(text):
    t = re.sub(r"^#{1,6}\s+", "", text).strip()
    return t.rstrip(" .:：")


def collect_source_files(input_dir: Path):
    files = find_files(input_dir)
    out = []
    for f in files:
        low = f.name.lower()
        rel = relpath(f, input_dir)
        if low in SKIP_NAMES or "workorder" in low:
            continue
        if f.suffix.lower() in (".ppt", ".pptx"):
            continue
        if any(part in ("resources", "dataset", "datasets") for part in f.parts):
            continue
        kind = guess_kind(f)
        if kind in ("image", "other"):
            continue
        if f.suffix.lower() in (".py", ".sh", ".yaml", ".yml"):
            continue
        out.append(f)
    priority = {"pdf": 0, "docx": 1, "markdown": 2, "text": 3, "latex": 4, "html": 5, "json": 6, "csv": 7, "table": 7}
    out.sort(key=lambda p: (priority.get(guess_kind(p), 9), relpath(p, input_dir)))
    return out


def main() -> int:
    ap = argparse.ArgumentParser()
    ap.add_argument("--input", default="/input")
    ap.add_argument("--work", default="/app/work")
    ap.add_argument("--extract-images", action="store_true")
    args = ap.parse_args()
    input_dir = Path(args.input)
    work = Path(args.work)
    work.mkdir(parents=True, exist_ok=True)
    fig_dir = work / "figures"
    fig_dir.mkdir(exist_ok=True)

    sources = []
    paragraphs = []
    sections = []
    facts = []
    captions = []
    refs = []
    corpus_parts = []
    warnings = []
    pid = 0
    current_section = "(front matter)"

    files = collect_source_files(input_dir)
    for idx, path in enumerate(files, start=1):
        sid = f"S{idx}"
        kind = guess_kind(path)
        pages = None
        route = ""
        blocks = []
        if kind == "pdf":
            pages, route = extract_pdf(path)
            if not pages:
                warnings.append(f"{relpath(path, input_dir)}: PDF text extraction failed.")
                sources.append({"id": sid, "path": str(path), "relpath": relpath(path, input_dir), "kind": kind,
                                "chars": 0, "pages": None, "route": route, "status": "extract_failed"})
                continue
            total_chars = sum(len(p["text"]) for p in pages)
            if total_chars < 80 * len(pages):
                warnings.append(f"{relpath(path, input_dir)}: very little text per page; possibly a scanned PDF. "
                                "Figures/numbers may need manual reading; record E_SCANNED_PDF.")
            for pg in pages:
                blocks.extend({"text": b, "style": "", "page": pg["page"]} for b in extract_plain(pg["text"]))
        elif kind == "docx":
            blocks, route = extract_docx(path)
            blocks = [dict(b, page=None) for b in blocks]
        elif kind in ("markdown", "text", "latex", "yaml"):
            raw = read_text(path)
            blocks, route = extract_plain(raw), "plain"
            blocks = [dict(b, page=None) for b in blocks]
        elif kind == "html":
            blocks, route = extract_html(read_text(path)), "html"
            blocks = [dict(b, page=None) for b in blocks]
        elif kind == "json":
            blocks, route = extract_json(path)
            blocks = [dict(b, page=None) for b in blocks]
        elif kind in ("csv", "table"):
            blocks, route = extract_csv(path)
            blocks = [dict(b, page=None) for b in blocks]
        else:
            continue

        if not blocks:
            warnings.append(f"{relpath(path, input_dir)}: no readable text blocks.")
            sources.append({"id": sid, "path": str(path), "relpath": relpath(path, input_dir), "kind": kind,
                            "chars": 0, "pages": pages and len(pages), "route": route, "status": "empty"})
            continue

        chars = sum(len(b["text"]) for b in blocks)
        sources.append({"id": sid, "path": str(path), "relpath": relpath(path, input_dir), "kind": kind,
                        "chars": chars, "pages": pages and len(pages), "route": route, "status": "ok"})
        corpus_parts.append(f"\n\n===== {sid} {relpath(path, input_dir)} =====\n")
        for b in blocks:
            text = norm_text(b["text"])
            if not text:
                continue
            page = b.get("page")
            if is_heading(b):
                heading = clean_heading(text)
                current_section = heading
                sections.append({"id": f"SEC{len(sections) + 1}", "heading": heading, "source_id": sid,
                                 "locator": f"{sid} §{heading}" + (f" (p.{page})" if page else "")})
                corpus_parts.append(f"\n## {heading}\n")
                continue
            pid += 1
            locator = f"{sid} §{current_section} ¶{pid}" + (f" (p.{page})" if page else "")
            rec = {"id": f"P{pid}", "source_id": sid, "section": current_section, "text": text,
                   "locator": locator, "page": page, "style": b.get("style", "")}
            paragraphs.append(rec)
            corpus_parts.append(text + "\n")
            if re.match(r"^\[?\d{1,3}[\].]\s+", text) and re.search(r"(19|20)\d{2}", text) and len(text) > 40:
                doi = None
                dm = re.search(r"10\.\d{4,9}/[^\s,;]+", text)
                if dm:
                    doi = dm.group(0).rstrip(".")
                ym = re.search(r"(19|20)\d{2}", text)
                refs.append({"id": f"R{len(refs) + 1}", "label": text.split()[0].rstrip("."), "text": text,
                             "doi": doi, "year": ym.group(0) if ym else None, "paragraph": rec["id"],
                             "locator": locator})
                continue
            for m in extract_numbers(text):
                if len(facts) >= 900:
                    break
                facts.append({"id": f"F{len(facts) + 1}", "raw": m["raw"], "norm": m["norm"],
                              "structural": m["structural"], "context": m["context"],
                              "paragraph": rec["id"], "section": current_section,
                              "source_id": sid, "page": page, "locator": locator})

    # captions (figure / table) from paragraphs
    for rec in paragraphs:
        text = rec["text"]
        m = FIGURE_RE.match(text)
        kind = None
        label = None
        if m:
            kind, label = "figure", f"Fig. {m.group(1)}"
        else:
            m = TABLE_RE.match(text)
            if m:
                kind, label = "table", f"Table {m.group(1)}"
        if kind and len(text) <= 800:
            captions.append({"id": f"C{len(captions) + 1}", "kind": kind, "label": label,
                             "text": text, "paragraph": rec["id"], "source_id": rec["source_id"],
                             "locator": rec["locator"], "page": rec["page"],
                             "image": None, "image_candidates": []})

    # candidate images supplied in the input (png/jpg/svg...)
    image_files = [f for f in find_files(input_dir) if guess_kind(f) == "image"]
    for img in image_files:
        stem = img.stem.lower()
        mm = re.search(r"(fig(?:ure)?|tab(?:le)?)[\s_-]*(\d+[a-z]?)", stem)
        if mm:
            kind = "figure" if mm.group(1).startswith("fig") else "table"
            label = f"Fig. {mm.group(2).upper()}" if kind == "figure" else f"Table {mm.group(2)}"
            for cap in captions:
                if cap["label"].lower() == label.lower() and not cap["image"]:
                    cap["image"] = str(img)
                    break
            else:
                captions.append({"id": f"C{len(captions) + 1}", "kind": kind, "label": label, "text": "",
                                 "paragraph": None, "source_id": None, "locator": relpath(img, input_dir),
                                 "page": None, "image": str(img), "image_candidates": []})
    # PDF embedded images: extract where fitz is available and --extract-images was passed
    if args.extract_images:
        try:
            import fitz  # type: ignore
            for src in sources:
                if src["kind"] != "pdf" or src.get("status") != "ok":
                    continue
                doc = fitz.open(src["path"])
                for cap in captions:
                    if cap.get("image") or cap.get("source_id") != src["id"] or not cap.get("page"):
                        continue
                    page = doc[cap["page"] - 1]
                    imgs = page.get_images(full=True)
                    if not imgs:
                        continue
                    xref = imgs[0][0]
                    pix = fitz.Pixmap(doc, xref)
                    if pix.n > 4:
                        pix = fitz.Pixmap(fitz.csRGB, pix)
                    out = fig_dir / f"{cap['label'].replace(' ', '_').replace('.', '')}.png"
                    pix.save(str(out))
                    cap["image"] = str(out)
                    cap["image_candidates"] = [str(out)]
        except Exception as exc:
            warnings.append(f"PDF image extraction unavailable: {str(exc)[:120]}")

    corpus = norm_text("".join(corpus_parts))
    (work / "corpus.txt").write_text(corpus, encoding="utf-8")
    write_json(work / "sources.json", {"sources": sources, "warnings": warnings})
    write_json(work / "structure.json", {"sections": sections, "paragraphs": paragraphs})
    write_json(work / "facts.json", {"facts": facts})
    write_json(work / "captions.json", {"captions": captions,
                                        "image_files": [str(p) for p in image_files]})
    write_json(work / "references.json", {"references": refs})

    print(json.dumps({
        "sources": len(sources), "paragraphs": len(paragraphs), "sections": len(sections),
        "facts": len(facts), "captions": len(captions), "references": len(refs),
        "images": len(image_files), "corpus_chars": len(corpus), "warnings": warnings[:8],
    }, ensure_ascii=False, indent=2))
    if not paragraphs:
        print("ERROR: no paragraphs extracted. Check /input files and the PDF extraction route.", file=sys.stderr)
        return 2
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
