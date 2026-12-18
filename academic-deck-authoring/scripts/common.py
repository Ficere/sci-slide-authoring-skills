#!/usr/bin/env python3
"""Shared helpers for the academic slide deck authoring Skill (stdlib only)."""
from __future__ import annotations

import hashlib
import json
import re
import unicodedata
from pathlib import Path

PIPELINE_VERSION = "1.0.0"

FIGURE_RE = re.compile(r"^\s*(?:Fig(?:ure)?\.?|图)\s*(\d+[A-Za-z]?)\s*[:.：.\-–—]?\s*(.*)$", re.I)
TABLE_RE = re.compile(r"^\s*(?:Tab(?:le)?\.?|表)\s*(\d+[A-Za-z]?)\s*[:.：.\-–—]?\s*(.*)$", re.I)
HEADING_RE = re.compile(
    r"^\s*(?:#{1,6}\s+\S|(?:\d+(?:\.\d+)*[.)]?\s+)[A-Z\u4e00-\u9fff]|"
    r"(?:Abstract|Introduction|Background|Related Work|Methods?|Materials and Methods|"
    r"Results?|Discussion|Conclusions?|Limitations?|References|Acknowledg(?:e)?ments?|"
    r"摘要|引言|前言|背景|方法|材料与方法|结果|讨论|结论|局限|参考文献)\b)",
    re.I,
)
NUM_RE = re.compile(r"(?<![\w.])[-+−]?\d+(?:[.,]\d+)*\s*(?:%|‰|×\s*10\s*\^?\s*[-−+]?\d+)?")
STRUCTURAL_PREV = re.compile(
    r"(?:^|[^A-Za-z])(?:Fig(?:ure)?\.?|Tab(?:le)?\.?|Section|Sec\.|§|Eq(?:uation)?\.?|Step|Ref\.?|"
    r"\[|pp?\.|page|minutes?|min\b|图|表|第|页)\s*$",
    re.I,
)


def read_json(path, default=None):
    p = Path(path)
    if not p.exists():
        return default
    try:
        return json.loads(p.read_text(encoding="utf-8"))
    except Exception:
        return default


def write_json(path, obj):
    p = Path(path)
    p.parent.mkdir(parents=True, exist_ok=True)
    p.write_text(json.dumps(obj, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")


def read_text(path, limit=None):
    p = Path(path)
    try:
        data = p.read_bytes()
    except Exception:
        return ""
    if b"\x00" in data[:4096]:
        return ""
    try:
        text = data.decode("utf-8")
    except UnicodeDecodeError:
        try:
            text = data.decode("utf-8", errors="replace")
        except Exception:
            return ""
    if limit and len(text) > limit:
        return text[:limit]
    return text


def sha256_file(path):
    h = hashlib.sha256()
    with open(path, "rb") as f:
        for chunk in iter(lambda: f.read(1 << 20), b""):
            h.update(chunk)
    return h.hexdigest()


def sha16(path):
    try:
        return sha256_file(path)[:16]
    except Exception:
        return ""


def norm_text(text):
    if not text:
        return ""
    text = unicodedata.normalize("NFKC", str(text))
    text = text.replace("\u00a0", " ").replace("\u2011", "-").replace("\u2013", "-").replace("\u2014", "-")
    text = text.replace("\u2212", "-").replace("\r\n", "\n").replace("\r", "\n")
    return re.sub(r"[ \t]+", " ", text).strip()


def squash(text):
    """Lowercase + collapse whitespace (for quote/number membership checks)."""
    return re.sub(r"\s+", " ", norm_text(text)).strip().lower()


def extract_numbers(text):
    """Return list of dicts {raw, norm, structural, context} for numeric tokens."""
    out = []
    text = norm_text(text or "")
    for m in NUM_RE.finditer(text):
        raw = m.group(0).strip()
        if not raw:
            continue
        prev = text[max(0, m.start() - 18):m.start()]
        structural = bool(STRUCTURAL_PREV.search(prev))
        out.append({
            "raw": raw,
            "norm": norm_number(raw),
            "structural": structural,
            "context": text[max(0, m.start() - 40):m.end() + 40],
        })
    return out


def norm_number(raw):
    s = norm_text(raw).lower().replace("−", "-")
    s = s.replace("×", "x").replace(" ", "")
    s = s.rstrip("%‰")
    s = s.replace(",", "")
    # canonical float-ish representation to make 0.820 == 0.82
    m = re.match(r"^([-+]?)(\d+(?:\.\d+)?)(.*)$", s)
    if m:
        sign, num, rest = m.groups()
        try:
            val = float(num)
            canon = ("%g" % val)
        except Exception:
            canon = num
        return canon + rest
    return s


def number_forms(raw):
    """All forms a number may appear as in a corpus (raw normalized + canonical)."""
    n = norm_number(raw)
    forms = {n, n.rstrip("0").rstrip(".") if "." in n else n}
    s = norm_text(raw).replace(" ", "")
    forms.add(s)
    forms.add(s.rstrip("%"))
    return {f for f in forms if f}


def token_set(text):
    return set(re.findall(r"[a-z0-9\u4e00-\u9fff]+", squash(text)))


def similarity(a, b):
    """Jaccard-like shingle similarity on 3-word shingles (cheap dedup helper)."""
    wa = re.findall(r"[a-z0-9\u4e00-\u9fff]+", squash(a))
    wb = re.findall(r"[a-z0-9\u4e00-\u9fff]+", squash(b))
    if len(wa) < 6 or len(wb) < 6:
        sa, sb = set(wa), set(wb)
    else:
        sa = {" ".join(wa[i:i + 3]) for i in range(len(wa) - 2)}
        sb = {" ".join(wb[i:i + 3]) for i in range(len(wb) - 2)}
    if not sa or not sb:
        return 0.0
    return len(sa & sb) / max(1, min(len(sa), len(sb)))


def slug(text, n=40):
    s = re.sub(r"[^a-zA-Z0-9]+", "-", text or "").strip("-").lower()
    return (s or "item")[:n]


def find_files(root, exts=None):
    root = Path(root)
    out = []
    if not root.exists():
        return out
    for p in sorted(root.rglob("*")):
        if not p.is_file():
            continue
        if any(part in (".git", "__pycache__", "node_modules") for part in p.parts):
            continue
        if exts and p.suffix.lower() not in exts:
            continue
        out.append(p)
    return out


def relpath(path, root):
    try:
        return str(Path(path).resolve().relative_to(Path(root).resolve()))
    except Exception:
        return str(path)


def guess_kind(path):
    ext = Path(path).suffix.lower()
    if ext in (".ppt", ".pptx"):
        return "deck"
    if ext == ".pdf":
        return "pdf"
    if ext in (".docx", ".doc"):
        return "docx"
    if ext in (".md", ".markdown"):
        return "markdown"
    if ext in (".txt", ".log"):
        return "text"
    if ext in (".json",):
        return "json"
    if ext in (".csv", ".tsv"):
        return "table"
    if ext in (".html", ".htm"):
        return "html"
    if ext in (".tex",):
        return "latex"
    if ext in (".xml",):
        return "xml"
    if ext in (".yaml", ".yml"):
        return "yaml"
    if ext in (".png", ".jpg", ".jpeg", ".gif", ".bmp", ".tif", ".tiff", ".webp", ".emf", ".wmf", ".svg"):
        return "image"
    return "other"


def short(text, n=160):
    t = re.sub(r"\s+", " ", norm_text(text or ""))
    return t if len(t) <= n else t[: n - 1] + "…"
