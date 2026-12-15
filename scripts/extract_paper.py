#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Extract a structured skeleton from a research paper.

Input:  a PDF, plain-text, or Markdown file (or a directory containing one).
Output: a paper.json with title, authors, abstract, sections, figures, tables,
        and a raw text field. This is a *candidate extraction* meant to feed
        the LLM's judgment step — the LLM must still verify facts, numbers and
        figure references against the source before writing the deck spec.

The script never fabricates a missing field: when it cannot find an item it
leaves the field absent (or empty) rather than guessing from a domain label.
"""
import json
import os
import re
import sys

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import common  # noqa: E402


SECTION_RE = re.compile(
    r"^\s*(\d+(?:\.\d+)*)[\.\s]+([^\n]{2,120})$"
)
# Chinese-numbered headings: 一、引言 / 二.方法 / （三）结果 / 第一章 引言.
_CN_NUM = "一二三四五六七八九十百零〇"
CN_HEADING_RE = re.compile(
    r"^\s*[（(]?\s*[" + _CN_NUM + r"]{1,6}\s*[）)]?\s*[、\.．]\s*(.{1,80})$"
)
CN_CHAPTER_RE = re.compile(
    r"^\s*第\s*[\d" + _CN_NUM + r"]{1,6}\s*[章节部分篇]\s*(.{1,80})$"
)
MD_HEADING_RE = re.compile(r"^\s*(#{1,6})\s+(.+?)\s*#*\s*$")
CAPTION_FIG_RE = re.compile(
    r"^\s*(?:Fig(?:ure)?\.?\s*\d+|\u56fe\s*\d+)\b", re.IGNORECASE
)
CAPTION_TAB_RE = re.compile(
    r"^\s*(?:Table\.?\s*\d+|\u8868\s*\d+)\b", re.IGNORECASE
)


def find_material(path):
    """Resolve a file or directory to the best available material file."""
    if os.path.isfile(path):
        return path
    if os.path.isdir(path):
        for ext in (".pdf", ".txt", ".md", ".markdown", ".tex"):
            for base, _d, files in os.walk(path):
                for f in files:
                    if f.lower().endswith(ext) and "task" not in f.lower():
                        return os.path.join(base, f)
    return None


def read_material(path):
    if path is None:
        return ""
    ext = os.path.splitext(path)[1].lower()
    if ext == ".pdf":
        return common.pdf_to_text(path)
    return common.read_text(path)


def split_sections(text):
    """Split raw text into a list of (heading, body) by numbered, Chinese-numbered,
    or Markdown headings."""
    lines = text.splitlines()
    sections = []
    cur_head = ""
    cur_body = []
    for ln in lines:
        s = ln.strip()
        m = SECTION_RE.match(s)
        cn = CN_HEADING_RE.match(s)
        cch = CN_CHAPTER_RE.match(s)
        md = MD_HEADING_RE.match(s)
        if md and md.group(2).strip():
            heading = md.group(2).strip()
        elif cn:
            heading = cn.group(1).strip()
        elif cch:
            heading = cch.group(1).strip()
        elif m and len(s) < 140:
            heading = m.group(2).strip()
        else:
            cur_body.append(ln)
            continue
        if cur_head or cur_body:
            sections.append((cur_head, "\n".join(cur_body)))
        cur_head = heading
        cur_body = []
    if cur_head or cur_body:
        sections.append((cur_head, "\n".join(cur_body)))
    return sections


def find_captions(text):
    """Find figure and table caption lines with their references."""
    figures, tables = [], []
    for ln in text.splitlines():
        s = ln.strip()
        if not s:
            continue
        if CAPTION_FIG_RE.match(s):
            m = re.match(r"(?:Fig(?:ure)?\.?\s*\d+|\u56fe\s*\d+)", s, re.I)
            ref = m.group(0)
            figures.append({"ref": ref, "caption": s})
        elif CAPTION_TAB_RE.match(s):
            m = re.match(r"(?:Table\.?\s*\d+|\u8868\s*\d+)", s, re.I)
            ref = m.group(0)
            tables.append({"ref": ref, "caption": s})
    return figures, tables


def guess_title(text, fallback=None):
    """Best-effort title: the first non-empty short line, or None."""
    for ln in text.splitlines()[:40]:
        s = ln.strip()
        s = re.sub(r"^\s*#{1,6}\s*", "", s)
        s = s.strip()
        if 6 <= len(s) <= 200 and not re.match(r"^(arxiv|doi|http)", s, re.I):
            return s
    return fallback


def extract(path):
    material = find_material(path)
    text = read_material(material)
    raw = common.normalize_ws(text)
    figures, tables = find_captions(raw)
    sections = split_sections(raw)
    paper = {
        "source_file": material or "",
        "source_type": os.path.splitext(material or "")[1].lower().lstrip("."),
        "title": guess_title(raw),
        "abstract": _find_abstract(raw),
        "figures": figures,
        "tables": tables,
        "sections": [
            {"heading": h, "text": common.normalize_ws(b)} for h, b in sections
        ],
        "char_count": len(raw),
    }
    # drop absent keys rather than fabricate
    if not paper["title"]:
        del paper["title"]
    if not paper["abstract"]:
        del paper["abstract"]
    return paper


def _find_abstract(text):
    m = re.search(
        r"(?:abstract|\u6458\u8981)\s*[:\uff1a\u2014\u2013-]?\s*(.{40,4000})",
        text, re.I | re.S,
    )
    if not m:
        return ""
    body = m.group(1)
    # stop at the next heading line (numbered, Markdown, or Chinese-numbered)
    cut = re.search(
        r"\n\s*(?:\d+(?:\.\d+)*\.?\s+[A-Za-z\u4e00-\u9fff]|#{1,6}\s+|"
        r"[一二三四五六七八九十百零〇]{1,6}\s*[、\.．])",
        body,
    )
    if cut:
        body = body[: cut.start()]
    return common.normalize_ws(body)[:2500]


def _pdf_pages(path):
    """Return per-page text as [{"page": i, "text": ...}], best effort."""
    try:
        import fitz
    except Exception:
        fitz = None
    pages = []
    if fitz:
        try:
            with fitz.open(path) as doc:
                for i, page in enumerate(doc, start=1):
                    pages.append({"page": i, "text": page.get_text("text")})
        except Exception:
            pages = []
    if pages and any(p["text"].strip() for p in pages):
        return pages
    # fall back: split the whole text on form-feed (page breaks)
    text = common.pdf_to_text(path)
    chunks = re.split(r"\f", text)
    if len(chunks) > 1:
        pages = [{"page": i, "text": c} for i, c in enumerate(chunks, start=1)
                 if c.strip()]
    elif text.strip():
        pages = [{"page": 1, "text": text}]
    return pages


def extract_source_text(path):
    """Produce {"text": ..., "pages": [{"page":1,"text":...}, ...]} for
    validate_plan.py's --source-text verification."""
    material = find_material(path)
    if material is None:
        return {"text": "", "pages": []}
    ext = os.path.splitext(material)[1].lower()
    if ext == ".pdf":
        pages = _pdf_pages(material)
        full = "\n".join(p["text"] for p in pages)
        return {"text": full, "pages": pages}
    text = read_material(material)
    return {"text": text, "pages": [{"page": 1, "text": text}]}


def main(argv):
    if len(argv) < 2:
        print("usage: extract_paper.py <material-path> [paper.json] [--source-text source_text.json]")
        return 2
    src = argv[1]
    out = argv[2] if len(argv) > 2 and not argv[2].startswith("--") else "paper.json"
    paper = extract(src)
    common.save_json(out, paper)
    common.log(
        "paper: title=%r sections=%d figures=%d tables=%d chars=%d"
        % (paper.get("title", ""), len(paper.get("sections", [])),
           len(paper.get("figures", [])), len(paper.get("tables", [])),
           paper.get("char_count", 0))
    )
    if "--source-text" in argv:
        st_path = argv[argv.index("--source-text") + 1]
        st = extract_source_text(src)
        common.save_json(st_path, st)
        common.log("source_text: pages=%d chars=%d"
                   % (len(st.get("pages", [])), len(st.get("text", ""))))
    return 0


if __name__ == "__main__":
    sys.exit(main(sys.argv))
