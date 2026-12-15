#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Common utilities for the paper-to-PPT skill.

All paths and I/O are UTF-8. JSON is written without a BOM. No third-party
dependencies are required for this module; PDF text extraction uses pdftotext
first and falls back to PyMuPDF when available.
"""
import hashlib
import json
import os
import re
import subprocess
import sys
import tempfile

UTF8 = "utf-8"


def log(msg):
    """Print a timestamped progress line to stderr (keeps stdout clean)."""
    print("[skill-paper2ppt] %s" % msg, file=sys.stderr)


def read_text(path, encoding=UTF8):
    """Read a UTF-8 text file. utf-8-sig is tried first so a leading BOM is
    stripped; falls back to latin-1 only as a last resort."""
    for enc in ("utf-8-sig", encoding, "latin-1"):
        try:
            with open(path, "r", encoding=enc) as fh:
                return fh.read()
        except UnicodeDecodeError:
            continue
    with open(path, "r", encoding="utf-8", errors="replace") as fh:
        return fh.read()


def write_text(path, content, encoding=UTF8):
    """Write a UTF-8 text file, ensuring the parent directory exists."""
    d = os.path.dirname(os.path.abspath(path))
    os.makedirs(d, exist_ok=True)
    with open(path, "w", encoding=encoding, newline="\n") as fh:
        fh.write(content)
    return path


def load_json(path):
    """Load a JSON file (UTF-8, BOM-tolerant). Returns {} on missing file."""
    if not os.path.exists(path):
        return {}
    with open(path, "r", encoding="utf-8-sig") as fh:
        return json.load(fh)


def save_json(path, obj):
    """Write JSON compactly but sorted, UTF-8 without BOM."""
    d = os.path.dirname(os.path.abspath(path))
    os.makedirs(d, exist_ok=True)
    with open(path, "w", encoding="utf-8", newline="\n") as fh:
        json.dump(obj, fh, ensure_ascii=False, sort_keys=True, indent=2)
    return path


def sha256_of(path):
    """Hex SHA-256 of a file's bytes."""
    h = hashlib.sha256()
    with open(path, "rb") as fh:
        for chunk in iter(lambda: fh.read(65536), b""):
            h.update(chunk)
    return h.hexdigest()


def sha256_of_bytes(data):
    return hashlib.sha256(data).hexdigest()


def which(name):
    """Locate an executable on PATH; returns None when absent."""
    for base in os.environ.get("PATH", "").split(os.pathsep):
        p = os.path.join(base, name)
        if os.path.isfile(p) and os.access(p, os.X_OK):
            return p
        if os.path.isfile(p + ".exe") and os.access(p + ".exe", os.X_OK):
            return p + ".exe"
    return None


def run_cmd(cmd, timeout=120, cwd=None):
    """Run a command, returning (returncode, stdout, stderr)."""
    try:
        proc = subprocess.run(
            cmd, capture_output=True, text=True, timeout=timeout, cwd=cwd
        )
        return proc.returncode, proc.stdout or "", proc.stderr or ""
    except FileNotFoundError:
        return 127, "", "command not found: %s" % cmd[0]
    except subprocess.TimeoutExpired:
        return 124, "", "timeout after %ss" % timeout


def pdf_to_text(path):
    """Extract text from a PDF. Uses pdftotext, then PyMuPDF, then pypdf."""
    text = _pdf_pdftotext(path)
    if text is not None and text.strip():
        return text
    text = _pdf_pymupdf(path)
    if text is not None and text.strip():
        return text
    text = _pdf_pypdf(path)
    if text is not None and text.strip():
        return text
    return ""


def _pdf_pdftotext(path):
    exe = which("pdftotext")
    if not exe:
        return None
    code, out, err = run_cmd([exe, "-layout", path, "-"], timeout=120)
    if code == 0:
        return out
    return None


def _pdf_pymupdf(path):
    try:
        import fitz  # PyMuPDF
    except Exception:
        return None
    parts = []
    try:
        with fitz.open(path) as doc:
            for page in doc:
                parts.append(page.get_text("text"))
    except Exception:
        return None
    return "\n".join(parts)


def _pdf_pypdf(path):
    try:
        from pypdf import PdfReader
    except Exception:
        try:
            from PyPDF2 import PdfReader
        except Exception:
            return None
    parts = []
    try:
        with open(path, "rb") as fh:
            reader = PdfReader(fh)
            for page in reader.pages:
                parts.append(page.extract_text() or "")
    except Exception:
        return None
    return "\n".join(parts)


def normalize_ws(text):
    """Collapse whitespace and strip each line."""
    if text is None:
        return ""
    lines = [re.sub(r"[ \t]+", " ", ln).strip() for ln in text.splitlines()]
    return "\n".join([ln for ln in lines if ln])


def clamp_int(value, lo, hi, default):
    try:
        v = int(value)
    except (TypeError, ValueError):
        return default
    return max(lo, min(hi, v))


def list_files(root, exts=None):
    """Recursively list files under root, optionally filtered by extension."""
    out = []
    for base, _dirs, files in os.walk(root):
        for f in files:
            if exts and not any(f.lower().endswith(e) for e in exts):
                continue
            out.append(os.path.join(base, f))
    return sorted(out)


def temp_dir(prefix="p2p_"):
    return tempfile.mkdtemp(prefix=prefix)
