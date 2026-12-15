#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Render a .pptx to PDF and PNG previews.

Rendering uses the office-renderer (LibreOffice `soffice --headless`) when
available, then converts the PDF pages to PNG via pdftoppm or PyMuPDF. The
script reports an honest status when a renderer is missing instead of faking a
preview.
"""
import glob
import json
import os
import sys

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import common  # noqa: E402


def find_soffice():
    exe = common.which("soffice")
    if exe:
        return exe
    for base in (
        "/usr/bin/soffice", "/opt/libreoffice/program/soffice",
        "C:/Program Files/LibreOffice/program/soffice.exe",
        "C:/Program Files (x86)/LibreOffice/program/soffice.exe",
    ):
        if os.path.isfile(base):
            return base
    return None


def pptx_to_pdf(pptx_path, out_dir):
    """Convert pptx to pdf via LibreOffice. Returns pdf path or None."""
    soffice = find_soffice()
    if not soffice:
        return None
    os.makedirs(out_dir, exist_ok=True)
    code, _out, err = common.run_cmd(
        [soffice, "--headless", "--convert-to", "pdf", "--outdir", out_dir,
         pptx_path],
        timeout=180,
    )
    if code != 0:
        return None
    pdf = os.path.join(out_dir, os.path.splitext(os.path.basename(pptx_path))[0] + ".pdf")
    return pdf if os.path.isfile(pdf) else None


def pdf_to_pngs(pdf_path, out_dir, prefix="slide", max_pages=60):
    """Convert PDF pages to PNG. Returns list of png paths."""
    os.makedirs(out_dir, exist_ok=True)
    pngs = _pdf_pdftoppm(pdf_path, out_dir, prefix, max_pages)
    if pngs:
        return pngs
    pngs = _pdf_pymupdf(pdf_path, out_dir, prefix, max_pages)
    return pngs


def _pdf_pdftoppm(pdf_path, out_dir, prefix, max_pages):
    exe = common.which("pdftoppm")
    if not exe:
        return []
    base = os.path.join(out_dir, prefix)
    code, _out, _err = common.run_cmd(
        [exe, "-png", "-r", "100", "-l", str(max_pages), pdf_path, base],
        timeout=180,
    )
    if code != 0:
        return []
    return sorted(glob.glob(base + "*.png"))


def _pdf_pymupdf(pdf_path, out_dir, prefix, max_pages):
    try:
        import fitz
    except Exception:
        return []
    pngs = []
    try:
        with fitz.open(pdf_path) as doc:
            for i, page in enumerate(doc[:max_pages]):
                pix = page.get_pixmap(dpi=100)
                p = os.path.join(out_dir, "%s%03d.png" % (prefix, i + 1))
                pix.save(p)
                pngs.append(p)
    except Exception:
        return []
    return pngs


def render(pptx_path, out_dir=None):
    """Render pptx -> pdf + pngs. Returns a status dict."""
    out_dir = out_dir or os.path.join(
        os.path.dirname(os.path.abspath(pptx_path)), "preview")
    result = {
        "pptx": pptx_path,
        "pdf": None,
        "pngs": [],
        "renderer": None,
        "status": "ok",
        "message": "",
    }
    soffice = find_soffice()
    result["renderer"] = "libreoffice" if soffice else None
    if not soffice:
        result["status"] = "unavailable"
        result["message"] = "office-renderer (LibreOffice) not found; PDF/PNG preview not generated"
        return result
    pdf = pptx_to_pdf(pptx_path, out_dir)
    if not pdf:
        result["status"] = "failed"
        result["message"] = "LibreOffice failed to convert the pptx to PDF"
        return result
    result["pdf"] = pdf
    result["pngs"] = pdf_to_pngs(pdf, out_dir, "slide")
    if not result["pngs"]:
        result["message"] = "PDF created but PNG rasterization unavailable"
    return result


def main(argv):
    if len(argv) < 2:
        print("usage: render_preview.py <deck.pptx> [out_dir]")
        return 2
    pptx = argv[1]
    out_dir = argv[2] if len(argv) > 2 else None
    res = render(pptx, out_dir)
    common.save_json("render_preview.json", res)
    print(json.dumps(res, ensure_ascii=False, indent=2))
    return 0 if res["status"] == "ok" else 1


if __name__ == "__main__":
    sys.exit(main(sys.argv))
