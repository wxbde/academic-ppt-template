#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Real-PDF end-to-end test: generate an actual multi-page PDF (via fpdf2, a
test-fixture-only dependency), then run extract_paper.py's PDF path end to end
and verify text, sections, figure/table captions and page splitting.

This proves the skill reads real PDFs (not a pre-extracted answer layer); the
runtime extraction itself uses the platform's pdftotext (see common.py).
"""
import json
import os
import subprocess
import sys
import tempfile

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(HERE)


def build_pdf(path):
    from fpdf import FPDF
    from fpdf.enums import XPos, YPos
    pdf = FPDF()
    pdf.set_margins(15, 15, 15)
    pdf.add_page()
    pdf.set_font("Helvetica", size=14)
    pdf.cell(0, 10, "Deep Method X for Metric Y", new_x=XPos.LMARGIN, new_y=YPos.NEXT)
    pdf.set_font("Helvetica", size=10)
    for line in [
        "Abstract: We propose method X and show that it",
        "improves metric Y by 12.3 +/- 0.4 percent.",
        "1 Introduction",
        "Fig. 1 shows the main result.",
    ]:
        pdf.cell(0, 6, line, new_x=XPos.LMARGIN, new_y=YPos.NEXT)
    pdf.add_page()
    for line in [
        "2 Method",
        "Table 1 lists the ablations.",
        "Method X achieves 12.3 +/- 0.4 percent on metric Y.",
    ]:
        pdf.cell(0, 6, line, new_x=XPos.LMARGIN, new_y=YPos.NEXT)
    pdf.output(path)
    return path


def run(script, args):
    p = subprocess.run([sys.executable, os.path.join(HERE, script)] + args,
                       capture_output=True, text=True)
    return p.returncode, (p.stdout or "") + (p.stderr or "")


def main():
    results = []
    tmp = tempfile.mkdtemp(prefix="p2p_pdf_")

    def check(name, cond, detail=""):
        results.append((name, bool(cond), detail))

    pdf = build_pdf(os.path.join(tmp, "paper.pdf"))
    paper_json = os.path.join(tmp, "paper.json")
    st_json = os.path.join(tmp, "source_text.json")

    rc, txt = run("extract_paper.py", [pdf, paper_json, "--source-text", st_json])
    paper = json.load(open(paper_json, encoding="utf-8"))
    st = json.load(open(st_json, encoding="utf-8"))

    check("pdf_extracted_title", paper.get("title") == "Deep Method X for Metric Y",
          "title=%r" % paper.get("title"))
    check("pdf_extracted_figures", any("Fig. 1" in f.get("ref", "") for f in paper.get("figures", [])),
          "figures=%r" % paper.get("figures"))
    check("pdf_extracted_tables", any("Table 1" in t.get("ref", "") for t in paper.get("tables", [])),
          "tables=%r" % paper.get("tables"))
    check("pdf_sections", len(paper.get("sections", [])) >= 2,
          "sections=%d" % len(paper.get("sections", [])))
    check("pdf_two_pages", len(st.get("pages", [])) >= 2,
          "pages=%d" % len(st.get("pages", [])))
    check("pdf_number_preserved", "12.3" in st.get("text", "") and "0.4" in st.get("text", ""),
          "has_12.3=%s has_0.4=%s" % ("12.3" in st.get("text", ""), "0.4" in st.get("text", "")))
    check("pdf_extract_exit", rc == 0, "rc=%d" % rc)

    print(json.dumps({"name": "real_pdf_test",
                      "checks": len(results), "passed": sum(1 for _, o, _ in results if o),
                      "failed": sum(1 for _, o, _ in results if not o),
                      "items": [{"check": n, "pass": o, "detail": d} for n, o, d in results]},
                     ensure_ascii=False, indent=2))
    return 0 if all(o for _, o, _ in results) else 1


if __name__ == "__main__":
    sys.exit(main())
