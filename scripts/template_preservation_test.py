#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Template-fidelity tests: prove build_deck.py genuinely reuses the provided
master/layout template and edits a provided starting deck in place, instead of
discarding the template and rebuilding from a blank theme.

Covers the challenge requirement: 在真实母版/版式模板内排版，标题/页脚/配色/
字号层级未被破坏，且起始稿被真实使用。
"""
import json
import os
import subprocess
import sys
import tempfile

HERE = os.path.dirname(os.path.abspath(__file__))
FOOTER = "FOOTER-MARKER-12345"


def _add_footer(master):
    # Set the master's footer placeholder text; this is the realistic "template
    # footer" that must survive a rebuild unchanged.
    from pptx.enum.shapes import PP_PLACEHOLDER
    for ph in master.placeholders:
        try:
            if ph.placeholder_format.type == PP_PLACEHOLDER.FOOTER:
                ph.text = FOOTER
                return ph
        except Exception:
            continue
    return None


def make_blank_template(path):
    from pptx import Presentation
    from pptx.util import Inches
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    _add_footer(prs.slide_masters[0])
    prs.save(path)
    return path


def make_starting_deck(path, n=3, with_picture=False):
    from pptx import Presentation
    from pptx.util import Inches
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    _add_footer(prs.slide_masters[0])
    for i in range(n):
        slide = prs.slides.add_slide(prs.slide_layouts[1])
        if slide.shapes.title:
            slide.shapes.title.text = "OLD-TITLE-%d" % i
        for ph in slide.placeholders:
            if ph.placeholder_format.type in (2, 7):  # body/object
                ph.text = "OLD-CONTENT-%d" % i
        if with_picture and i == 0:
            slide.shapes.add_picture(_tiny_png(), Inches(6), Inches(2), Inches(1))
    prs.save(path)
    return path


def _tiny_png():
    import io
    try:
        from PIL import Image
        buf = io.BytesIO()
        Image.new("RGB", (16, 16), (255, 0, 0)).save(buf, format="PNG")
        return buf
    except Exception:
        # 1x1 red PNG bytes (fallback if Pillow is unavailable)
        b64 = ("iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR4nGP4z8DwHwAFAAH/"
               "q842iQAAAABJRU5ErkJggg==")
        import base64
        return io.BytesIO(base64.b64decode(b64))


def plan(n):
    return {
        "case_id": "tpl-01", "talk_goal": "g", "audience": "review",
        "title": "T", "duration_seconds": 600, "qa_reserve_seconds": 120,
        "max_slides": n,
        "spine": {"research_question": "Q", "method": "M",
                  "results": ["R"], "limitations": ["L"]},
        "slides": [
            {"index": i + 1, "title": "NEW-TITLE-%d" % i, "claim": "NEW-CLAIM-%d" % i,
             "notes": "spoken %d" % i, "time_seconds": 60,
             "evidence": [{"section": "1", "figure_or_table": None, "page": 1,
                           "quote": "q%d" % (i + 1), "role": "support"}]}
            for i in range(n)
        ],
        "qa_prep": [{"question": "Q1", "answer": ["a"]}],
        "omissions": [],
    }


def run(script, args):
    p = subprocess.run([sys.executable, os.path.join(HERE, script)] + args,
                       capture_output=True, text=True)
    return p.returncode, (p.stdout or "") + (p.stderr or "")


def master_footer_text(prs):
    parts = []
    for master in prs.slide_masters:
        for sh in master.shapes:
            if getattr(sh, "has_text_frame", False) and FOOTER in sh.text_frame.text:
                parts.append(sh.text_frame.text)
    return parts


def main():
    results = []
    tmp = tempfile.mkdtemp(prefix="p2p_tpl_")

    def check(name, cond, detail=""):
        results.append((name, bool(cond), detail))

    from pptx import Presentation

    # 1. blank master/layout template -> build -> master footer + layouts retained
    tpl = make_blank_template(os.path.join(tmp, "blank_tpl.pptx"))
    fp = os.path.join(tmp, "p1.json"); json.dump(plan(3), open(fp, "w", encoding="utf-8"))
    deck = os.path.join(tmp, "d1.pptx")
    rc, txt = run("build_deck.py", ["--plan", fp, "--template", tpl, "--out", deck])
    prs = Presentation(deck)
    footer_kept = len(master_footer_text(prs)) > 0
    layout_count_same = len(prs.slide_layouts) == len(Presentation(tpl).slide_layouts)
    slide_count = len(prs.slides) == 3
    check("blank_template_master_footer_retained", rc == 0 and footer_kept and layout_count_same and slide_count,
          "rc=%d footer=%s layouts_same=%s slides=%d" % (rc, footer_kept, layout_count_same, len(prs.slides)))

    # 2. starting deck (3 slides) + 2-slide plan -> edit in place, leftover removed
    sd = make_starting_deck(os.path.join(tmp, "start.pptx"), n=3)
    fp2 = os.path.join(tmp, "p2.json"); json.dump(plan(2), open(fp2, "w", encoding="utf-8"))
    deck2 = os.path.join(tmp, "d2.pptx")
    rc2, txt2 = run("build_deck.py", ["--plan", fp2, "--template", sd, "--out", deck2])
    prs2 = Presentation(deck2)
    body_text = []
    for s in prs2.slides:
        for sh in s.shapes:
            if getattr(sh, "has_text_frame", False):
                body_text.append(sh.text_frame.text)
    joined = "\n".join(body_text)
    edited = all("NEW-CLAIM-%d" % i in joined for i in range(2))
    old_gone = not any("OLD-CONTENT" in t for t in body_text)
    leftover_removed = len(prs2.slides) == 2
    footer2 = len(master_footer_text(prs2)) > 0
    check("starting_deck_edited_in_place", rc2 == 0 and edited and old_gone and leftover_removed and footer2,
          "rc=%d edited=%s old_gone=%s slides=%d footer=%s" % (rc2, edited, old_gone, len(prs2.slides), footer2))

    # 3. starting deck with an old picture -> stale picture removed on edit
    from pptx.enum.shapes import MSO_SHAPE_TYPE
    sd3 = make_starting_deck(os.path.join(tmp, "start_pic.pptx"), n=2, with_picture=True)
    fp3 = os.path.join(tmp, "p3.json"); json.dump(plan(1), open(fp3, "w", encoding="utf-8"))
    deck3 = os.path.join(tmp, "d3.pptx")
    rc3, txt3 = run("build_deck.py", ["--plan", fp3, "--template", sd3, "--out", deck3])
    prs3 = Presentation(deck3)
    stale_pics = sum(1 for s in prs3.slides for sh in s.shapes
                     if sh.shape_type == MSO_SHAPE_TYPE.PICTURE)
    check("stale_picture_removed", rc3 == 0 and stale_pics == 0,
          "rc=%d stale_pictures=%d" % (rc3, stale_pics))

    print(json.dumps({"name": "template_preservation_test",
                      "checks": len(results), "passed": sum(1 for _, o, _ in results if o),
                      "failed": sum(1 for _, o, _ in results if not o),
                      "items": [{"check": n, "pass": o, "detail": d} for n, o, d in results]},
                     ensure_ascii=False, indent=2))
    return 0 if all(o for _, o, _ in results) else 1


if __name__ == "__main__":
    sys.exit(main())
