#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Exception-handling tests: each of the six failure classes named in the
challenge is triggered artificially and the skill's honest degradation is
verified (graceful partial output / explicit diagnosis, never a silent crash
or a fake "success").
"""
import json
import os
import subprocess
import sys
import tempfile

HERE = os.path.dirname(os.path.abspath(__file__))


def run(script, args, cwd=None):
    p = subprocess.run([sys.executable, os.path.join(HERE, script)] + args,
                       capture_output=True, text=True, cwd=cwd)
    return p.returncode, (p.stdout or "") + (p.stderr or "")


def base_plan():
    return {
        "case_id": "exc-01", "talk_goal": "g", "audience": "review",
        "title": "T", "duration_seconds": 600, "qa_reserve_seconds": 120,
        "max_slides": 3,
        "spine": {"research_question": "Q", "method": "M",
                  "results": ["R"], "limitations": ["L"]},
        "slides": [
            {"index": 1, "title": "T1", "claim": "C1", "notes": "N1",
             "time_seconds": 100,
             "evidence": [{"section": "1", "figure_or_table": None, "page": 1,
                           "quote": "q1", "role": "support"}]},
            {"index": 2, "title": "T2", "claim": "C2", "notes": "N2",
             "time_seconds": 100,
             "evidence": [{"section": "2", "figure_or_table": None, "page": 2,
                           "quote": "q2", "role": "support"}]},
            {"index": 3, "title": "T3", "claim": "C3", "notes": "N3",
             "time_seconds": 100,
             "evidence": [{"section": "3", "figure_or_table": None, "page": 3,
                           "quote": "q3", "role": "support"}]},
        ],
        "qa_prep": [{"question": "Q1", "answer": ["a"]}],
        "omissions": [{"item": "x", "why": "y", "disposition": "dropped"}],
    }


def main():
    results = []
    tmp = tempfile.mkdtemp(prefix="p2p_exc_")

    def check(name, condition, detail=""):
        results.append((name, bool(condition), detail))

    # 1. slide-count exceeded -> validate_plan fails with explicit message
    p = base_plan(); p["max_slides"] = 2
    fp = os.path.join(tmp, "over.json"); json.dump(p, open(fp, "w", encoding="utf-8"))
    rc, txt = run("validate_plan.py", [fp])
    check("slide_count_exceeded", rc != 0 and "exceed max_slides" in txt, txt[-120:])

    # 2. missing figure image -> build succeeds, verify_deck diagnoses honestly
    p = base_plan()
    p["slides"][1]["figures"] = [{"id": "Fig. 1", "page": 2,
                                  "image_path": "figures/missing.png"}]
    p["slides"][1]["evidence"].append({"section": "2", "figure_or_table": "Fig. 1",
                                       "page": 2, "quote": "q2", "role": "support"})
    fp = os.path.join(tmp, "missing_fig.json"); json.dump(p, open(fp, "w", encoding="utf-8"))
    deck = os.path.join(tmp, "mf.pptx")
    rc, txt = run("build_deck.py", ["--plan", fp, "--out", deck])
    built = rc == 0 and os.path.exists(deck)
    rc2, txt2 = run("verify_deck.py", ["--plan", fp, "--deck", deck])
    check("missing_figure_graceful", built and rc2 != 0 and
          ("picture shape is mounted" in txt2 or "no picture shape" in txt2),
          "build_rc=%d verify_rc=%d" % (rc, rc2))

    # 3. unextractable / encrypted-like PDF -> empty source text, no crash
    garbage = os.path.join(tmp, "garbage.pdf")
    open(garbage, "wb").write(b"not a real pdf, encrypted or binary junk")
    sys.path.insert(0, HERE)
    import extract_paper
    st = extract_paper.extract_source_text(garbage)
    check("unextractable_pdf_honest", st["text"] == "" and st["pages"] == [],
          "text=%r pages=%d" % (st["text"][:30], len(st.get("pages", []))))

    # 4. insufficient template placeholders -> build_deck still emits title+claim
    #    via fallback text boxes (blank-layout template built by pure OOXML);
    #    content must not be silently dropped.
    import build_pptx
    blank_tpl = os.path.join(tmp, "blank.pptx")
    build_pptx.build_pptx(base_plan(), blank_tpl)  # pure-OOXML blank layout
    p = base_plan()
    fp = os.path.join(tmp, "blank_tpl.json"); json.dump(p, open(fp, "w", encoding="utf-8"))
    deck2 = os.path.join(tmp, "bt.pptx")
    rc, txt = run("build_deck.py", ["--plan", fp, "--template", blank_tpl, "--out", deck2])
    content_kept = False
    if rc == 0 and os.path.exists(deck2):
        try:
            from pptx import Presentation
            prs = Presentation(deck2)
            all_text = "\n".join(
                sh.text_frame.text for s in prs.slides for sh in s.shapes
                if getattr(sh, "has_text_frame", False))
            content_kept = ("T1" in all_text and "C1" in all_text)
        except Exception:
            content_kept = False
    check("insufficient_placeholder_fallback", rc == 0 and content_kept,
          "build_rc=%d content_kept=%s" % (rc, content_kept))

    # 5. missing font in theme -> pure OOXML still produces a valid deck
    import common
    p = base_plan()
    d3 = os.path.join(tmp, "font.pptx")
    theme = {"latin": "NonexistentFontXYZ", "ea": "NonexistentFontXYZ"}
    build_pptx.build_pptx(p, d3, theme=theme)
    check("missing_font_graceful", os.path.exists(d3) and common.sha256_of(d3),
          "built=%s" % os.path.exists(d3))

    # 6. renderer missing -> render_preview reports honest unavailable status
    import render_preview
    d4 = os.path.join(tmp, "d4.pptx")
    build_pptx.build_pptx(base_plan(), d4)
    r = render_preview.render(d4, os.path.join(tmp, "preview"))
    check("renderer_missing_honest", r["status"] == "unavailable" and not r["pdf"],
          "status=%s message=%s" % (r["status"], r.get("message", "")[:40]))

    passed = sum(1 for _, ok, _ in results if ok)
    print(json.dumps({"name": "exception_test", "checks": len(results),
                      "passed": passed, "failed": len(results) - passed,
                      "items": [{"check": n, "pass": ok, "detail": d}
                                for n, ok, d in results]},
                     ensure_ascii=False, indent=2))
    return 0 if passed == len(results) else 1


if __name__ == "__main__":
    sys.exit(main())
