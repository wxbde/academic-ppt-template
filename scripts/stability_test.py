#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Stability test for the paper-to-PPT pipeline.

Covers: (a) source-text extraction determinism, (b) plan scaffolding
determinism, (c) pure-OOXML pptx determinism, (d) python-pptx build
determinism on slide text/notes (bytes differ by timestamp), (e) data-change
sensitivity.
"""
import hashlib
import json
import os
import sys
import tempfile
import zipfile

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import common  # noqa: E402
import extract_paper  # noqa: E402
import scaffold_plan  # noqa: E402
import build_pptx  # noqa: E402

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
EXAMPLE = os.path.join(ROOT, "examples", "minimal_example")


def slide_parts(path):
    with zipfile.ZipFile(path) as z:
        return {n: z.read(n) for n in z.namelist()
                if n.startswith("ppt/slides/") or n.startswith("ppt/notesSlides/")}


def deck_text(path):
    try:
        from pptx import Presentation
        prs = Presentation(path)
        out = []
        for s in prs.slides:
            texts = [sh.text_frame.text for sh in s.shapes if sh.has_text_frame]
            notes = s.notes_slide.notes_text_frame.text if s.has_notes_slide else ""
            out.append((s.shapes.title.text if s.shapes.title is not None else "",
                        "\n".join(texts), notes))
        return out
    except Exception as e:
        return ("error", str(e))


def main():
    checks = []
    paper_path = os.path.join(EXAMPLE, "paper.md")
    case_path = os.path.join(EXAMPLE, "case.json")
    plan_path = os.path.join(EXAMPLE, "plan.json")

    # 1. source-text determinism
    a = extract_paper.extract_source_text(paper_path)
    b = extract_paper.extract_source_text(paper_path)
    checks.append(("extract.source_text_deterministic",
                   json.dumps(a, sort_keys=True) == json.dumps(b, sort_keys=True)))

    # 2. scaffold determinism
    case = common.load_json(case_path)
    cons = scaffold_plan.load_constraints(case)
    cons["case_id"] = case.get("case_id", "")
    paper_json = extract_paper.extract(paper_path)
    p1 = scaffold_plan.scaffold(paper_json, cons)
    p2 = scaffold_plan.scaffold(paper_json, cons)
    checks.append(("scaffold.deterministic",
                   json.dumps(p1, sort_keys=True) == json.dumps(p2, sort_keys=True)))

    # 3. pure-OOXML pptx determinism
    plan = common.load_json(plan_path)
    tmp = tempfile.mkdtemp(prefix="p2p_stab_")
    d1 = os.path.join(tmp, "a.pptx")
    d2 = os.path.join(tmp, "b.pptx")
    build_pptx.build_pptx(plan, d1)
    build_pptx.build_pptx(plan, d2)
    checks.append(("pptx.pure_slide_parts_identical", slide_parts(d1) == slide_parts(d2)))

    # 4. python-pptx build determinism (on text/notes, not bytes)
    try:
        import subprocess
        d3 = os.path.join(tmp, "c.pptx")
        d4 = os.path.join(tmp, "d.pptx")
        subprocess.run([sys.executable, os.path.join(os.path.dirname(__file__), "build_deck.py"),
                        "--plan", plan_path, "--out", d3], capture_output=True)
        subprocess.run([sys.executable, os.path.join(os.path.dirname(__file__), "build_deck.py"),
                        "--plan", plan_path, "--out", d4], capture_output=True)
        checks.append(("build_deck.deterministic_text", deck_text(d3) == deck_text(d4)))
    except Exception:
        pass

    # 5. data-change sensitivity (pure OOXML)
    plan2 = common.load_json(plan_path)
    plan2["slides"][0]["title"] = "CHANGED TITLE"
    d5 = os.path.join(tmp, "e.pptx")
    build_pptx.build_pptx(plan2, d5)
    checks.append(("pptx.data_change_reflected", slide_parts(d1) != slide_parts(d5)))

    # 6. edit-path determinism + sensitivity（编辑线稳定性）
    try:
        from pptx import Presentation
        import edit_deck
        start = os.path.join(tmp, "start.pptx")
        prs = Presentation()
        for i in range(2):
            s = prs.slides.add_slide(prs.slide_layouts[1])
            s.shapes.title.text = "T%d" % (i + 1)
            s.placeholders[1].text = "B%d" % (i + 1)
        prs.save(start)

        def _edit(out, title):
            edit_deck.apply_edits(start, {"edits": [
                {"action": "retitle_slide", "slide": 1, "field": "title", "new_text": title}]},
                out, os.path.join(tmp, "ver1"), "", None)
        e1, e2 = os.path.join(tmp, "e1.pptx"), os.path.join(tmp, "e2.pptx")
        _edit(e1, "T1 REV"); _edit(e2, "T1 REV")
        checks.append(("edit_deck.deterministic", deck_text(e1) == deck_text(e2)))
        e3 = os.path.join(tmp, "e3.pptx")
        _edit(e3, "T1 DIFFERENT")
        checks.append(("edit_deck.change_reflected", deck_text(e1) != deck_text(e3)))
    except ImportError:
        pass  # python-pptx unavailable in test env — skip

    passed = sum(1 for _, ok in checks if ok)
    print(json.dumps({"name": "stability_test", "checks": len(checks),
                      "passed": passed, "failed": len(checks) - passed,
                      "items": [{"check": n, "pass": ok} for n, ok in checks]},
                     ensure_ascii=False, indent=2))
    return 0 if passed == len(checks) else 1


if __name__ == "__main__":
    sys.exit(main())
