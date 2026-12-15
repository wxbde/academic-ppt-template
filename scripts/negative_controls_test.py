#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Negative-control tests: prove validate_plan.py actually catches each class
of broken plan, and that a clean plan passes. Run from anywhere; writes temp
files under the system temp dir.
"""
import copy
import json
import os
import subprocess
import sys
import tempfile

HERE = os.path.dirname(os.path.abspath(__file__))
VALIDATE = os.path.join(HERE, "validate_plan.py")


def base_plan():
    return {
        "case_id": "case-01",
        "talk_goal": "让评审认可结论与证据强度一致",
        "audience": "review",
        "title": "Demo talk",
        "duration_seconds": 600,
        "qa_reserve_seconds": 120,
        "max_slides": 3,
        "spine": {"research_question": "Q", "method": "M",
                  "results": ["R1"], "limitations": ["L1"]},
        "slides": [
            {"index": 1, "title": "Title page", "claim": "C1", "notes": "口语讲稿 N1",
             "time_seconds": 100,
             "evidence": [{"section": "1", "figure_or_table": None, "page": 1,
                           "quote": "q1", "role": "support"}]},
            {"index": 2, "title": "Method", "claim": "C2", "notes": "口语讲稿 N2",
             "time_seconds": 100,
             "evidence": [{"section": "2", "figure_or_table": None, "page": 2,
                           "quote": "q2", "role": "support"}]},
            {"index": 3, "title": "Conclusion", "claim": "C3", "notes": "口语讲稿 N3",
             "time_seconds": 100,
             "evidence": [{"section": "3", "figure_or_table": None, "page": 3,
                           "quote": "q3", "role": "support"}]},
        ],
        "qa_prep": [{"question": "Q1", "answer": ["a"]}],
        "omissions": [{"item": "x", "why": "y", "disposition": "dropped"}],
    }


SOURCE = {"text": "section 1 q1 section 2 q2 section 3 q3 Fig. 1 shows the main result",
          "pages": [{"page": 1, "text": "section 1 q1"},
                    {"page": 2, "text": "section 2 q2 Fig. 1 shows the main result"},
                    {"page": 3, "text": "section 3 q3"}]}


def run_validate(plan_path, source_text=None, extra=None):
    cmd = [sys.executable, VALIDATE, plan_path]
    if source_text:
        cmd += ["--source-text", source_text]
    if extra:
        cmd += extra
    proc = subprocess.run(cmd, capture_output=True, text=True)
    return proc.returncode, (proc.stdout or "") + (proc.stderr or "")


def _fig_caption_missing(d):
    d["slides"][1]["figures"] = [{"id": "Fig. 1", "page": 2, "caption": "NOT_IN_SOURCE_CAPTION_XYZ"}]
    d["slides"][1]["evidence"].append({"section": "2", "figure_or_table": "Fig. 1",
                                       "page": 2, "quote": "q2", "role": "support"})
    return d


def broken_variants():
    out = []
    # (name, mutate_fn, expected_fragment)
    out.append(("placeholder", lambda d: d.update({"title": "PLACEHOLDER_x"}), "PLACEHOLDER"))
    out.append(("missing_claim", lambda d: d["slides"][0].update({"claim": ""}), "missing claim"))
    out.append(("empty_evidence", lambda d: d["slides"][0].update({"evidence": []}), "non-empty evidence"))
    out.append(("bad_role", lambda d: d["slides"][0]["evidence"][0].update({"role": "wrong"}), "role invalid"))
    out.append(("quote_not_in_source", lambda d: d["slides"][0]["evidence"][0].update({"quote": "NOT_IN_SOURCE_XYZ"}), "quote not found"))
    out.append(("figure_not_in_source", lambda d: d["slides"][0]["evidence"][0].update({"figure_or_table": "Fig. 99"}), "figure_or_table not found"))
    out.append(("page_out_of_range", lambda d: d["slides"][0]["evidence"][0].update({"page": 99}), "out of range"))
    out.append(("figure_caption_not_in_source", _fig_caption_missing, "caption not found"))
    out.append(("notes_repeat", lambda d: d["slides"][0].update({"notes": "C1"}), "notes repeat"))
    out.append(("cross_page_dup_claim", lambda d: d["slides"][1].update({"claim": "C1"}), "claim repeats"))
    out.append(("time_exceeds", lambda d: d.update({"duration_seconds": 100, "qa_reserve_seconds": 0}), "exceeds"))
    out.append(("bad_indices", lambda d: d["slides"][1].update({"index": 5}), "continuous"))
    out.append(("missing_goal", lambda d: d.update({"talk_goal": ""}), "talk_goal"))
    out.append(("bad_audience", lambda d: d.update({"audience": "unknown_type"}), "audience invalid"))
    out.append(("missing_spine", lambda d: d.update({"spine": {}}), "spine"))
    out.append(("empty_qa", lambda d: d.update({"qa_prep": []}), "qa_prep"))
    out.append(("too_many_slides", lambda d: d.update({"max_slides": 1}), "exceed max_slides"))
    out.append(("bad_claim_type", lambda d: d["slides"][0].update({"claim_type": "wrong"}), "claim_type invalid"))

    def _redraw_no_data(d):
        d["slides"][0]["figures"] = [{"id": "Fig. 1", "kind": "redraw", "caption": "fig caption"}]
        return d
    out.append(("redraw_without_data", _redraw_no_data, "redraw figure must carry data"))

    def _bad_figure_kind(d):
        d["slides"][0]["figures"] = [{"id": "Fig. 1", "kind": "badkind", "caption": "fig caption"}]
        return d
    out.append(("bad_figure_kind", _bad_figure_kind, "figure kind invalid"))
    return out


def main():
    failures = []
    tmp = tempfile.mkdtemp(prefix="p2p_neg_")

    # 1. clean plan passes
    p = os.path.join(tmp, "clean.json")
    json.dump(base_plan(), open(p, "w", encoding="utf-8"))
    rc, text = run_validate(p)
    if rc != 0:
        failures.append("clean plan should pass but failed: %s" % text[-300:])

    # 2. clean plan with source-text passes (quotes/figure/page all valid)
    src = os.path.join(tmp, "source.json")
    json.dump(SOURCE, open(src, "w", encoding="utf-8"))
    rc, text = run_validate(p, source_text=src)
    if rc != 0:
        failures.append("clean plan+source should pass: %s" % text[-300:])

    # 3. each broken variant must fail with its expected fragment
    for name, mutate, frag in broken_variants():
        d = base_plan()
        mutate(d)
        fp = os.path.join(tmp, name + ".json")
        json.dump(d, open(fp, "w", encoding="utf-8"))
        # quote/figure/page/caption variants need source text to trigger their check
        use_src = src if name in ("quote_not_in_source", "figure_not_in_source",
                                  "page_out_of_range", "figure_caption_not_in_source") else None
        rc, text = run_validate(fp, source_text=use_src)
        if rc == 0:
            failures.append("%s: should FAIL but passed" % name)
        elif frag.lower() not in text.lower():
            failures.append("%s: failed but not on expected fragment %r" % (name, frag))

    # 4. claim number with no verbatim anchor -> non-blocking WARNING (caught, not silent)
    d = base_plan()
    d["slides"][0]["claim"] = "C1 improves by 42.7 units"
    fp = os.path.join(tmp, "unanchored_number.json")
    json.dump(d, open(fp, "w", encoding="utf-8"))
    rc, text = run_validate(fp, source_text=src)
    if rc != 0:
        failures.append("unanchored_number: should WARN (exit 0) but failed")
    elif "rewrite/fabrication risk" not in text:
        failures.append("unanchored_number: warning fragment not emitted")

    # 5. schematic-as-data and other-work-as-ours -> non-blocking WARNING heuristics
    #    (these heuristics read claim+quote directly, so no --source-text is needed)
    d = base_plan()
    d["slides"][0].update({"claim_type": "measurement", "claim": "Our pipeline overview"})
    d["slides"][0]["evidence"][0].update({"quote": "schematic overview of our pipeline"})
    fp = os.path.join(tmp, "schematic_as_data.json")
    json.dump(d, open(fp, "w", encoding="utf-8"))
    rc, text = run_validate(fp)
    if rc != 0:
        failures.append("schematic_as_data: should WARN (exit 0) but failed: %s" % text[-200:])
    elif "schematic, not data" not in text:
        failures.append("schematic_as_data: warning fragment not emitted: %s" % text[-200:])

    d = base_plan()
    d["slides"][0].update({"claim_type": "measurement", "claim": "Our method improves X"})
    d["slides"][0]["evidence"][0].update({"quote": "Previous work found X"})
    fp = os.path.join(tmp, "other_work_as_ours.json")
    json.dump(d, open(fp, "w", encoding="utf-8"))
    rc, text = run_validate(fp)
    if rc != 0:
        failures.append("other_work_as_ours: should WARN (exit 0) but failed: %s" % text[-200:])
    elif "他人结果" not in text:
        failures.append("other_work_as_ours: warning fragment not emitted: %s" % text[-200:])

    # 6. edit_deck negative controls（编辑白名单/版本回退）
    edit_checks = 0
    try:
        import edit_deck as _ed
        from pptx import Presentation as _Prs
        deck = os.path.join(tmp, "start.pptx")
        _prs = _Prs()
        for i in range(2):
            s = _prs.slides.add_slide(_prs.slide_layouts[1])
            s.shapes.title.text = "Claim %d" % (i + 1)
            s.placeholders[1].text = "Body %d" % (i + 1)
        _prs.save(deck)

        sheet = {"edits": [
            {"action": "retitle_slide", "slide": 1, "field": "title", "new_text": "Claim 1 REV"},
            {"action": "change_number", "slide": 1, "field": "body", "new_text": "9.9",
             "source_quote": "not in source"},
        ]}
        vdir = os.path.join(tmp, "versions")
        res = _ed.apply_edits(deck, sheet, os.path.join(tmp, "edited.pptx"), vdir,
                              "the paper has Body 1", os.path.join(tmp, "vlog.json"))
        edit_checks += 1
        if not any(a["action"] == "retitle_slide" for a in res["applied"]):
            failures.append("edit_deck: retitle_slide should apply")
        edit_checks += 1
        if not any(r["action"] == "change_number" for r in res["rejected"]):
            failures.append("edit_deck: change_number should be rejected")
        # rollback restores original title
        rb = _ed.rollback(os.path.join(tmp, "vlog.json"), vdir, 1, os.path.join(tmp, "rolled.pptx"))
        edit_checks += 1
        if rb["status"] != "success":
            failures.append("edit_deck: rollback should succeed")
        else:
            st = _ed.extract_structure(os.path.join(tmp, "rolled.pptx"))
            if st["slides"][0]["title"] != "Claim 1":
                failures.append("edit_deck: rollback should restore original title")
        # text edit preserves slide count / master (只改文本不动版式)
        st_after = _ed.extract_structure(os.path.join(tmp, "edited.pptx"))
        edit_checks += 1
        if len(st_after["slides"]) != 2:
            failures.append("edit_deck: text edit should keep slide count")
        # 只改目标页：改第 1 页后第 2 页内容必须原样（改 A 页不动 B 页）
        edit_checks += 1
        if st_after["slides"][1]["title"] != "Claim 2" or st_after["slides"][1]["body"] != "Body 2":
            failures.append("edit_deck: editing slide 1 must not change slide 2")
        # 母版/版式保留：slide_layouts 名与页数不变
        edit_checks += 1
        if res.get("master_layout_preserved") is not True:
            failures.append("edit_deck: master/layout should be preserved")
        edit_checks += 1
        if res.get("touched_slides") != [1]:
            failures.append("edit_deck: only slide 1 should be touched, got %s" % res.get("touched_slides"))
    except ImportError:
        pass  # python-pptx unavailable in test env — skip gracefully

    # 7. verify_export negative controls（导出页数对齐 + 每页标题存在）
    export_checks = 0
    try:
        from fpdf import FPDF
        import verify_export as _ve
        pdf = os.path.join(tmp, "export.pdf")
        fp = FPDF()
        fp.add_page(); fp.set_font("Helvetica", size=14); fp.cell(text="Page one hello")
        fp.add_page(); fp.set_font("Helvetica", size=14); fp.cell(text="Page two world")
        fp.output(pdf)
        # 2 页 PDF，预期 1 页 → page_count fail
        r = _ve.verify(pdf, [{"index": 1, "title": "hello"}])
        export_checks += 1
        if not any(c["check"] == "page_count" and c["status"] == "fail" for c in r["checks"]):
            failures.append("verify_export: page-count mismatch should fail")
        # 2 页 PDF，第 2 页标题不在导出件 → text presence fail
        r2 = _ve.verify(pdf, [{"index": 1, "title": "hello"}, {"index": 2, "title": "NOT_IN_PDF_XYZ"}])
        export_checks += 1
        if not any(c["check"] == "page_text_presence" and c["status"] == "fail" for c in r2["checks"]):
            failures.append("verify_export: missing title should fail")
        # 2 页 PDF，标题均在 → ok
        r3 = _ve.verify(pdf, [{"index": 1, "title": "hello"}, {"index": 2, "title": "world"}])
        export_checks += 1
        if r3["status"] == "fail":
            failures.append("verify_export: present titles should pass")
    except ImportError:
        pass  # fpdf unavailable in test env — skip gracefully

    total_checks = 2 + len(broken_variants()) + 1 + 2 + edit_checks + export_checks
    print(json.dumps({
        "name": "negative_controls_test",
        "checks": total_checks,
        "passed": total_checks - len(failures),
        "failed": len(failures),
        "failures": failures,
    }, ensure_ascii=False, indent=2))
    return 1 if failures else 0


if __name__ == "__main__":
    sys.exit(main())
