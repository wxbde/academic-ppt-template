#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Chinese-paper test: verify the full pipeline (extract -> validate -> build ->
verify) handles a Chinese-numbered paper (一、引言 / 二、方法), fullwidth
punctuation, and preserves CJK text end to end. This is a different paper type
from the English/ASCII fixtures, per the reliability matrix requirement.
"""
import json
import os
import subprocess
import sys
import tempfile

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(HERE)

PAPER = """# 中文测试论文

摘要：本文提出方法 X，在指标 Y 上取得 12.3 +/- 0.4 个百分点的提升。

一、引言
图 1 展示了主要结果。

二、方法
表 1 列出了消融实验。
方法 X 在指标 Y 上取得 12.3 +/- 0.4 个百分点的提升。
"""


def plan():
    return {
        "case_id": "zh-01", "talk_goal": "汇报方法 X 的效果", "audience": "defense",
        "title": "方法 X 提升指标 Y", "duration_seconds": 600, "qa_reserve_seconds": 120,
        "max_slides": 3,
        "spine": {"research_question": "提升指标 Y", "method": "方法 X",
                  "results": ["12.3 个百分点提升"], "limitations": ["单一指标"]},
        "slides": [
            {"index": 1, "title": "研究目标", "claim": "方法 X 提升指标 Y",
             "claim_type": "stated_conclusion", "evidence_strength": "strong",
             "points": ["方法 X"], "notes": "先讲问题，再介绍方法。",
             "transition": "下面看方法。", "time_seconds": 60,
             "evidence": [{"section": "摘要", "figure_or_table": None, "page": 1,
                           "quote": "方法 X 在指标 Y 上取得 12.3 +/- 0.4 个百分点的提升", "role": "support"}]},
            {"index": 2, "title": "方法", "claim": "方法 X 的消融实验",
             "claim_type": "context", "evidence_strength": "strong",
             "points": ["消融"], "notes": "讲消融设置。",
             "transition": "看结果。", "time_seconds": 60,
             "evidence": [{"section": "方法", "figure_or_table": "表 1", "page": 1,
                           "quote": "表 1 列出了消融实验", "role": "support"}]},
            {"index": 3, "title": "结果", "claim": "方法 X 提升 12.3 个百分点",
             "claim_type": "measurement", "evidence_strength": "strong",
             "points": ["12.3"], "notes": "报主数字并指图。",
             "transition": "", "time_seconds": 60,
             "evidence": [{"section": "方法", "figure_or_table": "图 1", "page": 1,
                           "quote": "在指标 Y 上取得 12.3 +/- 0.4 个百分点的提升", "role": "support"}]},
        ],
        "qa_prep": [
            {"question": "为什么用指标 Y", "answer": ["代表性强"], "slide": 1},
            {"question": "对照是什么", "answer": ["基线"], "slide": 2},
            {"question": "机制如何", "answer": ["步骤"], "slide": 2},
            {"question": "局限", "answer": ["单一指标"], "slide": 3},
        ],
        "omissions": [{"item": "消融细节", "why": "时间", "disposition": "moved_to_backup"}],
    }


def run(script, args):
    p = subprocess.run([sys.executable, os.path.join(HERE, script)] + args,
                       capture_output=True, text=True)
    return p.returncode, (p.stdout or "") + (p.stderr or "")


def main():
    results = []
    tmp = tempfile.mkdtemp(prefix="p2p_zh_")
    paper = os.path.join(tmp, "paper.md")
    with open(paper, "w", encoding="utf-8", newline="\n") as fh:
        fh.write(PAPER)

    def check(name, cond, detail=""):
        results.append((name, bool(cond), detail))

    paper_json = os.path.join(tmp, "paper.json")
    st_json = os.path.join(tmp, "source_text.json")
    rc, txt = run("extract_paper.py", [paper, paper_json, "--source-text", st_json])
    pj = json.load(open(paper_json, encoding="utf-8"))

    check("zh_title_clean", pj.get("title") == "中文测试论文", "title=%r" % pj.get("title"))
    headings = [s.get("heading") for s in pj.get("sections", [])]
    check("zh_sections_detected", "引言" in headings and "方法" in headings,
          "headings=%r" % headings)
    check("zh_figure_caption", any("图 1" in f.get("ref", "") for f in pj.get("figures", [])),
          "figures=%r" % pj.get("figures"))
    check("zh_abstract_clean", pj.get("abstract", "").startswith("本文提出方法"),
          "abstract=%r" % pj.get("abstract", "")[:40])

    # fill plan + validate + build + verify
    plan_path = os.path.join(tmp, "plan.json")
    json.dump(plan(), open(plan_path, "w", encoding="utf-8"))
    rc_v, txt_v = run("validate_plan.py", [plan_path, "--source-text", st_json,
                                           "--duration", "600", "--max-slides", "3"])
    check("zh_validate", rc_v == 0, "rc=%d %s" % (rc_v, txt_v[-150:]))

    deck = os.path.join(tmp, "deck.pptx")
    rc_b, txt_b = run("build_deck.py", ["--plan", plan_path, "--out", deck])
    cjk_preserved = False
    if rc_b == 0:
        try:
            from pptx import Presentation
            prs = Presentation(deck)
            all_text = "\n".join(sh.text_frame.text for s in prs.slides for sh in s.shapes
                                 if getattr(sh, "has_text_frame", False))
            cjk_preserved = ("方法 X 提升指标 Y" in all_text) and ("12.3" in all_text)
        except Exception:
            cjk_preserved = False
    check("zh_build_cjk_preserved", rc_b == 0 and cjk_preserved,
          "build_rc=%d cjk=%s" % (rc_b, cjk_preserved))

    rc_f, txt_f = run("verify_deck.py", ["--plan", plan_path, "--deck", deck,
                                         "--evidence-map", os.path.join(tmp, "evidence_map.json"),
                                         "--notes", os.path.join(tmp, "speaker_notes.md")])
    check("zh_verify", rc_f == 0, "verify_rc=%d %s" % (rc_f, txt_f[-150:]))

    print(json.dumps({"name": "chinese_paper_test",
                      "checks": len(results), "passed": sum(1 for _, o, _ in results if o),
                      "failed": sum(1 for _, o, _ in results if not o),
                      "items": [{"check": n, "pass": o, "detail": d} for n, o, d in results]},
                     ensure_ascii=False, indent=2))
    return 0 if all(o for _, o, _ in results) else 1


if __name__ == "__main__":
    sys.exit(main())
