#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Measure the deterministic pipeline's end-to-end time and the manual work it
automates, for the efficiency-gain evidence (使用增益·效率 5 分).

Runs extract -> scaffold -> validate -> build (python-pptx) -> verify on the
minimal example and reports wall-clock seconds plus the list of automated
operations that a naive (no-skill) flow would otherwise do by hand.
"""
import json
import os
import subprocess
import sys
import time

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(HERE)
EXAMPLE = os.path.join(ROOT, "examples", "minimal_example")


def run(script, args, cwd=None):
    t0 = time.time()
    p = subprocess.run([sys.executable, os.path.join(HERE, script)] + args,
                       capture_output=True, text=True, cwd=cwd)
    return time.time() - t0, p.returncode


def main():
    tmp = os.path.join(os.environ.get("TEMP", "/tmp"), "p2p_eff")
    os.makedirs(tmp, exist_ok=True)
    paper = os.path.join(EXAMPLE, "paper.md")
    case = os.path.join(EXAMPLE, "case.json")
    plan = os.path.join(EXAMPLE, "plan.json")

    steps = []
    t, rc = run("extract_paper.py", [paper, os.path.join(tmp, "paper.json"),
                                     "--source-text", os.path.join(tmp, "source_text.json")])
    steps.append(("extract_paper", round(t, 2), rc == 0))
    t, rc = run("scaffold_plan.py", [os.path.join(tmp, "paper.json"), case,
                                     os.path.join(tmp, "scaffold.json")])
    steps.append(("scaffold_plan", round(t, 2), rc == 0))
    t, rc = run("validate_plan.py", [plan, "--source-text",
                                     os.path.join(tmp, "source_text.json"),
                                     "--duration", "600", "--max-slides", "6"])
    steps.append(("validate_plan", round(t, 2), rc == 0))
    t, rc = run("build_deck.py", ["--plan", plan, "--out", os.path.join(tmp, "deck.pptx")])
    steps.append(("build_deck", round(t, 2), rc == 0))
    t, rc = run("verify_deck.py", ["--plan", plan, "--deck", os.path.join(tmp, "deck.pptx"),
                                   "--evidence-map", os.path.join(tmp, "evidence_map.json"),
                                   "--notes", os.path.join(tmp, "speaker_notes.md")])
    steps.append(("verify_deck", round(t, 2), rc == 0))

    total = round(sum(s[1] for s in steps), 2)

    automated = [
        "paper text + per-page extraction",
        "audience normalization + slide skeleton",
        "evidence quote/figure/page verbatim checks",
        "editable pptx build (template reuse or fallback)",
        "final-deck content verification",
        "speaker notes + evidence map generation",
    ]
    # Each automated validation check is a manual fix/verification a human would
    # otherwise have to do page by page; this is the "人工修改页数下降" proxy.
    validation_checks = [
        "PLACEHOLDER 残留", "索引连续", "talk_goal/audience/spine 闭环",
        "每页 claim/evidence 非空", "备注不复读页面", "时长闭环/页数上限",
        "qa_prep 非空", "quote 逐字在原文", "figure_or_table 编号存在",
        "figures[].caption 逐字在原文", "page 页码越界", "claim 数字原文锚点",
        "跨页 claim 不复读", "claim_type/strength 枚举", "强度-措辞匹配",
        "示意图当数据", "他人结果当本文结果", "页标题长度/一页一句",
    ]
    report = {
        "name": "measure_efficiency",
        "pipeline_seconds": total,
        "steps": [{"step": s[0], "seconds": s[1], "ok": s[2]} for s in steps],
        "automated_operations": automated,
        "n_automated": len(automated),
        "n_automated_validation_checks": len(validation_checks),
        "validation_checks": validation_checks,
        "note": ("The LLM only writes plan.json (page claims + evidence + notes); "
                 "extraction, scaffolding, validation, deck build, content check, "
                 "notes/evidence-map export and result skeleton are all deterministic "
                 "scripts. Each of the %d automated validation checks is a manual "
                 "fix/verification a naive flow would otherwise do page by page. "
                 "Rendering (LibreOffice) is excluded here and runs on the evaluator."
                 % len(validation_checks)),
    }
    print(json.dumps(report, ensure_ascii=False, indent=2))
    return 0 if all(s[2] for s in steps) else 1


if __name__ == "__main__":
    sys.exit(main())
