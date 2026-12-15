#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Baseline comparison: quantify the gain of the skill's plan.json over a
naive "paste each section into a slide" baseline on 8 dimensions.

The naive baseline is generated deterministically from the paper skeleton
(the exact anti-pattern the challenge names: no one-sentence claim, no
evidence, no speaker notes, no time closure, no QA prep, no trade-off record).
"""
import json
import os
import re
import sys

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import common  # noqa: E402


def naive_plan(paper, constraints):
    slides = [{"index": 1, "title": paper.get("title", "Untitled"),
               "claim": paper.get("title", ""), "points": [],
               "evidence": [], "notes": "", "time_seconds": 0}]
    i = 2
    for sec in paper.get("sections") or []:
        text = (sec.get("text") or "").strip()
        if not text:
            continue
        sentences = [s.strip() for s in re.split(r"(?<=[.!?])\s+", text) if s.strip()]
        slides.append({
            "index": i, "title": sec.get("heading") or "Section",
            "claim": sentences[0] if sentences else "",
            "points": sentences[1:6],
            "evidence": [], "notes": "", "time_seconds": 0,
        })
        i += 1
    return {
        "case_id": constraints.get("case_id", ""),
        "talk_goal": "", "audience": constraints.get("audience", "review"),
        "duration_seconds": constraints.get("duration_seconds", 900),
        "qa_reserve_seconds": constraints.get("qa_reserve_seconds", 180),
        "max_slides": constraints.get("max_slides", 10),
        "spine": {"research_question": "", "method": "",
                  "results": [], "limitations": []},
        "slides": slides, "qa_prep": [], "omissions": [],
    }


def score(plan):
    slides = plan.get("slides") or []
    n = len(slides)
    spine = plan.get("spine") or {}
    d = {}
    d["claim_present"] = (sum(1 for s in slides if (s.get("claim") or "").strip()) / n
                          if n else 0.0)
    d["evidence_coverage"] = (sum(1 for s in slides if s.get("evidence")) / n if n else 0.0)
    d["notes_present"] = (sum(1 for s in slides if (s.get("notes") or "").strip()) / n
                          if n else 0.0)
    d["spine_complete"] = 1.0 if (spine.get("research_question") and spine.get("method")
                                  and spine.get("results") and spine.get("limitations")) else 0.0
    avail = max((plan.get("duration_seconds") or 0) - (plan.get("qa_reserve_seconds") or 0), 0)
    total = sum(s.get("time_seconds") or 0 for s in slides)
    d["time_closure"] = 1.0 if (avail > 0 and total <= avail) else 0.0
    limit = plan.get("max_slides")
    d["slide_count_compliance"] = 1.0 if (not limit or n <= int(limit)) else 0.0
    d["qa_prep_present"] = 1.0 if plan.get("qa_prep") else 0.0
    d["omissions_present"] = 1.0 if plan.get("omissions") else 0.0
    return d


def main(argv):
    if len(argv) < 3:
        print("usage: baseline_compare.py <paper.json> <plan.json> [case.json]")
        return 2
    paper = common.load_json(argv[1])
    plan = common.load_json(argv[2])
    constraints = {}
    if len(argv) > 3:
        import scaffold_plan
        constraints = scaffold_plan.load_constraints(common.load_json(argv[3]))
    naive = naive_plan(paper, constraints)
    ns = score(naive)
    ss = score(plan)
    dims = sorted(ns.keys())
    gain = {k: round(ss[k] - ns[k], 3) for k in dims}
    report = {
        "name": "baseline_compare",
        "dimensions": dims,
        "naive": ns,
        "skill": ss,
        "gain": gain,
        "summary": {
            "naive_mean": round(sum(ns.values()) / len(dims), 3),
            "skill_mean": round(sum(ss.values()) / len(dims), 3),
            "mean_gain": round(sum(gain.values()) / len(dims), 3),
        },
    }
    common.save_json("baseline_compare.json", report)
    print(json.dumps(report, ensure_ascii=False, indent=2))
    return 0


if __name__ == "__main__":
    sys.exit(main(sys.argv))
