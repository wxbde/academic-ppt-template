#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Scaffold a plan.json from an extracted paper skeleton + case constraints.

Fills the deterministic structural fields (case_id, audience, duration,
max_slides, spine best-effort, slide skeleton) and leaves every content field
(claim / points / figures / evidence / notes / qa / omissions) for the LLM to
complete from the actual source. The scaffold intentionally does NOT pass
validate_plan.py until the LLM fills the content — that is the expected
two-phase flow (scaffold -> LLM fills -> validate -> build -> verify).
"""
import json
import os
import re
import sys

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import common  # noqa: E402

DECK_VERSION = "1.0"

AUDIENCE_MAP = [
    (re.compile(r"defense|thesis|viva|\u7b54\u8fa9|\u5b66\u4f4d"), "defense"),
    (re.compile(r"review|referee|reviewer|\u8bc4\u5ba1|\u59d4\u5458|\u57fa\u91d1|\u671f\u520a"), "review"),
    (re.compile(r"group.?meeting|lab.?meeting|\u7ec4\u4f1a|\u5b9e\u9a8c\u5ba4|\u8bfe\u9898\u7ec4"), "group_meeting"),
    (re.compile(r"collaborator|partner|industry|\u5408\u4f5c|\u4f01\u4e1a|\u5de5\u4e1a\u754c"), "collaborator"),
]

# Page skeletons per audience (P.. = page order; each tuple is (title, kind)).
SKELETONS = {
    "defense": [
        ("Problem & motivation", "content"), ("Gap", "content"),
        ("Contribution", "content"), ("Method", "content"),
        ("Difference from prior work", "content"), ("Main result 1", "content"),
        ("Main result 2 / ablation", "content"), ("Limitations", "content"),
        ("Conclusion", "content"),
    ],
    "review": [
        ("Bottom line", "content"), ("Problem & method overview", "content"),
        ("Evidence: main result", "content"), ("Evidence: controls & ablation", "content"),
        ("Evidence: data & setup", "content"), ("Limitations & uncertainty", "content"),
        ("Conclusion & scope", "content"),
    ],
    "group_meeting": [
        ("Goal & scope", "content"), ("Completed work", "content"),
        ("Key result", "content"), ("Blockers", "content"),
        ("Next steps", "content"),
    ],
    "collaborator": [
        ("Shared goal", "content"), ("Progress & milestone", "content"),
        ("Risks & uncertainty", "content"), ("Decision needed", "content"),
        ("Division of work & timeline", "content"),
    ],
    "custom": [
        ("Problem", "content"), ("Method", "content"), ("Results", "content"),
        ("Limitations", "content"), ("Conclusion", "content"),
    ],
}


def normalize_audience(raw):
    s = str(raw or "").lower()
    for pat, key in AUDIENCE_MAP:
        if pat.search(s):
            return key
    return "custom"


def parse_int(value, default):
    return common.clamp_int(value, 1, 10000, default)


def load_constraints(case):
    """Extract audience/duration/max_slides/qa_reserve from a case dict."""
    if isinstance(case, str):
        case = common.load_json(case)
    flat = {}
    def walk(o, p=""):
        if isinstance(o, dict):
            for k, v in o.items():
                walk(v, p + "/" + str(k) if p else str(k))
        elif isinstance(o, list):
            for i, v in enumerate(o):
                walk(v, "%s/%d" % (p, i))
        else:
            flat[p] = o
    walk(case)
    c = {"audience": "", "duration_seconds": 900, "max_slides": 10,
         "qa_reserve_seconds": 180, "language": "en"}
    for key, val in flat.items():
        low = key.lower()
        if low.endswith("audience"):
            c["audience"] = val
        elif low.endswith(("duration_seconds", "time_seconds", "duration", "time", "time_limit")):
            c["duration_seconds"] = parse_int(val, 900)
        elif low.endswith(("max_slides", "slide_count", "slides", "page_limit")):
            c["max_slides"] = parse_int(val, 10)
        elif low.endswith("qa_reserve_seconds"):
            c["qa_reserve_seconds"] = parse_int(val, 180)
        elif low.endswith("language"):
            c["language"] = val
    return c


def _slide(i, title, kind):
    return {
        "index": i, "title": title, "kind": kind,
        "claim": "", "claim_type": "stated_conclusion",
        "evidence_strength": "moderate", "points": [],
        "figures": [], "evidence": [], "notes": "", "transition": "",
        "time_seconds": 0, "qa": [], "backup_for": None,
    }


def scaffold(paper, constraints):
    paper = paper or {}
    audience = normalize_audience(constraints.get("audience"))
    max_slides = constraints.get("max_slides", 10)
    duration = constraints.get("duration_seconds", 900)
    qa_reserve = constraints.get("qa_reserve_seconds", 180)

    title = paper.get("title", constraints.get("title", "Untitled"))
    spine = {
        "research_question": "",
        "method": "",
        "results": [],
        "limitations": [],
    }

    skeleton = SKELETONS.get(audience, SKELETONS["custom"])
    # first page is always the title page; then the skeleton; trim to max_slides
    slides = [_slide(1, title, "title")]
    for k, (t, kind) in enumerate(skeleton, start=2):
        if len(slides) >= max_slides:
            break
        slides.append(_slide(k, t, kind))
    # if still under budget, the last content page doubles as conclusion
    if len(slides) < max_slides:
        slides[-1]["title"] = "Conclusion"
    slides = slides[:max_slides]

    # allocate a rough per-slide time (technical 75s, simple 40s) that sums to
    # the available seconds; the LLM must still tune it to the real content.
    available = max(duration - qa_reserve, 0)
    if slides:
        per = max(int(round(available / len(slides))), 30)
        for s in slides:
            s["time_seconds"] = per

    plan = {
        "case_id": constraints.get("case_id", ""),
        "talk_goal": "",
        "audience": audience,
        "audience_profile": "",
        "title": title,
        "duration_seconds": duration,
        "qa_reserve_seconds": qa_reserve,
        "max_slides": max_slides,
        "source_refs": constraints.get("source_refs", []),
        "spine": spine,
        "slides": slides,
        "backup_slides": [],
        "qa_prep": [],
        "omissions": [],
    }
    return plan


def main(argv):
    if len(argv) < 3:
        print("usage: scaffold_plan.py <paper.json> <case.json> [plan.json]")
        return 2
    paper = common.load_json(argv[1])
    case = common.load_json(argv[2])
    constraints = load_constraints(case)
    constraints["case_id"] = case.get("case_id", case.get("id", ""))
    # source_refs: record paper + template paths from the probe if available
    out = argv[3] if len(argv) > 3 else "plan.json"
    plan = scaffold(paper, constraints)
    common.save_json(out, plan)
    common.log("scaffold plan: %d slides (max %d, %d s, audience=%s)"
               % (len(plan["slides"]), plan["max_slides"],
                  plan["duration_seconds"], plan["audience"]))
    return 0


if __name__ == "__main__":
    sys.exit(main(sys.argv))
