#!/usr/bin/env python3
"""Generate a complete result.json skeleton from plan.json (+ optional case.json output_contract).

Usage:
  python make_result.py --plan work/plan.json [--case /input/case.json] --out result.json [--status success]

Produces result.json with case_id, status, summary, deliverables, sources, uncertainty, limits,
assumptions, change_log, plus EVERY field named in case.json.output_contract (guessed value where
the name maps to a known artifact, otherwise null for the agent to fill). Exit non-zero on failure.
"""
import argparse
import json
import os
import sys


def text_of(value):
    return "" if value is None else str(value)


def guess_value(field, plan):
    f = field.lower()
    if f == "case_id":
        return text_of(plan.get("case_id"))
    if "audience" in f:
        return plan.get("audience")
    if "duration" in f or "time" in f:
        return plan.get("duration_seconds")
    if "goal" in f or "title" in f:
        return text_of(plan.get("talk_goal") or plan.get("title"))
    if any(k in f for k in ("deck", "slide", "ppt", "presentation")):
        return "deck.pptx"
    if any(k in f for k in ("note", "speaker", "script")):
        return "speaker_notes.md"
    if any(k in f for k in ("evidence", "map", "trace")):
        return "evidence_map.json"
    if any(k in f for k in ("preview", "render", "pdf", "png", "image")):
        return "preview/"
    if "plan" in f:
        return "plan.json"
    return None


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--plan", required=True)
    ap.add_argument("--case", default=None)
    ap.add_argument("--out", required=True)
    ap.add_argument("--status", default="success")
    args = ap.parse_args()

    with open(args.plan, "r", encoding="utf-8-sig") as fh:
        plan = json.load(fh)

    output_contract_fields = []
    case_id = text_of(plan.get("case_id"))
    if args.case and os.path.exists(args.case):
        with open(args.case, "r", encoding="utf-8-sig") as fh:
            case = json.load(fh)
        # case.json is the authoritative input for the case identifier.
        cid = text_of(case.get("case_id") or case.get("id"))
        if cid:
            case_id = cid
        oc = case.get("output_contract")
        if isinstance(oc, dict):
            output_contract_fields = list(oc.keys())
        elif isinstance(oc, list):
            output_contract_fields = [str(x) for x in oc if isinstance(x, str)]

    n_slides = len(plan.get("slides") or [])
    audience = plan.get("audience")
    result = {
        "case_id": case_id,
        "status": args.status,
        "summary": f"已生成 {n_slides} 页可编辑汇报（听众={audience}），附讲稿、证据映射与渲染预览",
        "deliverables": {
            "deck": "deck.pptx",
            "speaker_notes": "speaker_notes.md",
            "evidence_map": "evidence_map.json",
            "previews": "preview/",
            "plan": "plan.json",
        },
        "sources": plan.get("source_refs", []),
        "uncertainty": [],
        "limits": [],
        "assumptions": {},
        "change_log": [],
    }
    for field in output_contract_fields:
        if field not in result:
            result[field] = guess_value(field, plan)

    out_dir = os.path.dirname(os.path.abspath(args.out))
    os.makedirs(out_dir, exist_ok=True)
    with open(args.out, "w", encoding="utf-8") as fh:
        json.dump(result, fh, ensure_ascii=False, indent=2)
    print(f"INFO: wrote result skeleton -> {args.out} (contract fields: {output_contract_fields})")
    return 0


if __name__ == "__main__":
    sys.exit(main())
