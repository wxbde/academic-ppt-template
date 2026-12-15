#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Full-pipeline integration test: generate a real PDF + a real template + a
case.json, run harbor_run.py phase A (scaffold) and phase B (validate -> build ->
verify -> render -> result), and verify every deliverable and the result.json
contract (case_id + output_contract fields + sources with paper AND template).

Uses fpdf2 (PDF) and python-pptx (template) only as test fixtures.
"""
import json
import os
import subprocess
import sys
import tempfile

HERE = os.path.dirname(os.path.abspath(__file__))


def build_pdf(path):
    from fpdf import FPDF
    from fpdf.enums import XPos, YPos
    pdf = FPDF()
    pdf.set_margins(15, 15, 15)
    pdf.add_page()
    pdf.set_font("Helvetica", size=14)
    pdf.cell(0, 10, "Deep Method X for Metric Y", new_x=XPos.LMARGIN, new_y=YPos.NEXT)
    pdf.set_font("Helvetica", size=10)
    for line in ["Abstract: We propose method X and show that it",
                 "improves metric Y by 12.3 +/- 0.4 percent.",
                 "1 Introduction", "Fig. 1 shows the main result."]:
        pdf.cell(0, 6, line, new_x=XPos.LMARGIN, new_y=YPos.NEXT)
    pdf.add_page()
    for line in ["2 Method", "Table 1 lists the ablations.",
                 "Method X achieves 12.3 +/- 0.4 percent on metric Y."]:
        pdf.cell(0, 6, line, new_x=XPos.LMARGIN, new_y=YPos.NEXT)
    pdf.output(path)
    return path


def build_template(path):
    from pptx import Presentation
    from pptx.enum.shapes import PP_PLACEHOLDER
    from pptx.util import Inches
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    for ph in prs.slide_masters[0].placeholders:
        if ph.placeholder_format.type == PP_PLACEHOLDER.FOOTER:
            ph.text = "TEMPLATE-FOOTER"
    prs.save(path)
    return path


def fill_plan(plan_path, case_id):
    plan = json.load(open(plan_path, encoding="utf-8"))
    plan["case_id"] = case_id
    plan["talk_goal"] = "present method X"
    plan["audience"] = "review"
    plan["title"] = "Method X for Metric Y"
    plan["duration_seconds"] = 600
    plan["qa_reserve_seconds"] = 120
    plan["max_slides"] = 3
    plan["spine"] = {"research_question": "improve metric Y",
                     "method": "method X",
                     "results": ["12.3 percent improvement"],
                     "limitations": ["single metric"]}
    plan["slides"] = [
        {"index": 1, "title": "Goal", "claim": "Method X improves metric Y",
         "claim_type": "stated_conclusion", "evidence_strength": "strong",
         "points": ["Method X"], "notes": "Introduce the problem and the method.",
         "transition": "Next I describe how.", "time_seconds": 60,
         "evidence": [{"section": "Abstract", "figure_or_table": None, "page": 1,
                       "quote": "improves metric Y by 12.3 +/- 0.4 percent.", "role": "support"}]},
        {"index": 2, "title": "Method", "claim": "We propose method X",
         "claim_type": "context", "evidence_strength": "strong",
         "points": ["proposal"], "notes": "Describe the method steps.",
         "transition": "Now the result.", "time_seconds": 60,
         "evidence": [{"section": "Abstract", "figure_or_table": None, "page": 1,
                       "quote": "We propose method X and show that it", "role": "support"}]},
        {"index": 3, "title": "Result", "claim": "Method X achieves 12.3 percent",
         "claim_type": "measurement", "evidence_strength": "strong",
         "points": ["12.3 percent"], "notes": "Report the main number and point at the table.",
         "transition": "", "time_seconds": 60,
         "evidence": [{"section": "Method", "figure_or_table": "Table 1", "page": 2,
                       "quote": "Method X achieves 12.3 +/- 0.4 percent on metric Y.", "role": "support"}]},
    ]
    plan["qa_prep"] = [
        {"question": "why metric Y", "answer": ["representative"], "slide": 1},
        {"question": "control", "answer": ["baseline"], "slide": 2},
        {"question": "mechanism", "answer": ["step"], "slide": 2},
        {"question": "limitation", "answer": ["single metric"], "slide": 3},
    ]
    plan["omissions"] = [{"item": "ablation details", "why": "time", "disposition": "moved_to_backup"}]
    json.dump(plan, open(plan_path, "w", encoding="utf-8"))
    return plan


def run_harbor(case, work, out):
    p = subprocess.run([sys.executable, os.path.join(HERE, "harbor_run.py"), case, work, out],
                       capture_output=True, text=True)
    return p.returncode, (p.stdout or "") + (p.stderr or "")


def main():
    results = []
    tmp = tempfile.mkdtemp(prefix="p2p_int_")
    inp = os.path.join(tmp, "input"); os.makedirs(inp)
    work = os.path.join(tmp, "work"); os.makedirs(work)
    out = os.path.join(tmp, "output"); os.makedirs(out)

    def check(name, cond, detail=""):
        results.append((name, bool(cond), detail))

    pdf = build_pdf(os.path.join(inp, "paper.pdf"))
    tpl = build_template(os.path.join(inp, "template.pptx"))
    case = {
        "case_id": "int-case-01",
        "paper": "paper.pdf",
        "template": "template.pptx",
        "audience": "review",
        "duration_seconds": 600,
        "qa_reserve_seconds": 120,
        "max_slides": 3,
        "output_contract": {
            "deck_file": "deck.pptx", "speaker_notes": "speaker_notes.md",
            "evidence_map": "evidence_map.json", "preview": "preview/", "plan": "plan.json",
        },
    }
    case_path = os.path.join(inp, "case.json")
    json.dump(case, open(case_path, "w", encoding="utf-8"))

    # phase A: scaffold
    rcA, txtA = run_harbor(case_path, work, out)
    plan_path = os.path.join(work, "plan.json")
    check("phaseA_scaffold", rcA == 0 and os.path.exists(plan_path),
          "rc=%d plan=%s" % (rcA, os.path.exists(plan_path)))

    # fill and phase B
    fill_plan(plan_path, "int-case-01")
    rcB, txtB = run_harbor(case_path, work, out)

    final = json.load(open(os.path.join(out, "result.json"), encoding="utf-8"))
    deck = os.path.join(out, "deck.pptx")
    em = os.path.join(out, "evidence_map.json")
    sn = os.path.join(out, "speaker_notes.md")

    check("deck_built", os.path.exists(deck) and os.path.getsize(deck) > 0)
    check("evidence_map", os.path.exists(em))
    check("speaker_notes", os.path.exists(sn))
    check("result_status_honest", final.get("status") in ("success", "partial"),
          "status=%s" % final.get("status"))
    check("result_case_id", final.get("case_id") == "int-case-01",
          "case_id=%r" % final.get("case_id"))
    contract_ok = all(k in final for k in case["output_contract"])
    check("result_output_contract_complete", contract_ok,
          "missing=%r" % [k for k in case["output_contract"] if k not in final])
    sources = final.get("sources") or []
    roles = [s.get("role") for s in sources if isinstance(s, dict)]
    check("result_sources_paper_and_template", "paper" in roles and "template" in roles,
          "roles=%r" % roles)
    check("result_limits_render_honest", isinstance(final.get("limits"), list),
          "limits=%r" % final.get("limits"))

    print(json.dumps({"name": "harbor_integration_test",
                      "checks": len(results), "passed": sum(1 for _, o, _ in results if o),
                      "failed": sum(1 for _, o, _ in results if not o),
                      "items": [{"check": n, "pass": o, "detail": d} for n, o, d in results],
                      "summary": final.get("summary")},
                     ensure_ascii=False, indent=2))
    return 0 if all(o for _, o, _ in results) else 1


if __name__ == "__main__":
    sys.exit(main())
