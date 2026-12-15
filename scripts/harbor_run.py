#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Harbor runtime entry point for the paper-to-PPT skill.

Usage:
  harbor_run.py <case.json> <work_dir> <output_dir>

Two-phase flow (the LLM fills plan.json between the phases, per SKILL.md):
  phase A: probe case -> extract paper + source_text -> scaffold plan.json
  phase B: validate_plan -> build deck (python-pptx, fallback pure OOXML) ->
           verify_deck -> render preview -> make_result -> result.json

Each deterministic stage is a separate script; harbor_run only orchestrates
them and records honest status / uncertainty / limits in result.json.
"""
import json
import os
import re
import sys
import traceback

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import common  # noqa: E402
import extract_paper  # noqa: E402
import scaffold_plan  # noqa: E402
import render_preview  # noqa: E402

HERE = os.path.dirname(os.path.abspath(__file__))
MATERIAL_EXTS = (".pdf", ".txt", ".md", ".markdown", ".tex")
TEMPLATE_EXTS = (".pptx", ".potx")


def _flatten_keys(obj, prefix=""):
    if isinstance(obj, dict):
        for k, v in obj.items():
            yield from _flatten_keys(v, prefix + "/" + str(k) if prefix else str(k))
    elif isinstance(obj, list):
        for i, v in enumerate(obj):
            yield from _flatten_keys(v, "%s/%d" % (prefix, i))
    else:
        yield prefix, obj


def probe_case(case_path, input_dir):
    case = common.load_json(case_path)
    files = common.list_files(input_dir)
    probe = {
        "case_path": case_path,
        "case_id": case.get("case_id", case.get("id", "")),
        "paper": None,
        "template": None,
        "starting_deck": None,
        "edit_instructions": None,
        "output_contract": case.get("output_contract", {}),
        "input_files": files,
    }
    def _find_edit_instructions(obj):
        """递归找 edit_instructions/edits 键（list/dict）；列表被 flatten 展开，须直查原对象。"""
        if isinstance(obj, dict):
            for k, v in obj.items():
                if any(t in str(k).lower() for t in ("edit_instructions", "edits", "edit_commands")):
                    if isinstance(v, (list, dict)):
                        return v
                r = _find_edit_instructions(v)
                if r is not None:
                    return r
        elif isinstance(obj, list):
            for v in obj:
                r = _find_edit_instructions(v)
                if r is not None:
                    return r
        return None

    flat = dict(_flatten_keys(case))
    # 1. explicit paper / starting_deck / template / edit_instructions paths
    for key, val in flat.items():
        low = key.lower()
        # paper/material
        if probe["paper"] is None and isinstance(val, str) and \
                any(t in low for t in ("paper", "document", "material", "source", "pdf")):
            cand = val if os.path.isabs(val) else os.path.join(input_dir, val)
            if os.path.isfile(cand) and os.path.splitext(cand)[1].lower() in MATERIAL_EXTS:
                probe["paper"] = cand
        # starting deck（编辑案例：已有整稿待改，优先于 template）
        if probe["starting_deck"] is None and isinstance(val, str) and \
                any(t in low for t in ("starting_deck", "source_deck", "existing_deck",
                                       "original_deck", "input_deck", "base_deck")):
            cand = val if os.path.isabs(val) else os.path.join(input_dir, val)
            if os.path.isfile(cand) and os.path.splitext(cand)[1].lower() == ".pptx":
                probe["starting_deck"] = cand
        # template（生成案例：空白/设计模板）
        if probe["template"] is None and isinstance(val, str) and \
                any(t in low for t in ("template", "potx", "master", "layout_template")):
            cand = val if os.path.isabs(val) else os.path.join(input_dir, val)
            if os.path.isfile(cand) and os.path.splitext(cand)[1].lower() in TEMPLATE_EXTS:
                probe["template"] = cand
    # edit instructions 直查原对象（列表已 flatten，靠 flat 键取不到）
    if probe["edit_instructions"] is None:
        probe["edit_instructions"] = _find_edit_instructions(case)
    # 2. extension-scan fallback (skip README/task/plan/etc.)
    if probe["paper"] is None:
        for f in files:
            ext = os.path.splitext(f)[1].lower()
            base = os.path.basename(f).lower()
            if ext in MATERIAL_EXTS and not base.startswith(
                    ("task", "readme", "plan", "submission", "skill", "example")):
                probe["paper"] = f
                break
    # 编辑案例回退：有编辑指令但未显式给 starting_deck 时，把 .pptx 当起始稿而非模板
    if probe["starting_deck"] is None and probe["edit_instructions"] is not None:
        for f in files:
            if os.path.splitext(f)[1].lower() == ".pptx":
                probe["starting_deck"] = f
                break
    if probe["template"] is None and probe["starting_deck"] is None:
        for f in files:
            if os.path.splitext(f)[1].lower() in TEMPLATE_EXTS:
                probe["template"] = f
                break
    return probe


def _run(script, args):
    return common.run_cmd([sys.executable, os.path.join(HERE, script)] + args,
                          timeout=300)


def _plan_filled(plan):
    for s in plan.get("slides") or []:
        if (s.get("claim") or "").strip() and (s.get("notes") or "").strip() \
                and s.get("evidence"):
            return True
    return False


def _run_adapt(case_path, work_dir, output_dir, probe, result):
    """模板适配：起始 deck 迁移到目标模板，验证母版/字体/图表/批量一致/导出。"""
    import template_adapter
    import edit_deck
    out_pptx = os.path.join(output_dir, "deck.pptx")
    rep = template_adapter.adapt(probe["starting_deck"], probe["template"], out_pptx)
    common.save_json(os.path.join(output_dir, "adapt_report.json"), rep)
    ver = template_adapter.verify(probe["starting_deck"], out_pptx, probe["template"])
    common.save_json(os.path.join(output_dir, "template_verify.json"), ver)

    # 源 deck 结构作为导出校验的页级预期（每页标题须逐字出现在导出件）
    struct = edit_deck.extract_structure(probe["starting_deck"])
    common.save_json(os.path.join(work_dir, "deck_structure.json"), struct)

    # 导出校验（LibreOffice 渲染）
    render = render_preview.render(out_pptx, os.path.join(output_dir, "preview"))
    export_ok = False
    if render.get("pdf"):
        _run("verify_export.py",
             ["--pdf", render["pdf"], "--titles", os.path.join(work_dir, "deck_structure.json"),
              "--out", os.path.join(output_dir, "export_report.json")])
        exp = common.load_json(os.path.join(output_dir, "export_report.json")) or {}
        export_ok = exp.get("status") in ("ok", "partial")
        if exp.get("status") == "fail":
            result["limits"].append("verify_export: %s" % "; ".join(exp.get("problems", [])[:3]))
    else:
        result["limits"].append("verify_export skipped: no PDF to verify")

    core_ok = rep.get("status") == "success" and ver.get("status") == "pass"
    result["status"] = "success" if (core_ok and export_ok) else "partial"
    result["summary"] = ("template-adapt=%s; verify %s; export=%s"
                         % (rep.get("status"), ver.get("summary"), export_ok))
    result["sources"] = [{"path": probe["starting_deck"], "role": "starting_deck", "used": True},
                         {"path": probe["template"], "role": "template", "used": True}]
    result["verification"] = {"checks": ver.get("checks", []),
                              "summary": ver.get("summary", "")}
    result["limits"] = (result.get("limits") or []) + list(rep.get("limits") or []) \
        + list(ver.get("limits") or [])
    result["change_log"].append({"step": "template_adapt",
                                 "action": "migrate starting deck into template",
                                 "reason": "母版/版式继承 + 字体颜色 + 图表等比 + 批量一致 + 导出校验"})
    common.save_json(os.path.join(output_dir, "result.json"), result)
    return result


def _run_edit(case_path, work_dir, output_dir, probe, result):
    """编辑路径：起始 deck + 编辑指令 → 保留母版/版式/配色 + 版本快照 + diff + 回退。"""
    import edit_deck  # noqa: F401

    # 1. 抽起始 deck 结构，供 Agent 核对
    structure = edit_deck.extract_structure(probe["starting_deck"])
    common.save_json(os.path.join(work_dir, "deck_structure.json"), structure)

    # 2. 解析编辑指令 → edit_sheet（结构化列表则直用；文字指令则留 scaffold 给 Agent 填）
    ei = probe["edit_instructions"]
    edit_sheet_path = os.path.join(work_dir, "edit_sheet.json")
    if isinstance(ei, list):
        edit_sheet = {"edits": ei}
    elif isinstance(ei, dict) and "edits" in ei:
        edit_sheet = ei
    else:
        edit_sheet = common.load_json(edit_sheet_path) or None
        if not edit_sheet or not (edit_sheet.get("edits") or []):
            common.save_json(edit_sheet_path,
                             {"instructions": str(ei) if ei else "",
                              "edits": [], "note": "Agent 依 instructions 填 edits[]"})
            result["status"] = "partial"
            result["summary"] = ("起始 deck 已抽结构；编辑指令为非结构化文字，"
                                 "Agent 填 edit_sheet.json 后重跑")
            result["deliverables"] = {"deck_structure": "deck_structure.json"}
            result["sources"] = [{"path": probe["starting_deck"], "role": "starting_deck", "used": True}]
            common.save_json(os.path.join(output_dir, "result.json"), result)
            return result

    common.save_json(edit_sheet_path, edit_sheet)
    if not (edit_sheet.get("edits") or []):
        result["status"] = "partial"
        result["summary"] = "edit_sheet.edits 为空；Agent 填编辑项后重跑"
        common.save_json(os.path.join(output_dir, "result.json"), result)
        return result

    # 3. 源材料全文（事实类编辑须逐字命中）
    source_text = ""
    if probe["paper"] and os.path.isfile(probe["paper"]):
        st = extract_paper.extract_source_text(probe["paper"])
        source_text = st.get("text", "")
        common.save_json(os.path.join(work_dir, "source_text.json"), st)

    # 4. 应用编辑（白名单放行/禁改事实 + 版本快照 + diff + version_log）
    edited_deck = os.path.join(output_dir, "deck_edited.pptx")
    versions_dir = os.path.join(output_dir, "versions")
    vlog = os.path.join(output_dir, "version_log.json")
    edit_report = edit_deck.apply_edits(
        probe["starting_deck"], edit_sheet, edited_deck, versions_dir,
        source_text=source_text, version_log_path=vlog)

    # 5. 渲染预览 + 导出校验（页数 + 每页标题存在 + 字体）
    render = render_preview.render(edited_deck, os.path.join(output_dir, "preview"))
    if render["status"] != "ok":
        result["limits"].append(render.get("message", "render issue"))
    export_ok = False
    if render.get("pdf"):
        _run("verify_export.py",
             ["--pdf", render["pdf"], "--titles", os.path.join(work_dir, "deck_structure.json"),
              "--out", os.path.join(output_dir, "export_report.json")])
        exp = common.load_json(os.path.join(output_dir, "export_report.json")) or {}
        export_ok = exp.get("status") in ("ok", "partial")
        if exp.get("status") == "fail":
            result["limits"].append("verify_export: %s" % "; ".join(exp.get("problems", [])[:3]))
    else:
        result["limits"].append("verify_export skipped: no PDF to verify")

    # 6. 写 result.json
    # status：有应用即算完成；禁改事实的拒绝是白名单正确行为，透明记录、不降级为 partial；
    # 渲染失败才降 partial（无可复核预览）。
    result["status"] = "success" if (edit_report.get("applied") and render["status"] == "ok" and export_ok) \
        else ("partial" if edit_report.get("applied") else "failed")
    result["summary"] = ("edited %d slides; applied=%d rejected=%d; render=%s export=%s"
                         % (len(structure.get("slides", [])), len(edit_report.get("applied", [])),
                            len(edit_report.get("rejected", [])), render["status"], export_ok))
    result["deliverables"] = {"edited_deck": "deck_edited.pptx",
                              "edit_report": "edit_report.json",
                              "version_log": "version_log.json",
                              "previews": "preview/"}
    result["sources"] = [{"path": probe["starting_deck"], "role": "starting_deck", "used": True}]
    if probe["paper"]:
        result["sources"].append({"path": probe["paper"], "role": "paper", "used": True})
    result["uncertainty"] = (result.get("uncertainty") or []) + edit_report.get("uncertainty", [])
    result["change_log"] = [{"step": "edit_deck", "action": "apply edits with whitelist + version + diff",
                             "reason": "source-preserving edit of starting deck",
                             "applied": edit_report.get("applied", []),
                             "rejected": edit_report.get("rejected", [])}]
    common.save_json(os.path.join(output_dir, "result.json"), result)
    return result


def run(case_path, work_dir, output_dir):
    os.makedirs(work_dir, exist_ok=True)
    os.makedirs(output_dir, exist_ok=True)
    input_dir = os.path.dirname(os.path.abspath(case_path))

    probe = probe_case(case_path, input_dir)
    common.save_json(os.path.join(work_dir, "probe.json"), probe)

    result = {
        "case_id": probe["case_id"],
        "status": "partial",
        "summary": "",
        "sources": [{"path": probe["paper"], "role": "paper", "used": bool(probe["paper"])}],
        "uncertainty": [],
        "limits": [],
        "assumptions": {},
        "change_log": [],
    }

    # 编辑路径：起始 deck + 编辑指令
    if probe["starting_deck"] and probe["edit_instructions"] is not None:
        return _run_edit(case_path, work_dir, output_dir, probe, result)

    # 模板适配路径：起始 deck + 目标模板（无编辑指令）
    if probe["starting_deck"] and probe["template"]:
        return _run_adapt(case_path, work_dir, output_dir, probe, result)

    # phase A: extract + scaffold
    paper = {}
    if probe["paper"] and os.path.isfile(probe["paper"]):
        paper = extract_paper.extract(probe["paper"])
        common.save_json(os.path.join(work_dir, "paper.json"), paper)
        st = extract_paper.extract_source_text(probe["paper"])
        common.save_json(os.path.join(work_dir, "source_text.json"), st)
    else:
        result["uncertainty"].append("paper file not found; plan was not grounded in a source")

    constraints = scaffold_plan.load_constraints(probe)
    constraints["case_id"] = probe["case_id"]
    if probe["template"]:
        constraints.setdefault("source_refs", []).append(
            {"path": probe["template"], "role": "template"})
    if probe["paper"]:
        constraints.setdefault("source_refs", []).append(
            {"path": probe["paper"], "role": "paper"})

    plan_path = os.path.join(work_dir, "plan.json")
    plan = common.load_json(plan_path)
    if not plan:
        plan = scaffold_plan.scaffold(paper, constraints)
        common.save_json(plan_path, plan)
        result["status"] = "partial"
        result["summary"] = ("plan.json scaffolded; the LLM must fill claims, "
                             "evidence, notes, qa_prep and omissions, then re-run")
        common.save_json(os.path.join(output_dir, "result.json"), result)
        return result

    if not _plan_filled(plan):
        result["status"] = "partial"
        result["summary"] = "plan.json exists but content is unfilled; complete it and re-run"
        common.save_json(os.path.join(output_dir, "result.json"), result)
        return result

    # phase B: validate -> build -> verify -> render -> result
    st_path = os.path.join(work_dir, "source_text.json")
    if not os.path.exists(st_path):
        st_path = None
    vargs = [plan_path]
    if st_path:
        vargs += ["--source-text", st_path]
    vargs += ["--duration", str(plan.get("duration_seconds", 900)),
              "--max-slides", str(plan.get("max_slides", 10))]
    code, out, err = _run("validate_plan.py", vargs)
    plan_ok = (code == 0)

    # build deck: python-pptx primary, pure-OOXML fallback
    pptx_path = os.path.join(output_dir, "deck.pptx")
    code_b, out_b, err_b = _run("build_deck.py",
                                ["--plan", plan_path, "--out", pptx_path]
                                + (["--template", probe["template"]] if probe["template"] else []))
    deck_ok = (code_b == 0)
    if not deck_ok:
        # fallback: pure standard-library OOXML writer
        try:
            import build_pptx
            build_pptx.build_pptx(plan, pptx_path, template=probe["template"])
            deck_ok = os.path.exists(pptx_path)
            result["assumptions"]["deck_builder"] = "pure-OOXML fallback (python-pptx unavailable)"
        except Exception:
            deck_ok = False

    # verify deck
    verify_ok = False
    if deck_ok:
        vvargs = ["--plan", plan_path, "--deck", pptx_path,
                  "--evidence-map", os.path.join(output_dir, "evidence_map.json"),
                  "--notes", os.path.join(output_dir, "speaker_notes.md")]
        code_v, out_v, err_v = _run("verify_deck.py", vvargs)
        verify_ok = (code_v == 0)
        if not verify_ok:
            result["limits"].append("verify_deck failed: %s" % (err_v or out_v).strip()[:200])

    # render
    render = render_preview.render(pptx_path, os.path.join(output_dir, "preview"))
    if render["status"] != "ok":
        result["limits"].append(render.get("message", "render issue"))

    # export verification: page count + per-page title/claim presence + fonts
    export_ok = False
    if render.get("pdf"):
        _run("verify_export.py",
             ["--pdf", render["pdf"], "--plan", plan_path,
              "--out", os.path.join(output_dir, "export_report.json")])
        exp = common.load_json(os.path.join(output_dir, "export_report.json")) or {}
        export_ok = exp.get("status") in ("ok", "partial")
        if exp.get("status") == "fail":
            result["limits"].append("verify_export: %s" % "; ".join(exp.get("problems", [])[:3]))
    else:
        result["limits"].append("verify_export skipped: no PDF to verify")

    # result skeleton (make_result)
    rcode, _o, _e = _run("make_result.py",
                         ["--plan", plan_path, "--case", case_path,
                          "--out", os.path.join(output_dir, "result.json")])
    final = common.load_json(os.path.join(output_dir, "result.json")) or result
    if plan_ok and deck_ok and verify_ok and render["status"] == "ok" and export_ok:
        final["status"] = "success"
    elif plan_ok and deck_ok:
        final["status"] = "partial"
    else:
        final["status"] = "partial"
    final["summary"] = ("%d slides; plan_validate=%s deck=%s verify=%s render=%s export=%s"
                        % (len(plan.get("slides") or []), plan_ok, deck_ok,
                           verify_ok, render["status"], export_ok))
    final["uncertainty"] = (final.get("uncertainty") or []) + result["uncertainty"]
    final["limits"] = (final.get("limits") or []) + result["limits"]
    # Prefer the richer sources from make_result (plan.source_refs: paper+template);
    # fall back to the probe's paper-only list.
    final["sources"] = final.get("sources") or result["sources"]
    final["change_log"] = final.get("change_log") or [{
        "step": "harbor_run", "action": "validate+plan+build+verify+render",
        "reason": "end-to-end paper-to-PPT pipeline"}]
    if not plan_ok:
        final["limits"].append("validate_plan: %s" % (err or out).strip()[:200])

    common.save_json(os.path.join(output_dir, "result.json"), final)
    return final


def main(argv):
    if len(argv) < 4:
        print("usage: harbor_run.py <case.json> <work_dir> <output_dir>")
        return 2
    try:
        res = run(argv[1], argv[2], argv[3])
    except Exception:
        traceback.print_exc()
        return 1
    print(json.dumps({k: res.get(k) for k in ("case_id", "status", "summary")},
                     ensure_ascii=False))
    return 0


if __name__ == "__main__":
    sys.exit(main(sys.argv))
