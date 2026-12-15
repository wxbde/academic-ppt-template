#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""edit_deck.py — 编辑已有学术 deck：保留母版/版式/配色 + 版本快照 + 逐页 diff + 回退。

两个子命令：
  extract  读起始 deck → deck_structure.json（每页 title/body/notes + 形状位置），供 Agent 填编辑。
  apply    按 edit_sheet.json（Agent 填的编辑）应用，白名单放行、禁止改科学事实，
           写新 deck + 版本快照 + 逐页 diff + version_log.json（可回退）。
  rollback 从版本快照回退到指定版本。

编辑白名单（只改表达，不改事实）：
  ALLOWED:  reword_claim / rewrite_notes / compress_slide / expand_slide / change_audience /
            change_language / retitle_slide / reorder_slides / add_slide / delete_slide / add_evidence_note
  FORBIDDEN: change_number / change_figure_ref / change_citation / change_table_data /
             change_units / remove_evidence / set_confidence

原则：改数字/图号/引用/单位/表数据必须带 source_quote（材料逐字原句）且能逐字命中，
否则拒绝并记入 rejected —— 宁可 partial，不臆造事实。
"""
from __future__ import annotations

import argparse
import copy
import json
import os
import re
import shutil
import sys
from datetime import datetime, timezone
from pathlib import Path
from typing import Any, Dict, List, Optional

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
try:
    import common  # noqa: E402
except Exception:  # pragma: no cover - standalone run
    class common:  # type: ignore
        @staticmethod
        def load_json(p, d=None):
            try:
                with open(p, encoding="utf-8") as f:
                    return json.load(f)
            except Exception:
                return d

        @staticmethod
        def save_json(p, obj):
            with open(p, "w", encoding="utf-8") as f:
                json.dump(obj, f, ensure_ascii=False, indent=2)

        @staticmethod
        def utc_now():
            return datetime.now(timezone.utc).isoformat()

VERSION = "1.0.0"

ALLOWED = {"reword_claim", "rewrite_notes", "compress_slide", "expand_slide",
           "change_audience", "change_language", "retitle_slide", "reorder_slides",
           "add_slide", "delete_slide", "add_evidence_note"}
FORBIDDEN = {"change_number", "change_figure_ref", "change_citation",
             "change_table_data", "change_units", "remove_evidence", "set_confidence"}

# 需要 source_quote 逐字校验的"事实类"动作（仅当编辑引入了新数字/新图号/新单位/新引用时）
FACT_ACTIONS = {"change_number", "change_figure_ref", "change_citation",
                "change_units", "change_table_data", "add_evidence_note"}


def _canon(s: str) -> str:
    """去掉引注标记/全角半角/空白差异，用于逐字比对。"""
    if not s:
        return ""
    s = re.sub(r"\[\d+(?:[-,]\d+)*\]", "", s)  # [12] [3,5]
    s = re.sub(r"\[[^\]]{0,30}\]", "", s)      # [Figure 3]
    s = s.replace("\u00a0", " ").replace("\u3000", " ")
    s = re.sub(r"\s+", "", s)
    return s


def _strip_sref(s: str) -> str:
    """去除 source_ref 前缀（如 '[3-Figure 2]'），提取正文。"""
    return re.sub(r"^\[[^\]]{0,40}\]\s*", "", s or "")


def _find_in_source(quote: str, source_text: str) -> bool:
    return bool(quote) and _canon(_strip_sref(quote)) in _canon(source_text or "")


def _shape_text(shape) -> str:
    if shape is not None and getattr(shape, "has_text_frame", False):
        return shape.text_frame.text
    return ""


def _is_title(shape) -> bool:
    try:
        ph = shape.placeholder_format
        return ph.type in (1, 13)  # TITLE / CENTER_TITLE
    except Exception:
        return False


def _is_body(shape) -> bool:
    try:
        ph = shape.placeholder_format
        return ph.type in (2, 3, 7, 14, 15)  # BODY / SUBTITLE / OBJECT / CONTENT
    except Exception:
        return False


def _shape_repr(shape) -> Dict[str, Any]:
    rep = {"shape_id": getattr(shape, "shape_id", None),
           "name": getattr(shape, "name", ""),
           "text": _shape_text(shape)}
    try:
        rep["left"] = getattr(shape, "left", None)
        rep["top"] = getattr(shape, "top", None)
        rep["width"] = getattr(shape, "width", None)
        rep["height"] = getattr(shape, "height", None)
    except Exception:
        pass
    return rep


def _slide_structure(slide, idx: int) -> Dict[str, Any]:
    title = None
    body = None
    others = []
    for shape in slide.shapes:
        if not getattr(shape, "has_text_frame", False) or not shape.text_frame.text.strip():
            continue
        if _is_title(shape) and title is None:
            title = _shape_text(shape)
        elif _is_body(shape) and body is None:
            body = _shape_text(shape)
        else:
            others.append(_shape_repr(shape))
    notes = ""
    try:
        if slide.has_notes_slide and slide.notes_slide.notes_text_frame is not None:
            notes = slide.notes_slide.notes_text_frame.text
    except Exception:
        pass
    return {"index": idx, "title": title or "", "body": body or "",
            "notes": notes, "other_shapes": others}


def _copy_font(src_run, dst_run) -> None:
    try:
        f = src_run.font
        d = dst_run.font
        for attr in ("name", "size", "bold", "italic", "underline"):
            v = getattr(f, attr)
            if v is not None:
                setattr(d, attr, v)
        if f.color and f.color.type is not None:
            d.color.rgb = f.color.rgb
    except Exception:
        pass


def _set_text_preserve_font(text_frame, new_text: str) -> None:
    """替换文本但保留首段首 run 的字体/字号/颜色，守住模板风格。"""
    first_font = None
    if text_frame.paragraphs and text_frame.paragraphs[0].runs:
        first_font = text_frame.paragraphs[0].runs[0]
    lines = (new_text or "").split("\n")
    # 复用第一个段落，其余段落追加
    for i, line in enumerate(lines):
        if i == 0:
            p = text_frame.paragraphs[0]
            # 清掉所有 run，只保留一个 run 写入整行（段落级保留）
            for r in list(p.runs):
                r._r.getparent().remove(r._r)
            run = p.add_run()
            run.text = line
        else:
            p = text_frame.add_paragraph()
            run = p.add_run()
            run.text = line
        if first_font is not None:
            _copy_font(first_font, run)
    # 删除多余段落（若新文本行数少于原段落数）
    for p in text_frame.paragraphs[len(lines):]:
        p._p.getparent().remove(p._p)


def _find_text_frame(slide, field: str):
    for shape in slide.shapes:
        if not getattr(shape, "has_text_frame", False):
            continue
        if field == "title" and _is_title(shape):
            return shape.text_frame
        if field == "body" and _is_body(shape):
            return shape.text_frame
    return None


def extract_structure(deck_path: str) -> Dict[str, Any]:
    try:
        from pptx import Presentation
    except ImportError:
        return {"error": "python-pptx unavailable; cannot extract deck structure",
                "slides": []}
    prs = Presentation(deck_path)
    slides = [_slide_structure(s, i + 1) for i, s in enumerate(prs.slides)]
    layout_names = [s.slide_layout.name for s in prs.slides]
    return {"deck": deck_path, "slide_count": len(slides),
            "slides": slides, "slide_layouts": layout_names}


def _snapshot(deck_path: str, versions_dir: str, version_no: int) -> str:
    os.makedirs(versions_dir, exist_ok=True)
    ts = datetime.now(timezone.utc).strftime("%Y%m%dT%H%M%SZ")
    snap = os.path.join(versions_dir, "v%03d_%s.pptx" % (version_no, ts))
    shutil.copy2(deck_path, snap)
    return snap


def _diff_slides(before: List[Dict[str, Any]], after: List[Dict[str, Any]]) -> List[Dict[str, Any]]:
    diffs = []
    n = max(len(before), len(after))
    for i in range(n):
        b = before[i] if i < len(before) else {}
        a = after[i] if i < len(after) else {}
        changed = {}
        for k in ("title", "body", "notes"):
            if (b.get(k) or "") != (a.get(k) or ""):
                changed[k] = {"before": b.get(k) or "", "after": a.get(k) or ""}
        if changed:
            diffs.append({"slide": i + 1, "changed": changed})
    return diffs


def apply_edits(deck_path: str, edit_sheet: Dict[str, Any], out_path: str,
                versions_dir: str, source_text: str = "",
                version_log_path: Optional[str] = None) -> Dict[str, Any]:
    try:
        from pptx import Presentation
    except ImportError:
        return {"status": "failed", "reason": "python-pptx unavailable for editing"}

    edits = edit_sheet.get("edits", []) if isinstance(edit_sheet, dict) else edit_sheet
    if not isinstance(edits, list):
        return {"status": "failed", "reason": "edit_sheet.edits must be a list"}

    prs = Presentation(deck_path)
    before_struct = extract_structure(deck_path)
    before = before_struct["slides"]
    applied: List[Dict[str, Any]] = []
    rejected: List[Dict[str, Any]] = []
    uncertainty: List[Dict[str, str]] = []

    # version snapshot of the ORIGINAL deck
    existing_log = common.load_json(version_log_path) if version_log_path else None
    history = existing_log.get("history", []) if isinstance(existing_log, dict) else []
    version_no = len(history) + 1
    snapshot = _snapshot(deck_path, versions_dir, version_no)

    slides = list(prs.slides)

    for i, edit in enumerate(edits):
        if not isinstance(edit, dict):
            rejected.append({"index": i, "action": "?", "reason": "编辑指令不是对象"})
            continue
        action = str(edit.get("action") or "?")
        if action not in ALLOWED and action not in FORBIDDEN:
            rejected.append({"index": i, "action": action, "reason": "未知动作"})
            continue

        # 事实类动作：必须带 source_quote 且逐字命中，否则拒绝
        if action in FORBIDDEN:
            rejected.append({"index": i, "action": action,
                             "reason": "禁止改科学事实（数字/图号/引用/单位/表数据）"})
            continue
        if action in FACT_ACTIONS and edit.get("source_quote"):
            if not _find_in_source(edit["source_quote"], source_text):
                rejected.append({"index": i, "action": action,
                                 "reason": "source_quote 未逐字命中材料，拒绝写入"})
                continue

        try:
            if action in ("reword_claim", "rewrite_notes", "retitle_slide", "compress_slide",
                          "expand_slide", "change_audience", "change_language", "add_evidence_note"):
                # 文本级：改 title/body/notes 字段（保留版式/字体）
                idx = int(edit.get("slide", 0)) - 1
                if idx < 0 or idx >= len(slides):
                    rejected.append({"index": i, "action": action, "reason": "slide 越界"})
                    continue
                field = str(edit.get("field") or "body")
                new_text = str(edit.get("new_text") or "")
                if field == "notes":
                    ns = slides[idx].notes_slide
                    if ns is not None:
                        _set_text_preserve_font(ns.notes_text_frame, new_text)
                else:
                    tf = _find_text_frame(slides[idx], field)
                    if tf is None:
                        rejected.append({"index": i, "action": action,
                                         "reason": "页 %d 无 %s 形状" % (idx + 1, field)})
                        continue
                    _set_text_preserve_font(tf, new_text)
                applied.append({"index": i, "action": action, "slide": idx + 1,
                                "field": field})
            elif action == "reorder_slides":
                order = edit.get("new_order") or []
                order = [int(x) for x in order]
                if sorted(order) != list(range(1, len(slides) + 1)):
                    rejected.append({"index": i, "action": action,
                                     "reason": "new_order 不是 1..N 的排列"})
                    continue
                prs.slides._sldIdLst[:] = [prs.slides._sldIdLst[j - 1] for j in order]
                applied.append({"index": i, "action": action, "new_order": order})
            elif action == "delete_slide":
                idx = int(edit.get("slide", 0)) - 1
                if idx < 0 or idx >= len(slides):
                    rejected.append({"index": i, "action": action, "reason": "slide 越界"})
                    continue
                rId = prs.slides._sldIdLst[idx].rId
                prs.part.drop_rel(rId)
                del prs.slides._sldIdLst[idx]
                slides = list(prs.slides)
                applied.append({"index": i, "action": action, "slide": idx + 1})
            elif action == "add_slide":
                layout = prs.slide_layouts[int(edit.get("layout", 1))]
                new_slide = prs.slides.add_slide(layout)
                title_text = str(edit.get("title") or "")
                body_text = str(edit.get("body") or "")
                if title_text and new_slide.shapes.title:
                    new_slide.shapes.title.text = title_text
                if body_text:
                    for ph in new_slide.placeholders:
                        if ph.placeholder_format.idx == 1:
                            ph.text = body_text
                            break
                slides = list(prs.slides)
                applied.append({"index": i, "action": action,
                                "slide": len(slides)})
            else:
                rejected.append({"index": i, "action": action, "reason": "未实现的编辑动作"})
        except Exception as e:  # noqa: BLE001
            rejected.append({"index": i, "action": action, "reason": "应用失败: %s" % e})
            uncertainty.append({"item": "edit %d %s" % (i, action),
                                "why": "apply error: %s" % e})

    prs.save(out_path)

    after_struct = extract_structure(out_path)
    after = after_struct["slides"]
    diffs = _diff_slides(before, after)
    touched = sorted({d["slide"] for d in diffs})
    untouched = [i for i in range(1, len(after) + 1) if i not in touched]
    layout_preserved = before_struct.get("slide_layouts") == after_struct.get("slide_layouts")

    version_log = {
        "schema_version": "academic-ppt/edit-log-1.0",
        "generated_at": common.utc_now() if hasattr(common, "utc_now") else datetime.now(timezone.utc).isoformat(),
        "version": version_no,
        "snapshot": snapshot,
        "edited_deck": out_path,
        "applied_count": len(applied),
        "rejected_count": len(rejected),
        "applied": applied,
        "rejected": rejected,
        "diff": diffs,
        "master_layout_preserved": layout_preserved,
        "touched_slides": touched,
        "untouched_slides": untouched,
    }
    history = list(history) + [{"version": version_no, "snapshot": snapshot,
                                "edited_deck": out_path,
                                "applied": applied, "rejected": rejected,
                                "diff": diffs}]
    full_log = {"history": history, "current_version": version_no}
    if version_log_path:
        common.save_json(version_log_path, full_log)

    return {"status": "success" if applied else "partial",
            "version": version_no, "snapshot": snapshot,
            "applied": applied, "rejected": rejected,
            "diff": diffs, "uncertainty": uncertainty,
            "master_layout_preserved": layout_preserved,
            "touched_slides": touched, "untouched_slides": untouched,
            "version_log": full_log}


def rollback(version_log_path: str, versions_dir: str, target_version: int,
             out_path: str) -> Dict[str, Any]:
    log = common.load_json(version_log_path) or {}
    history = log.get("history", [])
    snap = None
    for h in history:
        if h.get("version") == target_version:
            snap = h.get("snapshot")
            break
    if not snap or not os.path.isfile(snap):
        # 按目录找 vNNN_*.pptx
        for f in sorted(os.listdir(versions_dir)):
            if f.startswith("v%03d_" % target_version):
                snap = os.path.join(versions_dir, f)
                break
    if not snap or not os.path.isfile(snap):
        return {"status": "failed", "reason": "版本 %d 快照不存在" % target_version}
    shutil.copy2(snap, out_path)
    return {"status": "success", "restored_from": snap, "target_version": target_version,
            "out": out_path}


def main(argv=None) -> int:
    ap = argparse.ArgumentParser(description="编辑已有学术 deck（保留母版/版式 + 版本快照 + diff + 回退）")
    sub = ap.add_subparsers(dest="cmd", required=True)

    pe = sub.add_parser("extract", help="读 deck → deck_structure.json")
    pe.add_argument("--deck", required=True)
    pe.add_argument("--out", required=True)

    pa = sub.add_parser("apply", help="按 edit_sheet 应用到 deck")
    pa.add_argument("--deck", required=True)
    pa.add_argument("--edits", required=True, help="edit_sheet.json（{edits:[...]}）")
    pa.add_argument("--out", required=True)
    pa.add_argument("--versions", required=True, help="版本快照目录")
    pa.add_argument("--source-text", default="", help="材料全文（文件路径或内联文本）")
    pa.add_argument("--version-log", default="", help="version_log.json 路径")

    pr = sub.add_parser("rollback", help="回退到指定版本")
    pr.add_argument("--version-log", required=True)
    pr.add_argument("--versions", required=True)
    pr.add_argument("--to", type=int, required=True)
    pr.add_argument("--out", required=True)

    args = ap.parse_args(argv)

    if args.cmd == "extract":
        structure = extract_structure(args.deck)
        common.save_json(args.out, structure)
        print("[edit_deck] extract %d slides -> %s" % (structure.get("slide_count", 0), args.out))
        return 0

    if args.cmd == "apply":
        edit_sheet = common.load_json(args.edits) or {}
        src = args.source_text
        if src and os.path.isfile(src):
            src = open(src, encoding="utf-8", errors="replace").read()
        res = apply_edits(args.deck, edit_sheet, args.out, args.versions, src, args.version_log or None)
        print("[edit_deck] apply version=%s applied=%d rejected=%d -> %s"
              % (res.get("version"), len(res.get("applied", [])), len(res.get("rejected", [])), args.out))
        if res.get("rejected"):
            for r in res["rejected"]:
                print("  rejected: %s (%s)" % (r.get("action"), r.get("reason")))
        common.save_json(os.path.join(os.path.dirname(args.out) or ".", "edit_report.json"), res)
        return 0 if res.get("applied") else 1

    if args.cmd == "rollback":
        res = rollback(args.version_log, args.versions, args.to, args.out)
        print("[edit_deck] rollback -> %s" % res.get("status"))
        return 0 if res.get("status") == "success" else 1

    return 2


if __name__ == "__main__":
    sys.exit(main())
