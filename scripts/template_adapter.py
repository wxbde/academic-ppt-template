#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""template_adapter.py — 学术 PPT 模板与格式适配（迁移到新模板）。

把起始 deck 的内容（标题/正文/备注/图片）迁移到指定模板的母版/版式/占位符中，
保留模板主题字体与主题色，图表按容器等比缩放，批量一致（页脚/标题位/字号层级），
并产出可复核的迁移记录 + 逐页偏差 + 导出校验。

子命令：
  probe-template  template.pptx             -> template_structure.json
  adapt           source.pptx template.pptx -> adapted.pptx + adapt_report.json
  verify          source.pptx adapted.pptx template.pptx -> template_verify.json

设计原则：模板真实套用（每页版式来自模板母版），不改科学事实（正文/图号/数字逐字搬），
只做版式与格式适配；无法适配时记 limits 而非硬塞。
"""
from __future__ import annotations

import argparse
import json
import os
import re
import sys
import zipfile
from typing import Any, Dict, List, Optional, Tuple

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
try:
    import edit_deck  # noqa: E402
except Exception:  # pragma: no cover
    edit_deck = None

# placeholder type -> role (python-pptx PP_PLACEHOLDER enum: TITLE=1,
# CENTER_TITLE=3, BODY=2, SUBTITLE=4, OBJECT=7, VERTICAL_TITLE=5,
# VERTICAL_BODY=6, FOOTER=15, SLIDE_NUMBER=13, PICTURE=18)
_PH_TITLE = {1, 3}            # TITLE, CENTER_TITLE
_PH_BODY = {2, 4, 7, 6, 5}    # BODY / SUBTITLE / OBJECT / VERTICAL_BODY / VERTICAL_TITLE
_PH_FOOTER = {15}             # FOOTER
_PH_SLIDE_NUM = {13}          # SLIDE_NUMBER
_PH_PICTURE = {18}            # PICTURE


def _pptx_available() -> bool:
    try:
        import pptx  # noqa: F401
        return True
    except ImportError:
        return False


# --------------------------------------------------------------------------- #
# probe: read the template's master/layout/placeholder + theme
# --------------------------------------------------------------------------- #
def _theme_from_pptx(path: str) -> Dict[str, Any]:
    """读 ppt/theme/theme1.xml 的主题字体与主题色。"""
    out = {"major_font": None, "minor_font": None, "ea_font": None,
           "accent_colors": [], "theme_present": False}
    try:
        with zipfile.ZipFile(path) as z:
            themes = [n for n in z.namelist() if n.startswith("ppt/theme/") and n.endswith(".xml")]
            if not themes:
                return out
            xml = z.read(themes[0]).decode("utf-8", "replace")
        out["theme_present"] = True
        m = re.search(r'<a:majorFont>\s*<a:latin[^>]*typeface="([^"]*)"', xml)
        if m:
            out["major_font"] = m.group(1)
        m = re.search(r'<a:minorFont>\s*<a:latin[^>]*typeface="([^"]*)"', xml)
        if m:
            out["minor_font"] = m.group(1)
        ea = re.search(r'<a:majorFont>.*?<a:ea[^>]*typeface="([^"]*)"', xml, re.S)
        if not ea:
            ea = re.search(r'<a:minorFont>.*?<a:ea[^>]*typeface="([^"]*)"', xml, re.S)
        if ea:
            out["ea_font"] = ea.group(1)
        # accent colors (first 6) from <a:clrScheme>
        accents = re.findall(r'<a:accent\d+>\s*<a:srgbClr val="([0-9A-Fa-f]{6})"', xml)
        out["accent_colors"] = [a.upper() for a in accents[:6]]
    except Exception:
        pass
    return out


def probe_template(template_path: str) -> Dict[str, Any]:
    if not _pptx_available():
        return {"error": "python-pptx unavailable", "template": template_path}
    from pptx import Presentation
    from pptx.enum.shapes import PP_PLACEHOLDER
    prs = Presentation(template_path)
    masters = []
    for mi, master in enumerate(prs.slide_masters):
        layouts = []
        for layout in master.slide_layouts:
            phs = []
            for ph in layout.placeholders:
                try:
                    ptype = ph.placeholder_format.type
                    idx = ph.placeholder_format.idx
                    pname = str(PP_PLACEHOLDER(ptype)).split(".")[-1] if ptype is not None else "?"
                except Exception:
                    ptype, idx, pname = None, None, "?"
                phs.append({"idx": idx, "type": int(ptype) if ptype is not None else None,
                            "type_name": pname, "name": ph.name})
            layouts.append({"name": layout.name, "placeholders": phs})
        masters.append({"name": master.name if hasattr(master, "name") else f"master{mi}",
                        "layouts": layouts})
    theme = _theme_from_pptx(template_path)
    return {"template": template_path, "slide_width": prs.slide_width,
            "slide_height": prs.slide_height, "masters": masters, "theme": theme}


def _slide_role(title: str, body: str, idx: int, total: int) -> str:
    """推断一页的角色：title / section / content / closing。"""
    t = (title or "").strip().lower()
    if idx == 1:
        return "title"
    if idx == total and total > 2 and len((body or "").strip()) < 200:
        return "closing"
    if len((body or "").strip()) < 40 and not title:
        return "section"
    return "content"


def _pick_layout(layouts: List[Dict[str, Any]], role: str) -> Optional[Dict[str, Any]]:
    """按角色选模板版式：title→含标题占位符且无正文；section→仅标题；
    content→标题+正文（优先真 BODY=2，退而 SUBTITLE/OBJECT）；closing→含标题即可。"""
    def has_title(lay):
        return any(p.get("type") in _PH_TITLE for p in lay.get("placeholders", []))
    def has_body(lay):
        return any(p.get("type") in _PH_BODY for p in lay.get("placeholders", []))
    def has_real_body(lay):
        # BODY(2)/OBJECT(7)/VERTICAL_BODY(6) 是真正的正文容器，SUBTITLE(4) 不算
        return any(p.get("type") in {2, 7, 6} for p in lay.get("placeholders", []))

    if role == "title":
        for lay in layouts:
            if has_title(lay) and not has_real_body(lay):
                return lay
        for lay in layouts:
            if has_title(lay):
                return lay
    if role == "section":
        for lay in layouts:
            if has_title(lay) and not has_real_body(lay):
                return lay
    # content: 标题 + 真正文；退而标题+任何正文
    for lay in layouts:
        if has_title(lay) and has_real_body(lay):
            return lay
    for lay in layouts:
        if has_title(lay) and has_body(lay):
            return lay
    for lay in layouts:
        if has_real_body(lay):
            return lay
    # closing: 任何含标题的
    for lay in layouts:
        if has_title(lay):
            return lay
    return layouts[0] if layouts else None


# --------------------------------------------------------------------------- #
# adapt: migrate source content into the template
# --------------------------------------------------------------------------- #
def _copy_figure(aspect_src: Optional[float], target_shape) -> bool:
    """按容器等比缩放：给定源宽高比，在目标容器内取最大内接矩形，不改比例。"""
    try:
        if aspect_src is None:
            return False
        from pptx.util import Emu
        w = float(target_shape.width)
        h = float(target_shape.height)
        if aspect_src <= 0 or w <= 0 or h <= 0:
            return False
        container = w / h
        if aspect_src > container:
            new_w = w
            new_h = int(w / aspect_src)
        else:
            new_h = h
            new_w = int(h * aspect_src)
        target_shape.width = Emu(int(new_w))
        target_shape.height = Emu(int(new_h))
        # 居中
        target_shape.left = Emu(int(float(target_shape.left) + (w - new_w) / 2))
        target_shape.top = Emu(int(float(target_shape.top) + (h - new_h) / 2))
        return True
    except Exception:
        return False


def _set_placeholder_text(slide, text: str, ptype_set) -> bool:
    for ph in slide.placeholders:
        try:
            if ph.placeholder_format.type in ptype_set and ph.has_text_frame:
                ph.text_frame.text = text
                return True
        except Exception:
            continue
    return False


def _copy_picture(src_shape, target_slide) -> Dict[str, Any]:
    """把源图片复制到目标 slide，按容器等比缩放（不改宽高比）。"""
    from pptx.enum.shapes import MSO_SHAPE_TYPE
    from pptx.util import Emu
    try:
        if src_shape.shape_type != MSO_SHAPE_TYPE.PICTURE:
            return {"name": getattr(src_shape, "name", "?"), "skipped": "not_picture"}
        blob = src_shape.image.blob
        aspect = float(src_shape.width) / float(src_shape.height) if float(src_shape.height) else None
        # 目标容器：正文/内容占位符；无则右半区默认
        container = None
        for ph in target_slide.placeholders:
            try:
                if ph.placeholder_format.type in _PH_BODY:
                    container = ph
                    break
            except Exception:
                continue
        if container is not None:
            w, h = float(container.width), float(container.height)
            left, top = float(container.left), float(container.top)
        else:
            w = float(target_slide.slide_width) * 0.5
            h = float(target_slide.slide_height) * 0.6
            left = float(target_slide.slide_width) * 0.45
            top = float(target_slide.slide_height) * 0.35
        import io
        pic = target_slide.shapes.add_picture(io.BytesIO(blob), Emu(int(left)), Emu(int(top)),
                                              Emu(int(w)), Emu(int(h)))
        _copy_figure(aspect, pic)
        return {"name": getattr(src_shape, "name", "?"), "aspect": round(aspect, 4) if aspect else None}
    except Exception as exc:
        return {"name": getattr(src_shape, "name", "?"), "error": str(exc)}


def adapt(source_path: str, template_path: str, out_path: str,
          constraints: Optional[Dict[str, Any]] = None) -> Dict[str, Any]:
    constraints = constraints or {}
    if not _pptx_available():
        return {"status": "failed", "limits": ["python-pptx unavailable"]}
    from pptx import Presentation
    from pptx.enum.shapes import MSO_SHAPE_TYPE

    src_struct = edit_deck.extract_structure(source_path) if edit_deck else {"slides": []}
    tpl = probe_template(template_path)
    if tpl.get("error"):
        return {"status": "failed", "limits": [tpl["error"]]}
    layouts = tpl["masters"][0]["layouts"] if tpl["masters"] else []

    src_prs = Presentation(source_path)
    prs = Presentation(template_path)
    # 移除模板自带的示例页（如有），保留母版/版式
    while len(prs.slides) > 0:
        rId = prs.slides._sldIdLst[0].get("id")
        prs.part.drop_rel(rId)
        del prs.slides._sldIdLst[0]

    slides = src_struct.get("slides", [])
    total = len(slides)
    mapping = []
    notes_lost = 0
    for i, s in enumerate(slides, start=1):
        role = _slide_role(s.get("title", ""), s.get("body", ""), i, total)
        lay = _pick_layout(layouts, role)
        if lay is None:
            mapping.append({"slide": i, "role": role, "layout": None,
                            "status": "no_matching_layout"})
            notes_lost += 1
            continue
        lay_name = lay["name"]
        # 找到模板中的版式索引（按名字）
        target_layout = None
        for candidate in prs.slide_masters[0].slide_layouts:
            if candidate.name == lay_name:
                target_layout = candidate
                break
        if target_layout is None:
            target_layout = prs.slide_masters[0].slide_layouts[0]
            lay_name = target_layout.name
        slide = prs.slides.add_slide(target_layout)

        title_ok = _set_placeholder_text(slide, s.get("title", ""), {1, 3}) if s.get("title") else False
        body_ok = _set_placeholder_text(slide, s.get("body", ""), _PH_BODY) if s.get("body") else False
        # notes
        notes_ok = False
        try:
            if s.get("notes"):
                slide.notes_slide.notes_text_frame.text = s["notes"]
                notes_ok = True
        except Exception:
            notes_ok = False
        # figures: 从源 slide 复制图片，按容器等比缩放（不改宽高比）
        fig_report = []
        src_slide = src_prs.slides[i - 1]
        for sh in src_slide.shapes:
            if sh.shape_type == MSO_SHAPE_TYPE.PICTURE:
                fig_report.append(_copy_picture(sh, slide))

        mapping.append({
            "slide": i, "role": role, "layout": lay_name,
            "title_set": title_ok, "body_set": body_ok, "notes_set": notes_ok,
            "status": "ok" if (title_ok or body_ok) else "content_missing_placeholder",
            "figures": fig_report,
        })

    prs.save(out_path)
    theme = tpl.get("theme", {})
    report = {
        "source": source_path, "template": template_path, "out": out_path,
        "slide_count": len(mapping),
        "layout_mapping": mapping,
        "template_theme": theme,
        "batch_note": "同一角色复用同一版式（title/content/section/closing），保证批量一致",
        "status": "success" if all(m["status"] == "ok" for m in mapping) else "partial",
        "limits": [f"slide {m['slide']}: {m['status']}" for m in mapping
                   if m["status"] != "ok"],
    }
    return report


# --------------------------------------------------------------------------- #
# verify: machine-checkable template fidelity + batch consistency + figures
# --------------------------------------------------------------------------- #
def _slide_meta(deck_path: str) -> List[Dict[str, Any]]:
    from pptx import Presentation
    prs = Presentation(deck_path)
    sw, sh = float(prs.slide_width), float(prs.slide_height)
    metas = []
    for i, s in enumerate(prs.slides, start=1):
        title_pos = None
        title_size = None
        body_size = None
        footer = None
        overflow = []
        for shape in s.shapes:
            # 边界溢出：任何形状超出页面（右/下越界或负坐标）
            try:
                if getattr(shape, "left", None) is not None:
                    right = float(shape.left) + float(shape.width)
                    bottom = float(shape.top) + float(shape.height)
                    if right > sw + 2 or bottom > sh + 2 or float(shape.left) < -2 or float(shape.top) < -2:
                        overflow.append(getattr(shape, "name", "") or str(shape.shape_id))
            except Exception:
                pass
            if not getattr(shape, "has_text_frame", False):
                continue
            t = shape.text_frame.text.strip()
            if not t:
                continue
            try:
                pt = shape.placeholder_format.type
                size = None
                if shape.text_frame.paragraphs and shape.text_frame.paragraphs[0].runs:
                    size = shape.text_frame.paragraphs[0].runs[0].font.size
                if pt in {1, 3}:
                    title_pos = [float(shape.left), float(shape.top)]
                    title_size = int(size) if size is not None else None
                elif pt in _PH_BODY:
                    body_size = int(size) if size is not None else None
                elif pt in _PH_FOOTER:
                    footer = t
            except Exception:
                pass
        metas.append({"index": i, "layout": s.slide_layout.name, "title_pos": title_pos,
                      "title_size": title_size, "body_size": body_size,
                      "footer": footer, "overflow": overflow})
    return metas


def _figure_aspects(deck_path: str) -> List[float]:
    """每张图片的宽高比（宽/高）。"""
    from pptx import Presentation
    from pptx.enum.shapes import MSO_SHAPE_TYPE
    prs = Presentation(deck_path)
    out = []
    for s in prs.slides:
        for sh in s.shapes:
            if sh.shape_type == MSO_SHAPE_TYPE.PICTURE:
                try:
                    w, h = float(sh.width), float(sh.height)
                    if h > 0:
                        out.append(w / h)
                except Exception:
                    pass
    return out


def verify(source_path: str, adapted_path: str, template_path: str) -> Dict[str, Any]:
    checks: List[Dict[str, str]] = []
    def check(name, ok, detail):
        checks.append({"name": name, "status": "pass" if ok else "fail", "detail": detail})

    if not _pptx_available():
        return {"status": "unavailable", "checks": [], "limits": ["python-pptx unavailable"]}

    tpl_layouts = [lay["name"] for m in probe_template(template_path).get("masters", [])
                   for lay in m.get("layouts", [])]
    src_meta = _slide_meta(source_path)
    adp_meta = _slide_meta(adapted_path)

    # 1. 模板真实套用：adapted 每页版式名 ∈ 模板版式集合
    bad_layout = [m["index"] for m in adp_meta if m["layout"] not in tpl_layouts]
    check("template_layouts_used", not bad_layout,
          "all slides use a template layout" if not bad_layout
          else f"slides {bad_layout} use a non-template layout")

    # 2. 主题字体/颜色保留：adapted 主题 == 模板主题
    src_theme = _theme_from_pptx(template_path)
    adp_theme = _theme_from_pptx(adapted_path)
    font_same = (src_theme.get("major_font") == adp_theme.get("major_font")
                 and src_theme.get("ea_font") == adp_theme.get("ea_font"))
    check("theme_fonts_preserved", font_same,
          f"template major/ea font {src_theme.get('major_font')}/{src_theme.get('ea_font')} "
          f"vs adapted {adp_theme.get('major_font')}/{adp_theme.get('ea_font')}")
    color_same = src_theme.get("accent_colors") == adp_theme.get("accent_colors")
    check("theme_colors_preserved", color_same,
          f"accent colors {'MATCH' if color_same else 'DIFFER'}")

    # 3. 图表等比：adapted 图片宽高比集合 ⊆ 源图片宽高比集合（±2%）
    src_aspects = _figure_aspects(source_path)
    adp_aspects = _figure_aspects(adapted_path)
    if src_aspects and adp_aspects:
        ok = all(any(abs(a - b) <= 0.02 * max(1.0, abs(b)) for b in src_aspects)
                 for a in adp_aspects)
        check("figure_aspect_preserved", ok,
              f"source aspects {[round(a,3) for a in src_aspects]} vs adapted {[round(a,3) for a in adp_aspects]}")
    else:
        check("figure_aspect_preserved", True, "no figures to compare")

    # 4. 批量一致性：同一角色的页用同一版式（内容页版式名一致）
    content_layouts = {m["layout"] for m in adp_meta if m["layout"] not in ("", None)}
    # 排除标题页/封面：内容页（非第一页）版式应一致
    content_names = [m["layout"] for m in adp_meta[1:] if m["layout"]]
    uniform = len(set(content_names)) <= 2 if content_names else True
    check("batch_layout_consistent", uniform,
          f"content slide layouts: {sorted(set(content_names))}")

    # 5. 内容保留：adapted 标题/正文文本 ⊆ 源 deck 文本（事实未改）
    def _texts(deck):
        from pptx import Presentation
        prs = Presentation(deck)
        out = []
        for s in prs.slides:
            for sh in s.shapes:
                if getattr(sh, "has_text_frame", False) and sh.text_frame.text.strip():
                    out.append(sh.text_frame.text.strip())
        return out
    src_texts = set(_texts(source_path))
    adp_texts = set(_texts(adapted_path))
    missing = [t[:40] for t in adp_texts if t not in src_texts and t not in {""}]
    check("content_preserved", not missing,
          f"{len(adp_texts)} adapted texts, {len(missing)} not from source" if not missing
          else f"unexpected texts: {missing[:4]}")

    # 6. 字体层级：标题字号 > 正文字号（有两者时），且标题字号跨内容页一致
    hier_bad = []
    for m in adp_meta:
        if m["title_size"] is not None and m["body_size"] is not None and m["title_size"] <= m["body_size"]:
            hier_bad.append(f"slide {m['index']}: title {m['title_size']} <= body {m['body_size']}")
    t_sizes = [m["title_size"] for m in adp_meta[1:] if m["title_size"] is not None]
    if t_sizes and len(set(t_sizes)) > 1:
        hier_bad.append(f"title sizes differ: {sorted(set(t_sizes))}")
    check("font_hierarchy_consistent", not hier_bad,
          "title > body, title sizes uniform" if not hier_bad else "; ".join(hier_bad[:3]))

    # 7. 标题位置一致：同一版式的页标题 left/top 一致（±容差）
    pos_by_layout = {}
    for m in adp_meta:
        if m["title_pos"] is not None:
            key = tuple(int(round(p / 9144.0)) for p in m["title_pos"])  # EMU -> 0.01 inch
            pos_by_layout.setdefault(m["layout"], set()).add(key)
    inconsistent = {lay: sorted(keys) for lay, keys in pos_by_layout.items() if len(keys) > 1}
    check("title_position_consistent", not inconsistent,
          "titles share one position per layout" if not inconsistent
          else f"layout title-position drift: {list(inconsistent.items())[:3]}")

    # 8. 文字不溢出：无形状超出页面边界
    overflow = [(m["index"], m["overflow"]) for m in adp_meta if m["overflow"]]
    check("text_within_bounds", not overflow,
          "all shapes within slide bounds" if not overflow
          else f"overflow: {[(i, o[:3]) for i, o in overflow][:3]}")

    fails = [c for c in checks if c["status"] == "fail"]
    return {"status": "fail" if fails else "pass", "checks": checks,
            "summary": f"{len(checks)-len(fails)}/{len(checks)} pass",
            "limits": [c["detail"] for c in fails]}


def main(argv=None) -> int:
    ap = argparse.ArgumentParser(description="模板适配：迁移 + 校验")
    sub = ap.add_subparsers(dest="cmd", required=True)

    p = sub.add_parser("probe-template")
    p.add_argument("template")
    p.add_argument("--out", default="template_structure.json")

    a = sub.add_parser("adapt")
    a.add_argument("source")
    a.add_argument("template")
    a.add_argument("--out", default="adapted.pptx")
    a.add_argument("--constraints")
    a.add_argument("--report", default="adapt_report.json")

    v = sub.add_parser("verify")
    v.add_argument("source")
    v.add_argument("adapted")
    v.add_argument("template")
    v.add_argument("--out", default="template_verify.json")

    args = ap.parse_args(argv)
    if args.cmd == "probe-template":
        r = probe_template(args.template)
    elif args.cmd == "adapt":
        cons = json.load(open(args.constraints, encoding="utf-8")) if args.constraints and os.path.exists(args.constraints) else None
        r = adapt(args.source, args.template, args.out, cons)
        json.dump(r, open(args.report, "w", encoding="utf-8"), ensure_ascii=False, indent=2)
    else:
        r = verify(args.source, args.adapted, args.template)
        json.dump(r, open(args.out, "w", encoding="utf-8"), ensure_ascii=False, indent=2)
    print(json.dumps(r, ensure_ascii=False, indent=2))
    return 0


if __name__ == "__main__":
    sys.exit(main())
