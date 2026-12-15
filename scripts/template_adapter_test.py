#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Template-adapter negative controls: every machine-checkable template-fidelity
check must have a proven-fail counterexample (stretched figure, altered content,
wrong layout, drifted theme). Positive adapt+verify must pass 6/6.

Usage:
    python template_adapter_test.py
Exit code 0 = all controls behave as expected.
"""
import io
import json
import os
import sys
import tempfile
import zipfile

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import template_adapter as ta  # noqa: E402


def _tiny_png(w=40, h=20):
    try:
        from PIL import Image
        b = io.BytesIO()
        Image.new("RGB", (w, h), (200, 0, 0)).save(b, format="PNG")
        return b
    except Exception:
        import base64
        return io.BytesIO(base64.b64decode(
            "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR4nGP4z8DwHwAFAAH/q842iQAAAABJRU5ErkJggg=="))


def _make_source(path, with_picture=True):
    from pptx import Presentation
    from pptx.util import Inches
    prs = Presentation()
    prs.slide_width = Inches(13.333); prs.slide_height = Inches(7.5)
    for i in range(2):
        s = prs.slides.add_slide(prs.slide_layouts[1])
        if s.shapes.title:
            s.shapes.title.text = "SOURCE-TITLE-%d" % (i + 1)
        for ph in s.placeholders:
            if ph.placeholder_format.type in (2, 7):
                ph.text_frame.text = "SOURCE-BODY-%d claim" % (i + 1)
        if with_picture and i == 1:
            s.shapes.add_picture(_tiny_png(40, 20), Inches(5), Inches(2), Inches(4), Inches(2))
    prs.save(path)
    return path


def _make_template(path):
    from pptx import Presentation
    from pptx.util import Inches
    from pptx.enum.shapes import PP_PLACEHOLDER
    prs = Presentation()
    prs.slide_width = Inches(13.333); prs.slide_height = Inches(7.5)
    for m in prs.slide_masters:
        for ph in m.placeholders:
            try:
                if ph.placeholder_format.type == PP_PLACEHOLDER.FOOTER:
                    ph.text = "TPL-FOOTER"
            except Exception:
                pass
    prs.save(path)
    return path


def _stretch_pictures(deck_path, out_path):
    """把 deck 内所有图片压成正方形（宽高比 1:1），模拟拉伸变形。"""
    from pptx import Presentation
    from pptx.util import Emu
    from pptx.enum.shapes import MSO_SHAPE_TYPE
    prs = Presentation(deck_path)
    for s in prs.slides:
        for sh in s.shapes:
            if sh.shape_type == MSO_SHAPE_TYPE.PICTURE:
                m = min(sh.width, sh.height)
                sh.width = Emu(int(m))
                sh.height = Emu(int(m))
    prs.save(out_path)
    return out_path


def _append_fabricated_text(deck_path, out_path, text="FABRICATED-NOT-IN-SOURCE"):
    from pptx import Presentation
    prs = Presentation(deck_path)
    if prs.slides:
        s = prs.slides[-1]
        tb = s.shapes.add_textbox(0, 0, 1000000, 1000000)
        tb.text_frame.text = text
    prs.save(out_path)
    return out_path


def _change_theme_font(deck_path, out_path, new_font="NotReallyAFontXYZ"):
    """把 theme 的 majorFont latin typeface 换成别的，模拟主题字体漂移。"""
    import shutil
    shutil.copy2(deck_path, out_path)
    with zipfile.ZipFile(out_path, "r") as z:
        names = [n for n in z.namelist() if n.startswith("ppt/theme/") and n.endswith(".xml")]
        data = {n: z.read(n) for n in names}
        all_names = z.namelist()
    import re
    for n, xml in data.items():
        data[n] = re.sub(r'(<a:majorFont>\s*<a:latin[^>]*typeface=")[^"]*(")',
                         r"\1%s\2" % new_font, xml.decode("utf-8"), count=1).encode("utf-8")
    # rewrite zip
    tmp = out_path + ".tmp"
    with zipfile.ZipFile(out_path, "r") as zin, zipfile.ZipFile(tmp, "w") as zout:
        for item in zin.infolist():
            if item.filename in data:
                zout.writestr(item, data[item.filename])
            else:
                zout.writestr(item, zin.read(item.filename))
    os.replace(tmp, out_path)
    return out_path


def main():
    failures = []
    checks = 0
    tmp = tempfile.mkdtemp(prefix="ta_neg_")

    def check(name, cond, detail=""):
        nonlocal checks
        checks += 1
        if not cond:
            failures.append(name + (" : " + detail if detail else ""))

    src = _make_source(os.path.join(tmp, "src.pptx"))
    tpl = _make_template(os.path.join(tmp, "tpl.pptx"))

    # 1. positive: adapt + verify passes 6/6
    adapted = os.path.join(tmp, "adapted.pptx")
    ta.adapt(src, tpl, adapted)
    v = ta.verify(src, adapted, tpl)
    check("positive_adapt_verify", v["status"] == "pass",
          "summary=%s" % v.get("summary"))

    # 2. stretched figure -> figure_aspect_preserved fail
    stretched = _stretch_pictures(adapted, os.path.join(tmp, "stretched.pptx"))
    v2 = ta.verify(src, stretched, tpl)
    fc = next((c for c in v2["checks"] if c["name"] == "figure_aspect_preserved"), None)
    check("stretched_figure_detected", bool(fc) and fc["status"] == "fail",
          "status=%s" % (fc["status"] if fc else "missing"))

    # 3. fabricated text -> content_preserved fail
    fabric = _append_fabricated_text(adapted, os.path.join(tmp, "fabric.pptx"))
    v3 = ta.verify(src, fabric, tpl)
    cc = next((c for c in v3["checks"] if c["name"] == "content_preserved"), None)
    check("fabricated_content_detected", bool(cc) and cc["status"] == "fail",
          "status=%s" % (cc["status"] if cc else "missing"))

    # 4. drifted theme font -> theme_fonts_preserved fail
    drifted = _change_theme_font(adapted, os.path.join(tmp, "drift.pptx"))
    v4 = ta.verify(src, drifted, tpl)
    tf = next((c for c in v4["checks"] if c["name"] == "theme_fonts_preserved"), None)
    check("theme_font_drift_detected", bool(tf) and tf["status"] == "fail",
          "status=%s" % (tf["status"] if tf else "missing"))

    # 5. non-template layout -> template_layouts_used fail
    from pptx import Presentation
    wrong = Presentation()
    lay = wrong.slide_layouts[0]
    lay.name = "NON-TEMPLATE-CUSTOM-LAYOUT"
    wrong.slides.add_slide(lay)
    wrong_path = os.path.join(tmp, "wrong.pptx")
    wrong.save(wrong_path)
    v5 = ta.verify(src, wrong_path, tpl)
    tl = next((c for c in v5["checks"] if c["name"] == "template_layouts_used"), None)
    check("wrong_layout_detected", bool(tl) and tl["status"] == "fail",
          "status=%s" % (tl["status"] if tl else "missing"))

    # 6. body font larger than title -> font_hierarchy_consistent fail
    from pptx.util import Pt, Inches
    badfont = Presentation()
    s6 = badfont.slides.add_slide(badfont.slide_layouts[1])
    if s6.shapes.title:
        s6.shapes.title.text = "T"
        if s6.shapes.title.text_frame.paragraphs[0].runs:
            s6.shapes.title.text_frame.paragraphs[0].runs[0].font.size = Pt(10)
    for ph in s6.placeholders:
        if ph.placeholder_format.type in (2, 7):
            ph.text_frame.text = "B"
            if ph.text_frame.paragraphs[0].runs:
                ph.text_frame.paragraphs[0].runs[0].font.size = Pt(40)
    badfont_path = os.path.join(tmp, "badfont.pptx")
    badfont.save(badfont_path)
    v6 = ta.verify(src, badfont_path, tpl)
    fh = next((c for c in v6["checks"] if c["name"] == "font_hierarchy_consistent"), None)
    check("bad_font_hierarchy_detected", bool(fh) and fh["status"] == "fail",
          "status=%s detail=%s" % (fh["status"] if fh else "missing", (fh["detail"][:50] if fh else "")))

    # 7. title position differs across slides -> title_position_consistent fail
    badpos = Presentation()
    for k in range(2):
        s7 = badpos.slides.add_slide(badpos.slide_layouts[1])
        if s7.shapes.title:
            s7.shapes.title.text = "TP%d" % k
            s7.shapes.title.left = Inches(1 + k * 2)  # 不同 left
    badpos_path = os.path.join(tmp, "badpos.pptx")
    badpos.save(badpos_path)
    v7 = ta.verify(src, badpos_path, tpl)
    tp = next((c for c in v7["checks"] if c["name"] == "title_position_consistent"), None)
    check("title_position_drift_detected", bool(tp) and tp["status"] == "fail",
          "status=%s" % (tp["status"] if tp else "missing"))

    # 8. text box overflows slide -> text_within_bounds fail
    badov = Presentation()
    s8 = badov.slides.add_slide(badov.slide_layouts[1])
    if s8.shapes.title:
        s8.shapes.title.text = "T"
    tb = s8.shapes.add_textbox(Inches(11), Inches(1), Inches(4), Inches(1))  # 13.333 宽，11+4 越界
    tb.text_frame.text = "OVERFLOW"
    badov_path = os.path.join(tmp, "badov.pptx")
    badov.save(badov_path)
    v8 = ta.verify(src, badov_path, tpl)
    tb_chk = next((c for c in v8["checks"] if c["name"] == "text_within_bounds"), None)
    check("text_overflow_detected", bool(tb_chk) and tb_chk["status"] == "fail",
          "status=%s" % (tb_chk["status"] if tb_chk else "missing"))

    result = {"name": "template_adapter_test", "checks": checks,
              "passed": checks - len(failures), "failed": len(failures),
              "failures": failures}
    print(json.dumps(result, ensure_ascii=False, indent=2))
    return 0 if not failures else 1


if __name__ == "__main__":
    sys.exit(main())
