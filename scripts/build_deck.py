#!/usr/bin/env python3
"""Build an editable PPTX deck from a plan.json, reusing an actual template's master/layouts.

Usage:
  python build_deck.py --plan work/plan.json --template template.pptx --out work/deck.pptx

Behaviour:
  * Opens --template (if given) and keeps its slide masters, layouts, theme, fonts and colors;
    when --template is omitted, creates a blank 16:9 deck with the default theme.
  * If the template already contains slides (a "starting deck"), edits them in place for the
    first N plan slides (reusing each existing slide's layout); adds slides for the remainder
    using the template's own layouts; removes leftover slides beyond the plan.
  * If the template has no slides (a blank master/layout template), builds every slide from
    its layouts.
  * Writes speaker_notes.md and evidence_map.json next to the output deck.

Requires python-pptx (pip install python-pptx). Exits non-zero on failure.
"""
import argparse
import json
import os
import sys

try:
    from pptx import Presentation
    from pptx.dml.color import RGBColor
    from pptx.enum.shapes import PP_PLACEHOLDER
    from pptx.enum.text import MSO_AUTO_SIZE
    from pptx.util import Inches, Pt
except ImportError:
    print(
        "ERROR: python-pptx is not installed. Run: pip install python-pptx",
        file=sys.stderr,
    )
    sys.exit(2)


def text_of(value):
    return "" if value is None else str(value)


def _ph_type(placeholder):
    try:
        return placeholder.placeholder_format.type
    except Exception:
        return None


def _ph_idx(placeholder):
    try:
        return placeholder.placeholder_format.idx
    except Exception:
        return None


def _layout_has_title(layout):
    try:
        return any(_ph_type(p) == PP_PLACEHOLDER.TITLE for p in layout.placeholders)
    except Exception:
        return False


def _layout_has_body(layout):
    try:
        return any(_ph_type(p) in (PP_PLACEHOLDER.BODY, PP_PLACEHOLDER.OBJECT) for p in layout.placeholders)
    except Exception:
        return False


def _layout_has_subtitle(layout):
    try:
        return any(_ph_type(p) == PP_PLACEHOLDER.SUBTITLE for p in layout.placeholders)
    except Exception:
        return False


def pick_title_layout(prs):
    layouts = list(prs.slide_layouts)
    for layout in layouts:
        if _layout_has_title(layout) and _layout_has_subtitle(layout):
            return layout
    for layout in layouts:
        if _layout_has_title(layout):
            return layout
    for layout in layouts:
        if _layout_has_subtitle(layout):
            return layout
    return layouts[0] if layouts else None


def pick_body_layout(prs):
    layouts = list(prs.slide_layouts)
    for layout in layouts:
        if _layout_has_title(layout) and _layout_has_body(layout):
            return layout
    for layout in layouts:
        if _layout_has_title(layout):
            return layout
    return pick_title_layout(prs)


def set_title(slide, text):
    try:
        if slide.shapes.title is not None:
            slide.shapes.title.text = text
            return True
    except Exception:
        pass
    for ph in slide.placeholders:
        if _ph_type(ph) == PP_PLACEHOLDER.TITLE:
            ph.text = text
            return True
    return False


def set_body(slide, claim, points, refs):
    # Prefer a body/object placeholder; fall back to any non-title text placeholder.
    target = None
    for ph in slide.placeholders:
        if _ph_type(ph) in (PP_PLACEHOLDER.BODY, PP_PLACEHOLDER.OBJECT):
            target = ph
            break
    if target is None:
        for ph in slide.placeholders:
            if _ph_type(ph) not in (PP_PLACEHOLDER.TITLE, PP_PLACEHOLDER.SUBTITLE):
                target = ph
                break
    if target is None:
        return None
    tf = target.text_frame
    tf.clear()
    tf.word_wrap = True
    # Shrink text to fit the placeholder instead of spilling past its boundary.
    try:
        tf.auto_size = MSO_AUTO_SIZE.TEXT_TO_FIT_SHAPE
    except Exception:
        pass
    first = tf.paragraphs[0]
    first.text = claim
    first.level = 0
    for run in first.runs:
        run.font.bold = True
    for point in points:
        para = tf.add_paragraph()
        para.text = text_of(point)
        para.level = 1
    if refs:
        # visually separate the evidence citation from the claim/points: blank line,
        # smaller gray text so the claim stays the single visual anchor of the page.
        spacer = tf.add_paragraph()
        spacer.text = ""
        spacer.level = 0
        para = tf.add_paragraph()
        para.text = "证据：" + "；".join(refs)
        para.level = 0
        for run in para.runs:
            run.font.bold = False
            run.font.size = Pt(12)
            run.font.color.rgb = RGBColor(0x59, 0x59, 0x59)
    return target


def place_figures(slide, image_paths, text_ph, prs):
    """Place up to two figure images on the right column; shrink the text placeholder to make room."""
    if not image_paths:
        return 0
    slide_w = prs.slide_width
    slide_h = prs.slide_height
    if text_ph is not None:
        try:
            # Read inherited geometry BEFORE touching it: setting only left/width on a
            # layout-inherited placeholder can zero out top/height via a partial xfrm.
            orig_top = int(text_ph.top)
            orig_height = int(text_ph.height)
            text_ph.left = int(slide_w * 0.05)
            text_ph.top = orig_top
            text_ph.width = int(slide_w * 0.50)
            text_ph.height = orig_height
        except Exception:
            pass
    placed = 0
    n = min(len(image_paths), 2)
    col_w = int(slide_w * 0.40)
    col_left = int(slide_w * 0.58)
    # Start below the title so the picture never overlaps the title band.
    title_bottom = int(slide_h * 0.22)
    try:
        if slide.shapes.title is not None:
            t = slide.shapes.title
            title_bottom = int(t.top) + int(t.height)
    except Exception:
        pass
    col_top = title_bottom + int(slide_h * 0.03)
    col_bottom = int(slide_h * 0.90)
    slot_h = (col_bottom - col_top) // n
    for j, img in enumerate(image_paths[:n]):
        try:
            top = col_top + j * slot_h
            pic = slide.shapes.add_picture(img, col_left, top, width=col_w)
            # keep aspect ratio and fit within the vertical slot
            max_h = int(slot_h * 0.92)
            if pic.height > max_h:
                scale = max_h / pic.height
                pic.width = int(pic.width * scale)
                pic.height = max_h
            placed += 1
        except Exception as exc:
            print(f"WARNING: could not place figure {img}: {exc}", file=sys.stderr)
    return placed


def set_table(slide, table_spec, prs):
    """Render a table (list of rows) as a real PowerPoint table, placed in the
    lower part of the slide. Large tables should be trimmed to key rows by the
    LLM before calling this; the full table belongs in a backup slide."""
    if not isinstance(table_spec, dict):
        return False
    header = table_spec.get("header") or []
    rows = table_spec.get("rows") or []
    if not rows:
        return False
    cols = max(len(header), max((len(r) for r in rows), default=0)) or 1
    header = list(header) + [""] * (cols - len(header))
    n_rows = len(rows) + 1
    slide_w = prs.slide_width
    slide_h = prs.slide_height
    left = int(slide_w * 0.06)
    top = int(slide_h * 0.55)
    width = int(slide_w * 0.88)
    height = int(slide_h * 0.38)
    try:
        table_shape = slide.shapes.add_table(n_rows, cols, left, top, width, height)
    except Exception:
        return False
    table = table_shape.table
    for j, h in enumerate(header):
        table.cell(0, j).text = text_of(h)
    for i, row in enumerate(rows, start=1):
        row = list(row) + [""] * (cols - len(row))
        for j, v in enumerate(row):
            table.cell(i, j).text = text_of(v)
    return True


def remove_stale_content(slide):
    """Remove picture and table shapes from a slide being edited in place, so a
    starting deck's old figures/tables never linger under the new plan's content."""
    from pptx.enum.shapes import MSO_SHAPE_TYPE
    removed = 0
    for sh in list(slide.shapes):
        try:
            is_pic = sh.shape_type == MSO_SHAPE_TYPE.PICTURE
        except Exception:
            is_pic = False
        is_table = bool(getattr(sh, "has_table", False))
        if is_pic or is_table:
            sh._element.getparent().remove(sh._element)
            removed += 1
    return removed


def set_notes(slide, notes, transition, seconds, claim_type, evidence_strength):
    try:
        notes_slide = slide.notes_slide
    except Exception:
        return False
    text = text_of(notes)
    if text_of(claim_type):
        text += f"\n\n[类型] {claim_type}"
    if text_of(evidence_strength):
        text += f"　[强度] {evidence_strength}"
    if text_of(transition):
        text += "\n\n[过渡] " + text_of(transition)
    if seconds:
        text += f"\n\n[时间] 约 {seconds}s"
    notes_slide.notes_text_frame.text = text
    return True


def remove_slide_at(prs, index):
    sld_id_lst = prs.slides._sldIdLst
    sld_ids = list(sld_id_lst)
    if index < 0 or index >= len(sld_ids):
        return
    sld_id = sld_ids[index]
    r_id = sld_id.get("r:id")
    if r_id:
        try:
            prs.part.drop_rel(r_id)
        except Exception:
            pass
    sld_id_lst.remove(sld_id)


def figure_images(slide_plan, base_dir):
    """Resolve figure image paths declared in the plan (relative to the plan's directory)."""
    paths = []
    for fig in slide_plan.get("figures", []) or []:
        if not isinstance(fig, dict):
            continue
        ip = text_of(fig.get("image_path") or fig.get("image"))
        if not ip:
            continue
        p = ip if os.path.isabs(ip) else os.path.join(base_dir, ip)
        if os.path.exists(p):
            paths.append(p)
    return paths


def figure_refs(slide_plan):
    refs = []
    for fig in slide_plan.get("figures", []) or []:
        fid = text_of(fig.get("id")) if isinstance(fig, dict) else text_of(fig)
        page = fig.get("page") if isinstance(fig, dict) else None
        if fid:
            refs.append(f"{fid} (p.{page})" if page else fid)
    for ev in slide_plan.get("evidence", []) or []:
        if not isinstance(ev, dict):
            continue
        ft = text_of(ev.get("figure_or_table"))
        page = ev.get("page")
        if ft and ft.lower() not in ("null", "none", ""):
            label = f"{ft} (p.{page})" if page else ft
            if label not in refs:
                refs.append(label)
    return refs


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--plan", required=True)
    ap.add_argument("--template", default=None)
    ap.add_argument("--out", required=True)
    args = ap.parse_args()

    if args.template is not None and not os.path.exists(args.template):
        print(f"ERROR: template not found: {args.template}", file=sys.stderr)
        return 1

    with open(args.plan, "r", encoding="utf-8-sig") as fh:
        plan = json.load(fh)
    plan_dir = os.path.dirname(os.path.abspath(args.plan))

    slides_plan = plan.get("slides")
    if not isinstance(slides_plan, list) or not slides_plan:
        print("ERROR: plan.json has no slides[] list", file=sys.stderr)
        return 1

    if args.template is None:
        prs = Presentation()
        prs.slide_width = Inches(13.333)
        prs.slide_height = Inches(7.5)
    else:
        prs = Presentation(args.template)
    existing = list(prs.slides)

    title_layout = pick_title_layout(prs)
    body_layout = pick_body_layout(prs)
    if body_layout is None:
        print("ERROR: template exposes no usable layout", file=sys.stderr)
        return 1

    # Reuse an existing slide's layout for the first min(len) plan slides, else add new.
    for i, slide_plan in enumerate(slides_plan):
        is_existing = i < len(existing)
        if is_existing:
            slide = existing[i]
            remove_stale_content(slide)  # drop the starting draft's old figures/tables
        else:
            layout = title_layout if (i == 0 and title_layout is not None) else body_layout
            slide = prs.slides.add_slide(layout)

        if not set_title(slide, text_of(slide_plan.get("title")) or f"Slide {i + 1}"):
            # Template exposes no title placeholder: add an explicit title box.
            tbox = slide.shapes.add_textbox(Inches(0.5), Inches(0.35),
                                            Inches(12.3), Inches(0.9))
            tbox.text_frame.text = text_of(slide_plan.get("title")) or f"Slide {i + 1}"
        text_ph = set_body(
            slide,
            text_of(slide_plan.get("claim")),
            [text_of(p) for p in slide_plan.get("points", []) if text_of(p)],
            figure_refs(slide_plan),
        )
        if text_ph is None:
            # Template exposes no body/object placeholder: fall back to an
            # explicit text box so the claim is never silently dropped.
            box = slide.shapes.add_textbox(
                Inches(0.5), Inches(1.5), Inches(12.3), Inches(5.2))
            tf = box.text_frame
            tf.word_wrap = True
            try:
                tf.auto_size = MSO_AUTO_SIZE.TEXT_TO_FIT_SHAPE
            except Exception:
                pass
            lines = [text_of(slide_plan.get("claim"))] + \
                [text_of(p) for p in slide_plan.get("points", []) if text_of(p)]
            for li, ln in enumerate(lines):
                para = tf.paragraphs[0] if li == 0 else tf.add_paragraph()
                para.text = ln
                para.level = 0 if li == 0 else 1
        images = figure_images(slide_plan, plan_dir)
        if images:
            place_figures(slide, images, text_ph, prs)
        if slide_plan.get("table"):
            set_table(slide, slide_plan["table"], prs)
        set_notes(
            slide,
            slide_plan.get("notes"),
            slide_plan.get("transition"),
            slide_plan.get("time_seconds"),
            slide_plan.get("claim_type"),
            slide_plan.get("evidence_strength"),
        )

    # Remove leftover slides beyond the plan (edit/adapt of a starting deck).
    # Original slides occupy sldIdLst indices 0..len(existing)-1; new slides are appended
    # after them, so remove original indices in reverse order to keep indices stable.
    for index in range(len(existing) - 1, len(slides_plan) - 1, -1):
        remove_slide_at(prs, index)

    out_dir = os.path.dirname(os.path.abspath(args.out))
    os.makedirs(out_dir, exist_ok=True)
    prs.save(args.out)
    print(f"INFO: wrote deck -> {args.out}")

    # speaker_notes.md
    notes_path = os.path.join(out_dir, "speaker_notes.md")
    with open(notes_path, "w", encoding="utf-8") as fh:
        fh.write(f"# Speaker notes — {text_of(plan.get('title')) or text_of(plan.get('case_id'))}\n\n")
        for slide_plan in slides_plan:
            idx = slide_plan.get("index")
            fh.write(f"## Slide {idx}: {text_of(slide_plan.get('title'))}\n\n")
            fh.write(text_of(slide_plan.get("notes")) + "\n\n")
            meta = []
            if text_of(slide_plan.get("claim_type")):
                meta.append(f"类型={slide_plan.get('claim_type')}")
            if text_of(slide_plan.get("evidence_strength")):
                meta.append(f"强度={slide_plan.get('evidence_strength')}")
            if meta:
                fh.write("_证据：" + "，".join(meta) + "_\n\n")
            if text_of(slide_plan.get("transition")):
                fh.write(f"**过渡**: {text_of(slide_plan.get('transition'))}\n\n")
            if slide_plan.get("time_seconds"):
                fh.write(f"_约 {slide_plan.get('time_seconds')}s_\n\n")
        omissions = plan.get("omissions") or []
        if omissions:
            fh.write("\n## 取舍记录（可复核）\n\n")
            for om in omissions:
                if isinstance(om, dict):
                    fh.write(f"- {text_of(om.get('item'))} → {text_of(om.get('disposition'))}（{text_of(om.get('why'))}）\n")
    print(f"INFO: wrote speaker notes -> {notes_path}")

    # evidence_map.json
    evidence_path = os.path.join(out_dir, "evidence_map.json")
    evidence_map = {
        "case_id": text_of(plan.get("case_id")),
        "talk_goal": text_of(plan.get("talk_goal")),
        "audience": plan.get("audience"),
        "omissions": plan.get("omissions", []),
        "slides": [
            {
                "index": slide_plan.get("index"),
                "title": text_of(slide_plan.get("title")),
                "claim": text_of(slide_plan.get("claim")),
                "claim_type": slide_plan.get("claim_type"),
                "evidence_strength": slide_plan.get("evidence_strength"),
                "evidence": slide_plan.get("evidence", []),
            }
            for slide_plan in slides_plan
        ],
    }
    with open(evidence_path, "w", encoding="utf-8") as fh:
        json.dump(evidence_map, fh, ensure_ascii=False, indent=2)
    print(f"INFO: wrote evidence map -> {evidence_path}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
