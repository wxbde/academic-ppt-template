#!/usr/bin/env python3
"""Verify the FINAL deck artifacts (not the plan) against plan.json.

Real checks (not "file exists"):
  * deck.pptx opens and has exactly len(plan.slides) slides;
  * each slide's title equals the planned title (placeholder replaced, not left as
    "Click to add title" or an empty/template default);
  * each slide carries its claim in the body text and its speaker notes are non-empty;
  * every figure declared in the plan actually appears on that slide (or in its notes);
  * evidence_map.json has one non-empty entry per slide;
  * speaker_notes.md has one section per slide.

Usage:
  python verify_deck.py --plan plan.json --deck deck.pptx [--evidence-map evidence_map.json] [--notes speaker_notes.md]

Exit code: 0 = all checks pass; 1 = violations found.
Uses only the Python standard library plus python-pptx (for reading the deck).
"""
import argparse
import json
import re
import sys

PLACEHOLDER_MARKERS = (
    "click to add title", "click to add text", "click to add subtitle",
    "your title here", "type your text", "add your text", "单击此处添加", "点击此处添加",
    "在此处输入", "标题", "正文",
)


def norm(value):
    return re.sub(r"\s+", " ", str(value or "")).strip()


def slide_text(slide):
    parts = []
    for shape in slide.shapes:
        if getattr(shape, "has_text_frame", False):
            parts.append(shape.text)
        if shape.has_table if hasattr(shape, "has_table") else False:
            for row in shape.table.rows:
                for cell in row.cells:
                    parts.append(cell.text)
    try:
        if slide.has_notes_slide:
            parts.append(slide.notes_slide.notes_text_frame.text)
    except Exception:
        pass
    return norm("\n".join(parts))


def body_text(slide):
    """On-slide text only (shapes), excluding speaker notes."""
    parts = []
    for shape in slide.shapes:
        if getattr(shape, "has_text_frame", False):
            parts.append(shape.text)
        if shape.has_table if hasattr(shape, "has_table") else False:
            for row in shape.table.rows:
                for cell in row.cells:
                    parts.append(cell.text)
    return norm("\n".join(parts))


def shape_rect_inches(sh):
    try:
        return (sh.left / 914400.0, sh.top / 914400.0, sh.width / 914400.0, sh.height / 914400.0)
    except Exception:
        return None


def overlap_area(a, b):
    ax, ay, aw, ah = a
    bx, by, bw, bh = b
    ox = max(0.0, min(ax + aw, bx + bw) - max(ax, bx))
    oy = max(0.0, min(ay + ah, by + bh) - max(ay, by))
    return ox * oy


def find_body_ph(slide):
    from pptx.enum.shapes import PP_PLACEHOLDER
    for ph in slide.placeholders:
        try:
            if ph.placeholder_format.type in (PP_PLACEHOLDER.BODY, PP_PLACEHOLDER.OBJECT):
                return ph
        except Exception:
            pass
    return None


def is_placeholder(text):
    t = norm(text).lower()
    if not t:
        return True
    return any(m in t for m in PLACEHOLDER_MARKERS)


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--plan", required=True)
    ap.add_argument("--deck", required=True)
    ap.add_argument("--evidence-map", default=None)
    ap.add_argument("--notes", default=None)
    args = ap.parse_args()

    try:
        from pptx import Presentation
        from pptx.enum.shapes import MSO_SHAPE_TYPE
    except ImportError:
        print("ERROR: python-pptx is not installed (pip install python-pptx)", file=sys.stderr)
        return 2

    with open(args.plan, "r", encoding="utf-8-sig") as fh:
        plan = json.load(fh)
    slides_plan = plan.get("slides") or []
    if not slides_plan:
        print("VIOLATION: plan has no slides[]")
        return 1

    try:
        prs = Presentation(args.deck)
    except Exception as exc:
        print(f"VIOLATION: deck does not open: {exc}")
        return 1

    ok = True
    deck_slides = list(prs.slides)
    if len(deck_slides) != len(slides_plan):
        ok = False
        print(f"VIOLATION: deck has {len(deck_slides)} slides, plan has {len(slides_plan)}")

    # master/layout presence: a deck built on a real template must still expose layouts.
    if len(prs.slide_masters) == 0:
        ok = False
        print("VIOLATION: deck has no slide master (template not preserved)")

    for i, slide_plan in enumerate(slides_plan):
        idx = slide_plan.get("index", i + 1)
        title_plan = norm(slide_plan.get("title"))
        claim_plan = norm(slide_plan.get("claim"))
        notes_plan = norm(slide_plan.get("notes"))

        if i >= len(deck_slides):
            print(f"VIOLATION: slide #{idx} missing from deck")
            continue

        slide = deck_slides[i]
        title_actual = norm(slide.shapes.title.text) if slide.shapes.title is not None else ""
        text = slide_text(slide)
        body = body_text(slide)

        if not title_actual or is_placeholder(title_actual):
            ok = False
            print(f"VIOLATION: slide #{idx} title is empty/placeholder: {title_actual!r}")
        elif title_actual != title_plan:
            ok = False
            print(f"VIOLATION: slide #{idx} title mismatch: deck={title_actual!r} plan={title_plan!r}")

        if is_placeholder(body):
            ok = False
            print(f"VIOLATION: slide #{idx} body still contains placeholder text")

        if claim_plan and claim_plan not in body:
            ok = False
            print(f"VIOLATION: slide #{idx} body does not carry its claim: {claim_plan!r}")

        if notes_plan:
            try:
                notes_actual = slide.notes_slide.notes_text_frame.text if slide.has_notes_slide else ""
            except Exception:
                notes_actual = ""
            if not norm(notes_actual):
                ok = False
                print(f"VIOLATION: slide #{idx} has no speaker notes")
            elif notes_plan not in norm(notes_actual):
                ok = False
                print(f"VIOLATION: slide #{idx} notes do not match the plan")

        # figure binding: a figure declared in the plan must actually appear on this slide/notes.
        for fig in slide_plan.get("figures", []) or []:
            fig_id = norm(fig.get("id")) if isinstance(fig, dict) else norm(fig)
            if fig_id and fig_id not in text and fig_id not in notes_plan:
                ok = False
                print(f"VIOLATION: slide #{idx} declares figure {fig_id!r} but it is not on the slide/notes")

        # figure image actually mounted: a declared image must yield a picture shape on the slide.
        declared_images = [
            f for f in (slide_plan.get("figures") or [])
            if isinstance(f, dict) and (f.get("image_path") or f.get("image"))
        ]
        if declared_images:
            pic_count = sum(
                1 for sh in slide.shapes
                if getattr(sh, "shape_type", None) == MSO_SHAPE_TYPE.PICTURE
            )
            if pic_count == 0:
                ok = False
                print(f"VIOLATION: slide #{idx} declares {len(declared_images)} figure image(s) but no picture shape is mounted")

        # geometry sanity: body must not be collapsed; figure pictures must not overlap title/body or spill off-slide.
        sw = prs.slide_width / 914400.0
        sh_h = prs.slide_height / 914400.0
        body_ph = find_body_ph(slide)
        if body_ph is not None:
            br = shape_rect_inches(body_ph)
            if br is not None and (br[2] <= 0.01 or br[3] <= 0.01):
                ok = False
                print(f"VIOLATION: slide #{idx} body placeholder is collapsed (width/height <= 0): {br!r}")
        title_rect = shape_rect_inches(slide.shapes.title) if slide.shapes.title is not None else None
        for pic in [sh for sh in slide.shapes if getattr(sh, "shape_type", None) == MSO_SHAPE_TYPE.PICTURE]:
            pr_rect = shape_rect_inches(pic)
            if pr_rect is None:
                continue
            x, y, w, h = pr_rect
            if x < -0.02 or y < -0.02 or x + w > sw + 0.02 or y + h > sh_h + 0.02:
                ok = False
                print(f"VIOLATION: slide #{idx} figure image extends beyond the slide bounds: {pr_rect!r}")
            if title_rect is not None and overlap_area(pr_rect, title_rect) > 0.10:
                ok = False
                print(f"VIOLATION: slide #{idx} figure image overlaps the title")
            if body_ph is not None:
                br = shape_rect_inches(body_ph)
                if br is not None and overlap_area(pr_rect, br) > 0.10:
                    ok = False
                    print(f"VIOLATION: slide #{idx} figure image overlaps the body text")

    # evidence map completeness
    if args.evidence_map:
        try:
            with open(args.evidence_map, "r", encoding="utf-8-sig") as fh:
                emap = json.load(fh)
        except Exception as exc:
            print(f"VIOLATION: evidence_map does not open: {exc}")
            emap = None
            ok = False
        if isinstance(emap, dict):
            entries = emap.get("slides") or []
            if len(entries) != len(slides_plan):
                ok = False
                print(f"VIOLATION: evidence_map has {len(entries)} entries, plan has {len(slides_plan)}")
            for ei, entry in enumerate(entries):
                if not isinstance(entry, dict) or not norm(entry.get("claim")) or not entry.get("evidence"):
                    ok = False
                    print(f"VIOLATION: evidence_map entry {ei} missing claim or evidence")
                elif ei < len(slides_plan) and norm(entry.get("claim")) != norm(slides_plan[ei].get("claim")):
                    ok = False
                    print(f"VIOLATION: evidence_map entry {ei} claim does not match plan slide #{slides_plan[ei].get('index')}")

    # speaker notes completeness
    if args.notes:
        try:
            with open(args.notes, "r", encoding="utf-8-sig") as fh:
                notes_md = fh.read()
        except Exception as exc:
            print(f"VIOLATION: speaker_notes does not open: {exc}")
            notes_md = ""
            ok = False
        for slide_plan in slides_plan:
            idx = slide_plan.get("index")
            if f"Slide {idx}" not in notes_md:
                ok = False
                print(f"VIOLATION: speaker_notes.md missing section for slide #{idx}")

    print("OK: final deck artifacts pass all checks" if ok else "FAILED: fix the violations above")
    return 0 if ok else 1


if __name__ == "__main__":
    sys.exit(main())
