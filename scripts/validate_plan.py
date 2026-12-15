#!/usr/bin/env python3
"""Validate an academic-talk plan.json against the evidence/audience/duration rules.

Usage:
  python validate_plan.py PLAN.json [--duration SECONDS] [--max-slides N]

Exit code: 0 = all checks pass; 1 = violations found (printed one per line).
This script is deterministic and uses only the Python standard library.
"""
import argparse
import json
import re
import sys

EVIDENCE_KEYS = ("section", "figure_or_table", "page", "quote", "role")
CLAIM_TYPES = {"measurement", "stated_conclusion", "inference", "context"}
STRENGTHS = {"strong", "moderate", "weak", "unverified"}

# Heuristics for the two science-correctness traps named in the challenge:
# a schematic used as data, and another group's result presented as this work's.
SCHEMATIC_HINTS = re.compile(
    r"schematic|overview|workflow|diagram|pipeline|framework|architecture|示意|流程|概览|框图|架构|总览",
    re.I,
)
FIRST_PERSON = re.compile(r"\b(we|our|ours)\b|我们|本文|本工作|本研究|本项", re.I)
OTHER_WORK = re.compile(
    r"\b(they|their|theirs)\b|previous\s+work|prior\s+work|previous\s+study|"
    r"prior\s+study|existing\s+work|他们|前人|先前|已有工作|已有研究|文献",
    re.I,
)


def error(msg):
    print(f"VIOLATION: {msg}")
    return False


def warn(msg):
    print(f"WARNING: {msg}")
    return False


def text_of(value):
    if value is None:
        return ""
    return str(value).strip()


def canonical(text):
    """Normalize for evidence matching: drop citation markers, punctuation and whitespace,
    keep letters/digits/CJK; lowercase. Handles line wraps, hyphenation and [n] citations."""
    t = str(text or "")
    # Fullwidth ASCII (U+FF01..U+FF5E, common in Chinese PDFs) -> halfwidth, so 图１/图 1 match.
    t = re.sub(r"[\uff01-\uff5e]", lambda m: chr(ord(m.group(0)) - 0xFEE0), t)
    t = re.sub(r"\[[^\]]*\]", "", t)
    t = t.lower()
    t = re.sub(r"[^0-9a-z\u4e00-\u9fff]", "", t)
    return t


def numbers_in(text):
    """Numbers with a decimal point, or standalone integers of two or more digits.
    A letter immediately before (WMT14, P100) is treated as a label, not a quantity."""
    return set(re.findall(r"(?<![A-Za-z])(?:\d+\.\d+|\d{2,})", str(text or "")))


STRONG_ASSERT_ZH = ("证明", "证实")
NEG_ZH = ("未", "不", "无", "难", "否")

_EN_FORMS = {
    "prove": ("prove", "proves", "proved", "proven", "proving"),
    "demonstrate": ("demonstrate", "demonstrates", "demonstrated", "demonstrating"),
    "confirm": ("confirm", "confirms", "confirmed", "confirming"),
    "show": ("show", "shows", "showed", "shown", "showing"),
}


def _en_pattern(stems):
    forms = []
    for s in stems:
        forms.extend(_EN_FORMS.get(s, (s,)))
    return re.compile(r"\b(?:" + "|".join(re.escape(f) for f in forms) + r")\b")


def strong_assertion_in(claim, zh_words=STRONG_ASSERT_ZH, en_stems=("prove", "demonstrate", "confirm", "show")):
    """Return the strong assertion word found in the claim, or None.
    Chinese words match as substrings; English words match inflected forms with word
    boundaries (so 'improve'/'provenance' do not falsely match 'prove'). Negated uses
    (未能证明/无法证明/cannot prove) are skipped so a limitation slide does not false-trigger."""
    c = str(claim or "").lower()
    for w in zh_words:
        idx = c.find(w)
        while idx != -1:
            prefix = c[max(0, idx - 2):idx]
            if not any(n in prefix for n in NEG_ZH):
                return w
            idx = c.find(w, idx + 1)
    for m in _en_pattern(en_stems).finditer(c):
        prefix = c[max(0, m.start() - 8):m.start()]
        if not re.search(r"\b(no|not|cannot|never|fail|unable)\b\s*$", prefix):
            return m.group(0)
    return None


def find_placeholders(obj, path="", found=None):
    """Collect (json_path, value) for any string that still contains 'PLACEHOLDER'.
    The '__usage__' key is documentation, so it is excluded from the scan."""
    if found is None:
        found = []
    if isinstance(obj, dict):
        for k, v in obj.items():
            if k == "__usage__":
                continue
            find_placeholders(v, f"{path}.{k}" if path else k, found)
    elif isinstance(obj, list):
        for i, v in enumerate(obj):
            find_placeholders(v, f"{path}[{i}]", found)
    elif isinstance(obj, str) and "placeholder" in obj.lower():
        found.append((path or "(root)", obj))
    return found


def load_source_text(path):
    """Return (full_text, page_count) from a plain-text file or a JSON with text/pages."""
    if not path:
        return None, None
    with open(path, "r", encoding="utf-8-sig") as fh:
        raw = fh.read()
    page_count = None
    if path.lower().endswith(".json"):
        try:
            data = json.loads(raw)
        except json.JSONDecodeError:
            return raw, None
        if isinstance(data, str):
            return data, None
        if isinstance(data, dict):
            text = data.get("text") or ""
            pages = data.get("pages")
            if isinstance(pages, list) and pages:
                chunks = []
                for p in pages:
                    if isinstance(p, dict) and p.get("text"):
                        chunks.append(str(p["text"]))
                if chunks:
                    text = "\n".join(chunks)
                page_count = len(pages)
            elif text:
                page_count = None
            return text, page_count
        return raw, None
    return raw, None


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("plan", help="path to plan.json")
    ap.add_argument("--duration", type=int, default=None)
    ap.add_argument("--max-slides", type=int, default=None)
    ap.add_argument("--source-text", default=None,
                    help="optional extracted source text (.txt/.md or JSON with text/pages) to verify quotes, figure/table ids and page numbers against")
    ap.add_argument("--allow-placeholders", action="store_true",
                    help="skip the PLACEHOLDER detection (only for testing the template skeleton itself)")
    args = ap.parse_args()

    try:
        with open(args.plan, "r", encoding="utf-8-sig") as fh:
            plan = json.load(fh)
    except FileNotFoundError:
        print(f"VIOLATION: plan file not found: {args.plan}")
        return 1
    except json.JSONDecodeError as exc:
        print(f"VIOLATION: plan is not valid JSON: {exc}")
        return 1

    ok = True
    if not isinstance(plan, dict):
        print("VIOLATION: plan must be a JSON object")
        return 1

    if not args.allow_placeholders:
        for path, val in find_placeholders(plan):
            ok = error(f"unreplaced PLACEHOLDER at {path}: {str(val)[:60]!r}")

    case_id = text_of(plan.get("case_id"))
    if not case_id:
        ok = error("missing case_id")

    source_canon = ""
    source_page_count = None
    if args.source_text:
        try:
            source_text, source_page_count = load_source_text(args.source_text)
        except FileNotFoundError:
            ok = error(f"--source-text file not found: {args.source_text}")
            source_text = ""
        source_canon = canonical(source_text) if source_text else ""
        if not source_canon:
            ok = error("--source-text produced no searchable text")

    slides = plan.get("slides")
    if not isinstance(slides, list) or not slides:
        ok = error("slides must be a non-empty list")
        return 1

    duration = args.duration if args.duration is not None else plan.get("duration_seconds")
    max_slides = args.max_slides if args.max_slides is not None else plan.get("max_slides")

    total_seconds = 0
    indices = []
    for slide in slides:
        if not isinstance(slide, dict):
            ok = error("each slide must be an object")
            continue
        idx = slide.get("index")
        if isinstance(idx, int):
            indices.append(idx)
        else:
            ok = error(f"slide missing integer index (title={slide.get('title', '?')!r})")

        title = text_of(slide.get("title"))
        claim = text_of(slide.get("claim"))
        notes = text_of(slide.get("notes"))
        if not title:
            ok = error(f"slide #{idx} missing title")
        if not claim:
            ok = error(f"slide #{idx} ({title}) missing claim")
        if not notes:
            ok = error(f"slide #{idx} ({title}) missing notes")

        # Long title heuristic: a slide title over ~80 chars will not fit a
        # standard title placeholder at >=28pt without shrinking/overflowing.
        if len(title) > 80:
            warn(f"slide #{idx} title is {len(title)} chars (>80); shorten it or move detail to points")

        # one sentence per claim: block multi-sentence claims (the page should
        # carry ONE claim the audience remembers; the rest go to points/notes).
        # A '.' between digits (a decimal point) is not a sentence boundary.
        sentence_count = len([s for s in re.split(r"[。．?!；;]|(?<!\d)\.(?!\d)", claim) if s.strip()])
        if sentence_count > 1:
            warn(f"slide #{idx} ({title}) claim has {sentence_count} sentences; keep one claim per page")

        evidence = slide.get("evidence")
        if not isinstance(evidence, list) or not evidence:
            ok = error(f"slide #{idx} ({title}) must have non-empty evidence[]")
        else:
            for ei, ev in enumerate(evidence):
                if not isinstance(ev, dict):
                    ok = error(f"slide #{idx} ({title}) evidence[{ei}] is not an object")
                    continue
                for key in EVIDENCE_KEYS:
                    if key not in ev:
                        ok = error(f"slide #{idx} ({title}) evidence[{ei}] missing '{key}'")
                    elif key == "quote" and not text_of(ev[key]):
                        ok = error(f"slide #{idx} ({title}) evidence[{ei}].quote is empty")
                    elif key == "role" and ev[key] not in ("support", "context", "contrast"):
                        ok = error(f"slide #{idx} ({title}) evidence[{ei}].role invalid: {ev[key]!r}")

                # Real evidence check: quote/figure/page must actually exist in the source text.
                if source_canon:
                    q = canonical(ev.get("quote"))
                    if q and q not in source_canon:
                        ok = error(f"slide #{idx} ({title}) evidence[{ei}].quote not found in source: {text_of(ev.get('quote'))[:70]!r}…")
                    ft = text_of(ev.get("figure_or_table"))
                    if ft and ft.lower() not in ("null", "none", "") and canonical(ft) not in source_canon:
                        ok = error(f"slide #{idx} ({title}) evidence[{ei}].figure_or_table not found in source: {ft!r}")
                    pg = ev.get("page")
                    if isinstance(pg, int) and source_page_count and not (1 <= pg <= source_page_count):
                        ok = error(f"slide #{idx} ({title}) evidence[{ei}].page {pg} out of range 1..{source_page_count}")

        # Every number in the claim must be traceable to the verbatim evidence
        # quotes (numbers/units must not be rewritten in transit).
        claim_nums = numbers_in(claim)
        if claim_nums:
            quote_text = " ".join(
                [text_of(ev.get("quote")) for ev in (slide.get("evidence") or []) if isinstance(ev, dict)]
            )
            quote_nums = numbers_in(quote_text)
            for num in sorted(claim_nums - quote_nums):
                warn(f"slide #{idx} ({title}) claim number {num!r} not found in any evidence quote (rewrite/fabrication risk)")

        # figure captions declared in the plan must be verbatim in the source
        # (guards against mounting a figure with the wrong caption / 张冠李戴).
        for fig in slide.get("figures") or []:
            if isinstance(fig, dict) and text_of(fig.get("caption")):
                cap = text_of(fig.get("caption"))
                if source_canon and canonical(cap) and canonical(cap) not in source_canon:
                    ok = error(f"slide #{idx} ({title}) figure caption not found in source: {cap[:70]!r}")
            # 图表 kind：reference=引用原图（须有 image_path）；redraw=从数据表重绘（须有 data/chart_spec）。
            # 位图无数据不可取数时只能 reference，不能臆造数据画图。
            if isinstance(fig, dict):
                kind = text_of(fig.get("kind")) or "reference"
                if kind not in ("reference", "redraw"):
                    ok = error(f"slide #{idx} ({title}) figure kind invalid: {kind!r} (reference|redraw)")
                elif kind == "redraw" and not (fig.get("data") or fig.get("chart_spec")):
                    ok = error(f"slide #{idx} ({title}) redraw figure must carry data or chart_spec (bitmap without data must be reference)")
                elif kind == "reference" and not text_of(fig.get("image_path")):
                    warn(f"slide #{idx} ({title}) reference figure has no image_path; mount the original image or mark unextractable")

        # notes must not be a verbatim repeat of the on-slide text (page/speech separation).
        on_slide = " ".join([claim] + [text_of(p) for p in slide.get("points", []) if isinstance(p, str)])
        if on_slide and notes:
            norm_on = re.sub(r"\s+", "", on_slide)
            norm_notes = re.sub(r"\s+", "", notes)
            if norm_on and norm_notes and (norm_on in norm_notes or norm_notes in norm_on):
                ok = error(f"slide #{idx} ({title}) notes repeat the on-slide text verbatim; notes must be spoken words, not a re-read")

        claim_type = slide.get("claim_type")
        if claim_type is not None and claim_type not in CLAIM_TYPES:
            ok = error(f"slide #{idx} ({title}) claim_type invalid: {claim_type!r}")
        strength = slide.get("evidence_strength")
        if strength is not None and strength not in STRENGTHS:
            ok = error(f"slide #{idx} ({title}) evidence_strength invalid: {strength!r}")

        # Strength-vs-wording heuristic (WARNING, not blocking): weak/unverified evidence must
        # not use strong assertion verbs; moderate evidence must not use the strongest ones.
        if strength in ("weak", "unverified"):
            w = strong_assertion_in(claim)
            if w:
                warn(f"slide #{idx} ({title}) evidence_strength={strength} but claim uses strong assertion {w!r}")
        elif strength == "moderate":
            w = strong_assertion_in(claim, zh_words=("证明", "证实"), en_stems=("prove",))
            if w:
                warn(f"slide #{idx} ({title}) evidence_strength=moderate but claim uses strong assertion {w!r}")

        # schematic-as-data heuristic: a measurement/stated-conclusion claim should cite a
        # data figure; citing a schematic/diagram/overview for a measured result is a red flag.
        if claim_type in ("measurement", "stated_conclusion"):
            cited_text = " ".join(
                [text_of(ev.get("quote")) for ev in (slide.get("evidence") or []) if isinstance(ev, dict)]
                + [text_of(fg.get("caption")) for fg in (slide.get("figures") or []) if isinstance(fg, dict)]
            )
            if SCHEMATIC_HINTS.search(cited_text):
                warn(f"slide #{idx} ({title}) claim_type={claim_type} but cited figure/quote looks like a schematic, not data")

        # other-work-as-ours heuristic: a first-person measurement/conclusion should not be
        # anchored only to a quote that reports someone else's work.
        if claim_type in ("measurement", "stated_conclusion") and FIRST_PERSON.search(claim):
            other_text = " ".join(
                [text_of(ev.get("quote")) for ev in (slide.get("evidence") or []) if isinstance(ev, dict)]
            )
            if OTHER_WORK.search(other_text) and not FIRST_PERSON.search(other_text):
                warn(f"slide #{idx} ({title}) first-person claim but evidence quote reports other work (他人结果当本文结果风险)")

        t = slide.get("time_seconds")
        if isinstance(t, (int, float)) and t >= 0:
            total_seconds += t
        else:
            ok = error(f"slide #{idx} ({title}) time_seconds must be a non-negative number")

    expected = list(range(1, len(slides) + 1))
    if sorted(indices) != expected:
        ok = error(f"slide indices must be 1..{len(slides)} continuous, got {sorted(indices)}")

    # Cross-page no-repetition: no two slides may carry the same one-sentence
    # claim (a repeated claim means the page structure re-reads instead of
    # advancing the narrative).
    claim_seen = {}
    for slide in slides:
        c = re.sub(r"\s+", "", text_of(slide.get("claim"))).lower()
        if c:
            idx = slide.get("index")
            if c in claim_seen:
                ok = error(
                    f"slide #{idx} claim repeats slide #{claim_seen[c]}: "
                    f"{text_of(slide.get('claim'))[:60]!r}")
            else:
                claim_seen[c] = idx

    if isinstance(duration, (int, float)):
        qa_reserve = plan.get("qa_reserve_seconds")
        if isinstance(qa_reserve, (int, float)) and qa_reserve > 0:
            available = max(duration - qa_reserve, 0)
            bound = f"{available}s available ({duration}s total - {qa_reserve}s qa reserve)"
        else:
            available = duration
            bound = f"{available}s"
        if total_seconds > available:
            ok = error(f"total slide time {total_seconds}s exceeds {bound}")
        else:
            print(f"INFO: total={total_seconds}s of {bound} "
                  f"({100 * total_seconds / max(available, 1):.0f}%)")
    else:
        print(f"INFO: total time {total_seconds}s (no duration bound given)")

    if isinstance(max_slides, int) and len(slides) > max_slides:
        ok = error(f"{len(slides)} slides exceed max_slides {max_slides}")
    else:
        print(f"INFO: {len(slides)} slides" + (f" (max {max_slides})" if max_slides else ""))

    # Closed-loop checks: goal / audience / spine / QA must be present, not just slide-shaped.
    if not text_of(plan.get("talk_goal")):
        ok = error("missing talk_goal (the one checkable sentence of what this talk must achieve)")

    allowed_audiences = {"defense", "group_meeting", "review", "collaborator", "custom"}
    audience = text_of(plan.get("audience"))
    if not audience:
        ok = error("missing audience")
    elif audience not in allowed_audiences:
        ok = error(f"audience invalid: {audience!r} (expected one of {sorted(allowed_audiences)})")

    spine = plan.get("spine")
    if not isinstance(spine, dict):
        ok = error("missing spine (research_question / method / results / limitations)")
    else:
        if not text_of(spine.get("research_question")):
            ok = error("spine.research_question is empty")
        if not text_of(spine.get("method")):
            ok = error("spine.method is empty")
        results = spine.get("results")
        if not isinstance(results, list) or not results or not any(text_of(r) for r in results):
            ok = error("spine.results must be a non-empty list")
        limitations = spine.get("limitations")
        if not isinstance(limitations, list) or not limitations or not any(text_of(r) for r in limitations):
            ok = error("spine.limitations must be a non-empty list")

    qa = plan.get("qa_prep")
    if not isinstance(qa, list) or not qa:
        ok = error("qa_prep must be a non-empty list (mechanism / data / control / limitation)")
    else:
        for qi, item in enumerate(qa):
            if not isinstance(item, dict) or not text_of(item.get("question")) or not item.get("answer"):
                ok = error(f"qa_prep[{qi}] must have a non-empty 'question' and an 'answer' list")
        if len(qa) < 4:
            print(f"INFO: qa_prep has {len(qa)} entries (recommend >=4: mechanism/data/control/limitation)")

    # Trade-off record: what was cut from the source and why (reviewability of the selection).
    omissions = plan.get("omissions")
    if not isinstance(omissions, list) or not omissions:
        warn("no 'omissions' recorded: document what was cut from the source and why (disposition: dropped/moved_to_backup/merged)")
    else:
        allowed = {"dropped", "moved_to_backup", "merged"}
        for oi, om in enumerate(omissions):
            if not isinstance(om, dict) or not text_of(om.get("item")) or not text_of(om.get("why")):
                ok = error(f"omissions[{oi}] must have a non-empty 'item' and 'why'")
            elif om.get("disposition") not in allowed:
                ok = error(f"omissions[{oi}].disposition invalid: {om.get('disposition')!r}")

    print("OK: plan passes all checks" if ok else "FAILED: fix the violations above")
    return 0 if ok else 1


if __name__ == "__main__":
    sys.exit(main())
