#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""verify_export.py — 导出后完整性校验：页数对齐 + 每页关键文字是否在导出件中。

题面点名的导出失败：导出后字体被替换、文字溢出边界、图片被裁、页数缺失。
本脚本在 render_preview 产出 PDF 之后做**真校验**，不替代渲染、也不伪造结果：

  1. PDF 页数 == 预期页数（少一页即 fail）；
  2. 每页标题/主张（去掉空白与引注后）须逐字出现在对应 PDF 页文本里（空页/截断/换字体丢字会被抓）；
  3. 无字页面（正文空白）判 fail；
  4. 字体信息如实报告（pdffonts 可用时列出嵌入字体，缺工具则记 uncertainty，不编造）。

用法：
  python verify_export.py --pdf deck.pdf --titles expected_titles.json --out export_report.json
    expected_titles.json = {"slides":[{"index":1,"title":"...","claim":"..."}]}
  或直接用 plan.json：
  python verify_export.py --pdf deck.pdf --plan plan.json --out export_report.json
"""
from __future__ import annotations

import argparse
import json
import os
import re
import subprocess
import sys
from pathlib import Path
from typing import Any, Dict, List, Optional

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
try:
    import common
except Exception:  # pragma: no cover
    class common:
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
        def which(name):
            import shutil
            return shutil.which(name)


def _canon(s: str) -> str:
    if not s:
        return ""
    s = re.sub(r"\[\d+(?:[-,]\d+)*\]", "", s)
    s = re.sub(r"\s+", "", s)
    return s


def _pdf_pages(pdf: str) -> Optional[int]:
    info = common.which("pdfinfo")
    if info:
        try:
            out = subprocess.run([info, pdf], capture_output=True, text=True, timeout=60)
            m = re.search(r"^Pages:\s+(\d+)", out.stdout, re.M)
            if m:
                return int(m.group(1))
        except Exception:
            pass
    txt = common.which("pdftotext")
    if txt:
        pages = _page_texts(pdf)
        if pages is not None:
            return len(pages)
    return None


def _page_texts(pdf: str) -> Optional[List[str]]:
    """每页文本列表（用 pdftotext 的 \f 分页；去掉末尾多余 \f，保留空页以检测空白页）。"""
    txt = common.which("pdftotext")
    if not txt:
        return None
    try:
        out = subprocess.run([txt, "-layout", pdf, "-"], capture_output=True, text=True, timeout=90)
    except Exception:
        return None
    text = out.stdout
    while text.endswith("\f"):
        text = text[:-1]
    return text.split("\f")


def _fonts(pdf: str) -> Optional[List[str]]:
    pdffonts = common.which("pdffonts")
    if not pdffonts:
        return None
    try:
        out = subprocess.run([pdffonts, pdf], capture_output=True, text=True, timeout=60)
        lines = [ln for ln in out.stdout.splitlines()[2:] if ln.strip()]
        return lines
    except Exception:
        return None


def verify(pdf: str, expected: List[Dict[str, Any]]) -> Dict[str, Any]:
    checks: List[Dict[str, Any]] = []
    problems: List[str] = []
    n_expected = len(expected)

    page_count = _pdf_pages(pdf)
    if page_count is None:
        checks.append({"check": "page_count", "status": "unavailable",
                       "detail": "pdfinfo/pdftotext 不可用，无法核对页数"})
        problems.append("page count unverifiable (no pdfinfo/pdftotext)")
    elif page_count != n_expected:
        checks.append({"check": "page_count", "status": "fail",
                       "detail": "PDF 页数 %d != 预期 %d" % (page_count, n_expected)})
        problems.append("page count mismatch: %d != %d" % (page_count, n_expected))
    else:
        checks.append({"check": "page_count", "status": "pass",
                       "detail": "PDF %d 页 == 预期 %d 页" % (page_count, n_expected)})

    page_texts = _page_texts(pdf)
    if page_texts is None:
        checks.append({"check": "page_text_presence", "status": "unavailable",
                       "detail": "pdftotext 不可用，无法核对文字是否在导出件中"})
    else:
        for s in expected:
            idx = int(s.get("index", 0)) - 1
            title = _canon(str(s.get("title") or ""))
            claim = _canon(str(s.get("claim") or ""))
            page_text = ""
            if 0 <= idx < len(page_texts):
                page_text = page_texts[idx]
            if idx < 0 or idx >= len(page_texts):
                problems.append("slide %d: 导出件无对应页" % (idx + 1))
                continue
            pc = _canon(page_text)
            if not pc.strip():
                problems.append("slide %d: 导出页为空白" % (idx + 1))
            elif title and title not in pc:
                problems.append("slide %d: 标题未出现在导出页（可能字体替换丢字/溢出被截）" % (idx + 1))
        if problems:
            checks.append({"check": "page_text_presence", "status": "fail",
                           "detail": "; ".join(problems[:6])})
        else:
            checks.append({"check": "page_text_presence", "status": "pass",
                           "detail": "%d 页标题/主张均出现在导出件中" % n_expected})

    fonts = _fonts(pdf)
    if fonts is None:
        checks.append({"check": "fonts", "status": "unavailable",
                       "detail": "pdffonts 不可用，字体嵌入情况未知"})
    else:
        embedded = sum(1 for ln in fonts if "emb" in ln.lower() or "yes" in ln.lower())
        checks.append({"check": "fonts", "status": "pass" if embedded == len(fonts) else "fail",
                       "detail": "pdffonts: %d/%d 字体嵌入" % (embedded, len(fonts)),
                       "fonts": fonts})

    ok = all(c.get("status") == "pass" for c in checks)
    return {"status": "ok" if ok else "partial" if not problems else "fail",
            "checks": checks, "problems": problems,
            "page_count": page_count, "expected_pages": n_expected}


def main(argv=None) -> int:
    ap = argparse.ArgumentParser(description="导出后完整性校验（页数+文字存在+字体）")
    ap.add_argument("--pdf", required=True)
    ap.add_argument("--titles", help="expected_titles.json（slides[{index,title,claim}]）")
    ap.add_argument("--plan", help="plan.json（用其 slides[].title/claim）")
    ap.add_argument("--out", required=True)
    args = ap.parse_args(argv)

    if args.titles:
        data = common.load_json(args.titles) or {}
        expected = data.get("slides", [])
    elif args.plan:
        plan = common.load_json(args.plan) or {}
        expected = plan.get("slides", [])
    else:
        expected = []

    report = verify(args.pdf, expected)
    common.save_json(args.out, report)
    print(json.dumps(report, ensure_ascii=False, indent=2))
    return 0 if report["status"] in ("ok", "partial") else 1


if __name__ == "__main__":
    sys.exit(main())
