# 使用说明

## 环境

- Python 3.8+。主要脚本只用标准库；`build_deck.py` 与 `verify_deck.py` 需要 python-pptx（缺失时
  `build_pptx.py` 提供纯标准库 OOXML 回退，`harbor_run.py` 自动切换）。
- 渲染预览需要 LibreOffice（`soffice --headless`）+ pdftoppm 或 PyMuPDF；无 LibreOffice 时如实报告
  `render.status=unavailable`，不伪造预览。
- 论文 PDF 文本抽取依次尝试 pdftotext → PyMuPDF(fitz) → pypdf/PyPDF2。

## 调用（两条命令）

```bash
# 阶段 A：探测 -> 抽取 -> 脚手架 plan.json
python scripts/harbor_run.py /input/case.json /app/work /app/output
# 此时由 LLM 填 /app/work/plan.json（claim/evidence/notes/qa_prep/omissions）
# 阶段 B：校验 -> 建 deck -> 成品校验 -> 渲染 -> result.json
python scripts/harbor_run.py /input/case.json /app/work /app/output
```

## 单步脚本

| 脚本 | 用途 | 用法 |
|-|-|-|
| `extract_paper.py` | 论文→骨架 + source_text | `extract_paper.py <paper> [paper.json] [--source-text st.json]` |
| `scaffold_plan.py` | 骨架→plan 脚手架 | `scaffold_plan.py <paper.json> <case.json> [plan.json]` |
| `validate_plan.py` | plan 结构/证据/时长校验 | `validate_plan.py plan.json [--source-text st.json] [--duration S] [--max-slides N]` |
| `build_deck.py` | plan→可编辑 PPTX（python-pptx，用模板） | `build_deck.py --plan plan.json [--template t.pptx] --out deck.pptx` |
| `build_pptx.py` | plan→PPTX（纯标准库 OOXML 回退） | `build_pptx.py plan.json [out.pptx] [--template t.pptx]` |
| `verify_deck.py` | 成品内容校验 | `verify_deck.py --plan plan.json --deck deck.pptx [--evidence-map …] [--notes …]` |
| `render_preview.py` | PPTX→PDF/PNG | `render_preview.py deck.pptx [out_dir]` |
| `make_result.py` | result.json 骨架 | `make_result.py --plan plan.json [--case case.json] --out result.json` |
| `harbor_run.py` | 一键编排（两阶段） | `harbor_run.py case.json work out` |
| `baseline_compare.py` | 朴素基线 8 维对照 | `baseline_compare.py paper.json plan.json [case.json]` |
| `measure_efficiency.py` | 端到端耗时 + 自动化操作数 | `measure_efficiency.py` |
| `stability_test.py` | 确定性回归 | `stability_test.py` |
| `negative_controls_test.py` | 校验反例回归 | `negative_controls_test.py` |
| `exception_test.py` | 六类异常处置回归 | `exception_test.py` |
| `template_preservation_test.py` | 模板母版/起始稿真实使用回归 | `template_preservation_test.py` |
| `real_pdf_test.py` | 真实 PDF 端到端回归（夹具用 fpdf2，仅测试依赖） | `real_pdf_test.py` |
| `harbor_integration_test.py` | 全流程集成回归（真实 PDF+模板+cases，跑 harbor_run 两阶段） | `harbor_integration_test.py` |
| `chinese_paper_test.py` | 中文论文全链路回归（中文序号标题/CJK 保留） | `chinese_paper_test.py` |

## 关键字段（plan.json）

必填：`case_id`、`talk_goal`、`audience`、`duration_seconds`、`max_slides`、`slides[]`。
每页必填：`index`、`title`、`claim`、`evidence[]`（非空）、`notes`、`time_seconds`。
每条 evidence 必填：`section`、`figure_or_table`、`page`、`quote`（逐字）、`role`（support/context/contrast）。
完整字段见 references/output-contract.md。

## 限制

- 规则抽取是候选，必须由 LLM 回原文核对数字/图表编号/结论。
- 跨页长表格、多图并列的精细排版超出纯 OOXML 生成器能力，按「占位符 + 图注」处理并在备注写明。
- 页数上限由约束给定；超限先砍背景、再砍次级结果，保留结论页。
