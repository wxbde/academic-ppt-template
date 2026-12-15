# 最小调用示例

这是**示意**输入与输出，用于说明接口和完整使用流程，不冒充正式案例结果。

## 输入

- `paper.md`：一段示意论文材料（问题/方法/结果/限制）。
- `case.json`：`{"case_id": "mock-paper-case-01", "paper": "paper.md", "audience": "review",
  "duration_seconds": 600, "qa_reserve_seconds": 120, "max_slides": 6, "output_contract": {...}}`。
- `plan.json`：已由 LLM 填好的页级计划（6 页，每页 claim + 逐字 quote 的 evidence + 讲稿 + 时间 + qa_prep + omissions）。

## 调用

```bash
python scripts/harbor_run.py examples/minimal_example/case.json \
    examples/minimal_example/work examples/minimal_example/output
```

## 示意输出

- `output/deck.pptx`：6 页可编辑演示（16:9，内置母版；有模板则复用模板）。
- `output/speaker_notes.md`：每页讲稿一节。
- `output/evidence_map.json`：每页 claim + 全部 evidence（章节/图表/页码/原文）。
- `output/preview/`：PDF + PNG（LibreOffice 可用时）。
- `output/result.json`：case_id + status + deliverables + sources + uncertainty + limits + change_log +
  output_contract 字段。

> 以上是示例，正式 3 案例的实际效果由平台固定案例运行得出。
