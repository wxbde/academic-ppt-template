# 最小调用示例（示意，非正式案例答案）

> 本节输入、论文与输出均为**编造的示意数据**，只用于说明接口与流程，不冒充任何正式案例结果。
> 正式案例由平台提供，运行时应以 `/input/case.json` 与真实论文为准。

## 输入（示意 `/input/case.json`）

```json
{
  "case_id": "demo-001",
  "audience": "review",
  "duration_seconds": 600,
  "max_slides": 8,
  "goal": "让评审认可结论的证据强度",
  "source": {"path": "/input/paper.pdf", "type": "pdf"},
  "template": {"path": "/input/template.pptx"},
  "output_contract": ["deck", "speaker_notes", "evidence_map", "previews"]
}
```

## 调用方式

```bash
# 1. 抽取全文（示意）→ source_text.json 格式 {"text":"…","pages":[{"page":1,"text":"…"}]}
pdf-text-tool /input/paper.pdf --out /app/work/source_text.json

# 1.5 需要上页的图表：pdf-render-tool 渲染出图区 PNG 存 /app/work/figures/，
#     并把相对路径写进 plan.json 的 figures[].image_path（build_deck 会挂到页右侧）

# 2. 写计划 /app/work/plan.json，然后校验（含证据与源材料逐字核对、无占位残留）
python /skills/weekly-skill/scripts/validate_plan.py /app/work/plan.json \
  --duration 600 --max-slides 8 --source-text /app/work/source_text.json

# 3. 生成可编辑 deck
python /skills/weekly-skill/scripts/build_deck.py \
  --plan /app/work/plan.json --template /input/template.pptx --out /app/work/deck.pptx

# 4. 成品校验
python /skills/weekly-skill/scripts/verify_deck.py \
  --plan /app/work/plan.json --deck /app/work/deck.pptx \
  --evidence-map /app/work/evidence_map.json --notes /app/work/speaker_notes.md

# 5. 渲染复核（office-renderer 出 PDF/PNG 到 preview/），再写 result.json 骨架并复制最终产物
python /skills/weekly-skill/scripts/make_result.py \
  --plan /app/work/plan.json --case /input/case.json --out /app/output/result.json
# 把 deck.pptx、speaker_notes.md、evidence_map.json、plan.json、figures/、preview/ 复制到 /app/output/
```

## 示意 plan.json（节选）

```json
{
  "case_id": "demo-001",
  "talk_goal": "让评审认可结论的证据强度",
  "audience": "review",
  "duration_seconds": 600,
  "qa_reserve_seconds": 120,
  "max_slides": 8,
  "slides": [
    {
      "index": 1,
      "title": "研究问题",
      "claim": "现有方法在 X 场景下无法给出可信估计",
      "claim_type": "context",
      "evidence_strength": "moderate",
      "points": ["X 场景的三个特征", "现有方法的两个缺口"],
      "figures": [],
      "evidence": [
        {"section": "1.2", "figure_or_table": null, "page": 2,
         "quote": "……（示意原文）……", "role": "context"}
      ],
      "notes": "开场一句讲清我们为什么做这件事：……（示意讲稿）",
      "transition": "既然现有方法不够，我们的方法怎么补这个缺口？",
      "time_seconds": 60,
      "qa": ["X 场景为什么不能用现有方法？"],
      "backup_for": null
    }
  ],
  "qa_prep": [
    {"question": "对照是否充分？", "answer": ["与 baseline 对比见 Fig.2"],
     "locator": {"section": "4.1", "page": 9}, "slide": 5}
  ],
  "omissions": [
    {"item": "省略其余变体分析", "why": "评审只需关键消融", "disposition": "dropped"},
    {"item": "完整推导", "why": "篇幅限制", "disposition": "moved_to_backup"}
  ]
}
```

## 示意输出（标注为示例）

- `deck.pptx`：8 页，复用模板母版与版式，每页含标题、一句主张、支撑要点与讲稿备注。
- `speaker_notes.md`：每页口语讲稿 + 过渡 + 时间提示。
- `evidence_map.json`：页号 → 主张 + 证据定位（章节/图表/页码/原文摘录）。
- `preview/deck.pdf` 与 `preview/slide_01.png`：渲染预览。
- `result.json`：`case_id` + `output_contract` 声明的 `deck/speaker_notes/evidence_map/previews` 四个字段 + `status/sources/uncertainty/limits/assumptions/change_log`。
