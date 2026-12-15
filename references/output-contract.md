# 输出契约与字段说明

## 目录约定

- `/app/work/`：中间产物（inventory、spine、audience_plan、plan.json、deck.pptx、preview）。
- `/app/output/`：最终交付物，评审只看这里。

最终交付物：

```
/app/output/
├── result.json            # 总结果（含 case_id 与 output_contract 声明的全部字段）
├── deck.pptx              # 可编辑演示文件（编辑实际模板得到）
├── speaker_notes.md       # 每页讲稿（口语、含过渡与时间提示）
├── evidence_map.json      # 页号 → claim + evidence 的完整映射
├── preview/               # 渲染出的 PDF/PNG 预览（deck.pdf、slide_01.png …）
└── (可选) change_log.md   # 关键取舍与修改记录
```

## plan.json 字段

```json
{
  "case_id": "…",
  "talk_goal": "一句可检验目标",
  "audience": "defense|group_meeting|review|collaborator|custom",
  "audience_profile": "自由文本：先验知识/关注点/质疑",
  "title": "汇报标题",
  "duration_seconds": 900,
  "qa_reserve_seconds": 180,
  "max_slides": 12,
  "source_refs": [{"path": "…", "role": "paper|template|starting_deck|supplement"}],
  "spine": {
    "research_question": "…",
    "method": "…",
    "results": ["…"],
    "limitations": ["…"]
  },
  "slides": [
    {
      "index": 1,
      "title": "…",
      "claim": "该页唯一主张（一句话）",
      "claim_type": "measurement|stated_conclusion|inference|context",
      "evidence_strength": "strong|moderate|weak|unverified",
      "points": ["支撑要点1", "支撑要点2"],
      "figures": [{"id": "Fig. 3", "page": 7, "caption": "…", "image_path": "figures/fig3.png"}],
      "table": {"header": ["列名1", "列名2"], "rows": [["值1", "值2"]]},
      "evidence": [{"section": "3.2", "figure_or_table": "Fig. 3", "page": 7, "quote": "逐字原文", "role": "support"}],
      "notes": "讲稿：说什么、指哪里、用多少秒",
      "transition": "衔接下一句",
      "time_seconds": 75,
      "qa": ["该页可能被追问的问题"],
      "backup_for": null
    }
  ],
  "backup_slides": [],
  "qa_prep": [{"question": "…", "answer": ["…"], "locator": {"section": "…", "page": 7}, "slide": 5}],
  "omissions": [{"item": "…", "why": "…", "disposition": "dropped|moved_to_backup|merged"}]
}
```

必填字段：`case_id`、`talk_goal`、`audience`、`duration_seconds`、`max_slides`、`slides[]`。
`omissions` 记录**从源材料到成稿的取舍**（砍了什么、为什么、去向），供第三方独立复核；`disposition` 取
`dropped`（删除）/ `moved_to_backup`（转备用页）/ `merged`（并入他页）。缺它会触发校验警告。

`figures[]` 的 `image_path` 可选但强烈建议填：指向从源材料渲染出的图表 PNG（相对 plan.json 所在目录）。
build_deck.py 会把它挂到页面右侧；不填则页面只有「证据：Fig. N (p.M)」文字引用，无真实图。`figures[].caption`
须逐字来自源材料（validate 会核对，防止张冠李戴）。`table` 可选：`header` + `rows`，build_deck.py 渲染为真实表格；
大表格只保留关键行/列（每页 ≤6 行），完整表格转备用页或备注。每页图最多 2 张。
`slides[]` 每项必填：`index`、`title`、`claim`、`evidence[]`（非空）、`notes`、`time_seconds`。
`evidence[]` 每项必填：`section`、`figure_or_table`、`page`、`quote`、`role`。

## validate_plan.py 校验项

`python validate_plan.py work/plan.json [--duration S] [--max-slides N] [--source-text work/source_text.json]`：

结构/闭环（无 `--source-text` 也执行）：

1. JSON 可解析、字段齐全；`slides` 非空、`index` 从 1 连续；
2. 任何字段不得残留 `PLACEHOLDER` 占位值（从模板复制后忘记填空会被逐条报出；`--allow-placeholders` 仅用于校验模板骨架本身）；
2. 闭环字段：`talk_goal` 非空、`audience` 在允许集合内、`spine` 四要素（research_question/method/results/limitations）齐全；
3. 每页 `claim` 非空且 `evidence` 非空；每条 `evidence` 有 `section`/`figure_or_table`/`page`/`quote`/`role`；
4. `notes` 非空，且 `notes` 不得与 `claim`+`points` 逐字重复（页与讲稿分离）；
5. `time_seconds` 合计 ≤ `duration_seconds − qa_reserve_seconds`（扣掉问答预留后的可用讲述秒数）；页数 ≤ `max_slides`；
6. `qa_prep` 非空，每条有 `question` 与 `answer`。

证据核对（仅当 `--source-text` 给出；`source_text.json` = `{"text":"…","pages":[{"page":1,"text":"…"}]}`）：

7. 每条 `quote` 去掉引注 `[n]`、标点、换行后，是否在源材料全文里逐字出现；不在 → 违规（防编造/凭记忆转述）；
8. 每条 `figure_or_table` 编号是否在源材料出现；不在 → 违规；
9. 每条 `page` 是否落在 `pages` 的页码范围内；越界 → 违规；
10. `figures[].caption` 图注是否在源材料逐字出现；不在 → 违规（防图表张冠李戴）；
11. `claim` 中的数字是否能在 `evidence[].quote` 里找到原文锚点；找不到 → 预警（数值被改写的风险）；
12. 跨页 `claim` 不得重复（重复 → 违规）；页标题 >80 字符、claim 多句 → 预警。

任一不满足 → 非零退出并逐条打印，按报错修改后重跑。

## verify_deck.py 校验项（对最终成品，非空转）

`python verify_deck.py --plan plan.json --deck deck.pptx [--evidence-map evidence_map.json] [--notes speaker_notes.md]`：

1. deck 可打开、页数 == 计划页数、仍保留母版/版式；
2. 每页标题 == 计划标题，且非「Click to add title / 单击此处添加」等占位文案（即模板占位确已被替换）；
3. 每页正文载有该页 `claim`，备注非空且与计划对应；
4. 计划里声明的每个图表编号（如 `Fig. 3`）确在该页正文或备注中出现（图真挂在该页，不是只在压缩包里）；
5. `evidence_map.json` 每页一条、claim 与 evidence 非空；`speaker_notes.md` 每页一节。

任一不满足 → 非零退出并逐条打印。这一步抓住的是「空页面 / 占位没替换 / 图没挂上 / 备注缺失」等真实缺陷。

## result.json 字段

`result.json` = 标准字段 + `case.json.output_contract` 声明的字段（**原样字段名，一个不落**）。

标准字段：

| 字段 | 含义 |
|---|---|
| `case_id` | 本次案例标识 |
| `status` | `success`（全部交付）\| `partial`（部分交付）\| `failed`（无法运行） |
| `summary` | 一句话可复核的完成情况 |
| `deliverables` | 产物相对路径（deck/notes/evidence_map/previews/plan） |
| `sources` | 实际使用的源文件与角色 |
| `uncertainty` | 未核验/低置信的条目及原因 |
| `limits` | 缺图、低清、公式丢失、字体替换、导出失败、超时等 |
| `assumptions` | 缺失字段的默认值与假设 |
| `change_log` | 关键取舍（删了什么、为什么、何时） |

写 `result.json` 时把 `case.json.output_contract` 里列出的字段逐个映射到实际产物路径或内容；找不到对应产物就填 `null` 并在 `limits` 说明，不删字段。

## 诚实与可复核的底线

- 数字、图表、引用必须来自实际读到的源材料；不编造未发生的渲染、不编造基准分。
- 部分结果必须标 `partial` 并写清「缺什么、为什么、怎么补」。
- 每一步的取舍（砍了哪页、换了什么图、为什么）进 `change_log`，让第三方能沿 `plan.json → deck.pptx → evidence_map.json` 复核。
