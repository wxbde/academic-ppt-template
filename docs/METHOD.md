# 使用与方法说明（academic-presentation-organizer）

## 这是什么

一个面向 Agent 的 Skill：把已有科研材料（论文/研究报告/项目材料）组织成**按听众与时长裁剪、证据可追溯、可编辑**的学术汇报，交付幻灯片、讲稿/备注、问答准备、页级证据映射与渲染预览。它只负责「从已有材料到可讲页面」的组织与交付，不负责论文精读成稿、不负责从原始数据新绘科研图。

## 输入

- 源材料：论文 PDF（或研究报告、补充材料），可含图表；
- 约束：听众（组会/答辩/评审/合作者或自定义）、总时长、页数上限、汇报目标；
- 可选：可编辑模板（含母版/版式）或需改写的起始 deck；
- 可选：`output_contract`——结果文件必须包含的字段清单。

运行时入口通常是 `/input/case.json` + `/input/task.md` + `environment/resources.yaml`；工作目录 `/app/work`，最终产物写 `/app/output`。

## 输出

| 文件 | 说明 |
|---|---|
| `deck.pptx` | 可编辑演示文件，沿用模板母版/版式/字体/配色 |
| `speaker_notes.md` | 每页讲稿（口语、含过渡与时间提示，不与页面文字重复） |
| `evidence_map.json` | 页号 → 主张 + 全部证据定位（章节/图表/页码/原文摘录） |
| `preview/` | 渲染出的 PDF/PNG，供核验排版与图表 |
| `result.json` | `case_id` + `output_contract` 声明的全部字段 + 标准状态字段 |
| `plan.json`（中间） | 页级计划，可独立复核取舍 |

## 依赖与环境

- Python ≥3.9；`validate_plan.py` 仅用标准库、零第三方依赖。
- `build_deck.py`、`verify_deck.py` 需要 `python-pptx`（缺则 `pip install python-pptx`）。
- 运行环境工具：pdf-text-tool / pdf-render-tool / ocr-tool（读源材料）、office-renderer（渲染）、font-discovery（字体）、scientific-python（执行 Python）。
- 脚本是加速器、非唯一路径：无 shell 时用 scientific-python 直接执行脚本文件；无 Python 时按 `references/output-contract.md` 的校验项手动自查，效果等同。
- 可复用模板：`assets/plan.template.json`（复制后填空即得 plan.json）。

## 完整调用步骤

1. 读入 `/input/case.json`、`task.md`、源材料全文（pdf-text-tool）与模板（office-renderer/python-pptx）。
2. 抽取研究主线到 `work/spine.md`（问题/方法/结果/限制，各附来源定位）。
3. 按 `references/audience-and-duration.md` 定目标、听众画像、页骨架、页数与时长预算，写 `work/audience_plan.md`。
4. 复制 `assets/plan.template.json` 为 `work/plan.json` 填空（每页一句主张 + 证据 + 讲稿 + 时间），字段见 `references/output-contract.md`。
5. 校验：`python scripts/validate_plan.py work/plan.json --duration <秒> --max-slides <页数> --source-text work/source_text.json`，逐条修到通过（`--source-text` 会核对每条引文/图表编号/页码是否真在原文）。
6. 生成：`python scripts/build_deck.py --plan work/plan.json --template <模板.pptx> --out work/deck.pptx`。
7. 成品校验：`python scripts/verify_deck.py --plan work/plan.json --deck work/deck.pptx --evidence-map work/evidence_map.json --notes work/speaker_notes.md`（占位是否替换、图是否挂页、备注与证据映射是否逐页齐全）。
8. 渲染复核：office-renderer 导出 PDF/PNG，逐页核对图表对应、公式/字体、文字溢出；有错回改后重渲染。
9. 汇总：`python scripts/make_result.py --plan work/plan.json --case /input/case.json --out /app/output/result.json` 生成骨架，再补全 `status/uncertainty/limits/change_log` 与每个 output_contract 字段；把 `work/` 下的 `deck.pptx`、`speaker_notes.md`、`evidence_map.json`、`plan.json`、`figures/`、`preview/` 一并复制到 `/app/output/`（后两者若存在），使导出链路可复现。

## 关键方法

- **证据优先**：页上每个论断都要有来源定位（章节/图表/页码/逐字原文），没有定位就删或标 `unverified`。
- **一页一句**：每页只讲一个主张，配一句可讲结论与支撑要点，避免「摘要+Results 逐段搬页」。
- **听众×时长倒推**：先定一句话目标，再按听众画像与每页 60–90 秒的预算决定页数、顺序与深度；超限按「先砍背景、再砍次级结果、不动核心结论」的顺序取舍。
- **讲稿与页面分离**：备注是「讲什么」、页面是「看什么」，二者不逐字重复。
- **强度匹配**：直接测量 > 作者结论 > 推断 > 背景假设，措辞与证据强度一致。
- **问答准备**：针对机制/数据/对照/局限预判追问，答不上就标「无准备」并进 `uncertainty`，不硬编。

## 适用场景与边界

适用：同一份研究面向不同听众/时长做不同讲法；组会、答辩、评审、合作会等场景；已有 deck 按新听众/时长重排。
不适用：论文写作/综述成稿；从原始数据新绘科研图；没有听众与时长约束的纯摘要压缩；需要领域专家判断的深度科研判断（本 Skill 只做组织与证据对齐，不做科学裁决）。

## 限制与已知风险

- 依赖运行环境提供 pdf-text-tool / pdf-render-tool / office-renderer 与 python-pptx；缺 python-pptx 时按脚本报错安装。
- 模板差异大，脚本尽力复用其母版/版式；极端自定义模板仍需人工微调，改动记录进 `change_log`。
- 证据定位的「页码/原文」依赖 PDF 文本层；扫描件需 ocr-tool，可能引入识别误差，须在 `uncertainty` 说明。
- 脚本不评估科学正确性，只做结构、证据与强度一致性校验。

## 失败处理

缺图/低清 → 标「图缺失/低清，以原文页为准」，不补造；公式/符号丢失 → 用文字或 LaTeX 描述并记录；字体缺失 → font-discovery 查可用字体替换并记录；模板冲突 → 保母版、保内容与证据，牺牲装饰；导出失败 → 至少交付可编辑源文件 + plan + evidence_map，标 `status: partial`；超时 → 优先保 plan/evidence_map/result.json 三个可复核文本，再保 deck，最后保渲染。

## 自查方法

1. `validate_plan.py --source-text` 全绿（目标/听众/主线/问答闭环、无占位残留、证据非空、时间/页数不超、备注不与页面重复、每条引文/图表/页码真在原文）。
2. `verify_deck.py` 全绿（占位已替换、图确挂页、备注与证据映射逐页齐全、页数一致）。
3. 逐页自问：这一页的主张能在 `evidence.quote` 里找到原文吗？数字一致吗？图表编号真实且对应吗？
4. 逐页核对 `preview/` 渲染：无溢出、无豆腐块、公式未丢。
5. `result.json` 里 `output_contract` 的每个字段都有值（找不到就 `null` + `limits` 说明），且 `case_id` 正确。

## 维护

改脚本只改 `submission/` 内的 `.md/.py/.json`，用真实论文 + 真实模板在临时目录复跑 `validate → build → verify`，并各跑一组负例（编造引文/编造图表/页码越界/数字错位/占位未替换）确认检查不空转。提交前 `python -m py_compile scripts/*.py` 并删除 `__pycache__` 与 `.log`。
