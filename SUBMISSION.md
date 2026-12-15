# 学术 PPT 模板与格式适配 —— 提交说明

## 好任务

把一套学术演示稿迁到新模板，并非换配色就结束：母版、版式、占位符、主题字体与主题色要真正继承，图片要等比缩放，页脚/页码/标题位/字号层级要整册一致，导出件要与 pptx 渲染一致。现有 Agent 最常见的失败是：论文原文整段粘进默认模板（母版与版式并未真正继承）、文本框溢出后靠把字号压到不可读来硬塞、图表图片被拉伸变形、图号与正文引用错位、只修封面和前三页而其余页面仍是旧模板、导出 PDF 后字体被替换图片丢失。

本 Skill 负责「把源论文与图表真正套进指定模板」：识别目标模板的母版/版式/占位符结构，把起始 deck 的标题/正文/备注/图片写入正确版式，保留主题字体与主题色，图片按容器等比缩放，并机器校验母版/版式继承、主题字体颜色、图表比例、批量一致性与导出渲染。同时保留论文→PPT 生成与局部编辑能力（三条链路）。

## 好作品

**怎么用**（两条命令，LLM 只做中间的判断）：

```bash
# 阶段 A：探测案例 -> 抽取论文 -> 脚手架 plan.json
python scripts/harbor_run.py /input/case.json /app/work /app/output
# 由 LLM 填 /app/work/plan.json（页级 claim + evidence + notes + qa_prep + omissions）
# 阶段 B：校验 -> 建 deck -> 成品校验 -> 渲染 -> result.json
python scripts/harbor_run.py /input/case.json /app/work /app/output
```

**关键流程（生成）**：候选抽取 → LLM 写 plan.json（每页一句 claim + 逐字 quote 的证据定位 + 讲稿 + 问答 + 取舍记录）→
`validate_plan.py`（含「quote 是否真在原文 / 图表编号是否存在 / 页码是否越界」的逐字核对）→
`build_deck.py`（python-pptx，复用模板母版/版式，缺 python-pptx 时 `build_pptx.py` 纯标准库 OOXML 回退）→
`verify_deck.py`（核对成品标题/claim/备注/图表真实挂上/无占位残留）→ LibreOffice 渲染 PDF/PNG → `result.json`。

**关键流程（编辑）**：`edit_deck.py extract` 抽起始 deck 结构 → LLM 填 `edit_sheet.json`（可编辑动作：
reword_claim/rewrite_notes/compress/expand/change_audience/change_language/retitle/reorder/add/delete/add_evidence_note）→
`edit_deck.py apply`（**白名单放行、禁改科学事实**：改数字/图号/引用/单位/表数据一律拒绝，确需改须 `source_quote`
逐字命中材料；只改文本与页序，保留母版/版式/配色/字体）→ 版本快照 + 逐页 diff + `version_log.json` →
`edit_deck.py rollback` 可回退 → 渲染 → `result.json`。

**关键流程（模板适配，本题核心）**：`template_adapter.py probe-template` 读模板母版/版式/占位符 + 主题字体/色 →
`template_adapter.py adapt` 按页角色（title/section/content/closing）选版式、标题/正文/备注写入对应占位符、图片等比缩放 →
`template_adapter.py verify` 五闸校验（版式真来自模板母版 / 主题字体色未漂移 / 图片未拉伸 / 批量版式一致 / 内容未改事实）→
渲染 + `verify_export.py` 导出校验 → `result.json`。

**输入**：`/input/case.json` + `task.md` + 论文材料（PDF）+ 可选模板（.pptx）。
**输出**：`deck.pptx`（可编辑）+ `speaker_notes.md`（讲稿）+ `evidence_map.json`（页级证据映射）+ `preview/`（PDF/PNG）+
`plan.json` + `result.json`（case_id + output_contract 全字段 + 状态/来源/不确定性/取舍记录）。

**关键技术点**：
- 显式 plan.json 中间表示，把 LLM 判断与确定性构建分离；证据 `quote` 逐字核对防编造；
- 模板母版/版式复用；无模板用内置 16:9；
- 纯标准库 OOXML 回退（zipfile + XML），任何 Python 环境可跑，不依赖网络或 python-pptx；
- 18 项负对照证明校验「坏例必 fail」，8 维 baseline 对照证明增益。

## 好效果

同输入、同约束做「朴素基线（按章节贴段落，无 claim/evidence/notes/qa/取舍）vs 本 Skill」的 8 维对照：
朴素基线在 claim/evidence/notes/spine/时长闭环/qa/omissions 等维几乎全 0，Skill 全 1（见 baseline_compare.py 输出）。
`validate_plan.py` 的逐字核对能抓住「quote 不在原文 / 图表编号不存在 / 图注张冠李戴 / 页码越界 / 备注复读页面 /
跨页重复主张 / claim 数字无原文锚点 / 示意图当数据 / 他人结果当本文结果 / 时长超限 / redraw 图缺数据 / 图 kind 非法」
等真实缺陷；`edit_deck.py` 的编辑白名单能抓住「改数字/图号/引用/单位/表数据」等事实篡改（无 source_quote 逐字命中即拒绝），
并验证「改 A 页不动 B 页」「母版/版式保留」「仅目标页 touched」「回退还原」（negative_controls_test.py 35/35，含导出页数不齐/每页标题缺失/编辑只改目标页/回退等反例）。导出后校验由
`verify_export.py` 负责（PDF 页数对齐 + 每页标题逐字在导出件 + 字体嵌入如实报告）。六类异常（页数超限/缺图/不可提取 PDF/模板占位符不足/字体缺失/渲染器缺失）
人造触发均有诚实降级（exception_test.py 6/6）。模板真实使用由 template_preservation_test.py 证明（母版页脚/版式保留、起始稿就地编辑、旧图清除）；
**模板适配**由 template_adapter_test.py 证明（5/5 反例：正向 6/6、拉伸图片→aspect fail、伪造文字→content fail、主题字体漂移→font fail、
非模板版式→layouts fail）。真实 PDF
端到端由 real_pdf_test.py 证明（pdftotext 抽取标题/章节/图注/表注/页码拆分/数字原样，7 项）。稳定性测试覆盖
抽取/脚手架/纯 OOXML 与 python-pptx 两种构建的确定性（5/5）。确定性流水线端到端约 1 秒、自动化 6 项原本需手动的操作、
18 项自动校验（measure_efficiency.py，人工修改页数下降的代理指标），LLM 只写 plan.json；大表格渲染为真实表格、
多图并排列各有明确规则。

正式 3 案例的实际效果由平台 DeepSeek Harness 对照基础 Agent 运行得出；本仓库不预置正式案例答案。
