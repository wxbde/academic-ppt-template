# 评分对齐（ppt-c7b80f0d）

本表说明提交材料如何支撑题目评分维度（100 + GitHub 5）。

| 评分维度 | 分值 | 支撑点（文件 / 机制） |
|-|-|-|
| 实际效果·完成度 | 15 | SKILL.md 工作流；harbor_run.py 两阶段端到端：论文→plan→可编辑 PPTX→PDF/PNG→result.json |
| 实际效果·正确性 | 15 | 数字/单位/图表编号逐字搬运 + validate_plan.py 的 quote 逐字核对 / 图表编号存在性 / 图注张冠李戴 / claim 数字原文锚点 / 示意图当数据 / 他人结果当本文结果 / 页码越界；verify_deck.py 核对成品标题/claim/图表真实挂上 |
| 实际效果·完整性 | 5 | 六要素覆盖：主线(spine)/页结构(slides)/图表引用(figures+evidence)/讲解(notes+speaker_notes.md)/模板(build_deck 复用母版，template_preservation_test 验证)/渲染(preview) |
| 实际效果·可核验 | 5 | evidence_map.json 每页→章节/图表/页码/原文；plan.json + validation 保留；render_record |
| 使用增益·质量 | 15 | baseline_compare.py 8 维对照（naive 0.25 → skill 1.0）；跨页不复读 + 一页一句校验 |
| 使用增益·效率 | 5 | measure_efficiency.py：端到端约 1.7s、6 项自动化操作、18 项自动校验（人工修改页数下降代理）；LLM 只写 plan.json |
| 使用增益·可验证 | 5 | 同输入同约束对照 + stability_test.py 确定性 + negative_controls_test.py 反例（23/23）+ template_preservation_test.py + real_pdf_test.py |
| 创新·能力 | 5 | 证据逐字核对、页级主张、问答准备、取舍记录 |
| 创新·方法 | 5 | 显式 plan.json 中间表示 + 纯标准库 OOXML 回退 |
| 创新·证据 | 5 | docs/innovation_evidence.md + negative_controls 18/18 |
| 可靠·易用 | 3 | docs/usage.md；两阶段命令；脚本单步可跑 |
| 可靠·稳定 | 4 | stability_test.py；纯 OOXML 无环境依赖；python-pptx 回退 |
| 可靠·异常 | 3 | SKILL.md 异常表 + exception_test.py 六类异常人造触发（页数超限/缺图/不可提取 PDF/模板占位符不足/字体缺失/渲染器缺失） |
| 生态·文档 | 3 | docs/usage.md、CHANGELOG.md、references/（output-contract、audience-and-duration、evidence-mapping）、SUBMISSION.md |
| 生态·复用 | 4 | plan.template.json、theme_default.json、examples/minimal_example、脚本库 |
| 生态·分享 | 3 | GITHUB_URL.txt + SUBMISSION.md 好任务/好作品/好效果 |
| GitHub | 5 | GITHUB_URL.txt 指向公开仓库 |
