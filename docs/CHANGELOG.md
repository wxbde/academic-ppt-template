# 变更记录

## 2.5.0 (2026-12-15)

补题面方向 2/3/5 的机器校验（版式约束/字体颜色/批量一致性此前只查版式名一致）：

- **verify 新增三闸**：`font_hierarchy_consistent`（标题字号>正文字号，且标题字号跨内容页一致）、
  `title_position_consistent`（同一版式的页标题 left/top 一致）、`text_within_bounds`（无形状超出页面边界）。
- **template_adapter_test 5→8 项**：新增反例——正文字号>标题字号→font_hierarchy fail；
  同版式标题位置漂移→title_position fail；文本框越界→text_within_bounds fail。

## 2.4.0 (2026-12-15)

派生为「学术 PPT 模板与格式适配」技能（模板迁移链路），响应题面五个方向（模板套用/版式约束/字体颜色/图表适配/批量一致性）：

- **新增 `template_adapter.py`**（probe-template / adapt / verify 三子命令）：
  - `probe-template` 读模板母版/版式/每版式占位符(idx/type) + 主题字体(major/minor/EA) + 主题色(accent1-6)。
  - `adapt` 按页角色（title/section/content/closing）选模板版式，标题/正文/备注写入对应占位符，图片按容器**等比缩放**。
  - `verify` 五闸：`template_layouts_used`（版式真来自模板母版）、`theme_fonts_preserved`/`theme_colors_preserved`、
    `figure_aspect_preserved`（不拉伸）、`batch_layout_consistent`（同角色同版式）、`content_preserved`（事实未改）。
- **新增 `template_adapter_test.py`（5/5 反例）**：正向 adapt+verify 6/6；拉伸图片→aspect fail；伪造文字→content fail；
  主题字体漂移→theme_fonts fail；非模板版式→layouts fail。
- **harbor_run 第三条链路**：`starting_deck`+`template`（无编辑指令）→ 迁移 + 校验 + 导出，失败记 limits 降 partial。
- 修 python-pptx 占位符枚举（TITLE=1/CENTER_TITLE=3/BODY=2/SUBTITLE=4/FOOTER=15），版式选择按真 BODY 而非 SUBTITLE。

## 2.3.0 (2026-12-15)

补「创新证据」与「编辑线稳定性」两处评分踩点：

- **innovation_evidence.md 补 3 个创新点**：起始稿局部编辑+编辑红线（白名单/母版保留）、版本迭代+回退+逐页 diff、
  导出后真校验；stale 数字 18/18 → 35/35。
- **stability_test.py 增编辑线确定性**：同一编辑两次结果一致（deterministic）、不同编辑结果不同（change_reflected），
  5→7 项；回应「多轮修改重复运行版式一致」的稳定性要求。

## 2.2.0 (2026-12-15)

补「导出渲染」这条突破方向（题面点名：导出后字体被替换/文字溢出/图片被裁）：

- **新增 `verify_export.py`**：在 render_preview 产出 PDF 后做真校验——PDF 页数==预期页数（少一页即 fail）、
  每页标题/主张去空白/引注后逐字出现在对应 PDF 页（抓空页/截断/换字体丢字）、字体嵌入情况（pdffonts 可用时
  如实报告，缺工具记 unavailable 不编造）。
- **harbor_run 双路径接入**：生成路径与编辑路径渲染后都跑 verify_export，失败记 limits 并降 partial；
  success 门槛从「render ok」收紧为「render ok + export ok」。
- **negative_controls_test.py** 新增导出反例（页数不齐 fail / 每页标题缺失 fail / 标题齐备 pass），32→35 项。
- 修 pdftotext 分页 bug：末尾多余 `\f` 导致页数 +1，改为去尾部 `\f` 再 split（保留空页以检测空白页）。

## 2.1.0 (2026-12-15)

按优化指令逐分踩点补强（编辑红线 + 图表分类）：

- **编辑红线可核验**：`edit_deck.apply_edits` 新增 `master_layout_preserved`（版式名 before/after 全等）、
  `touched_slides`/`untouched_slides`（逐页 diff 推出），写入 version_log 与 edit_report，直接回应
  「改一页时顺手改坏母版和后面所有页」的核心痛点。
- **negative_controls_test.py** 新增「改第 1 页不动第 2 页」「母版/版式保留」「仅目标页 touched」三项反例，30→32 项。
- **图表分类（reference vs redraw）**：plan 的 `figures[].kind` 区分「引用原图」与「从数据表重绘」；
  `validate_plan.py` 校验 `kind ∈ {reference,redraw}`、`redraw` 必须带 `data/chart_spec`（位图无数据只能 reference，
  不得臆造数据画图）、`reference` 无 image_path 预警；plan.template.json 补字段与说明。

## 2.0.0 (2026-12-15)

从「论文转 PPT」升级为「学术 PPT 生成与编辑」：在既有生成链路（主线抽取 → 页级主张+证据映射 → 校验 →
建 deck → 渲染）之上，新增**起始 deck 编辑 + 版本迭代 + 回退**链路，回应题面「生成与编辑」与
「Concrete editable presentation task: actual starting deck where edit/adapt requires one」。

- **新增 `edit_deck.py`**（三个子命令 extract/apply/rollback）：
  - `extract`：读起始 deck → `deck_structure.json`（每页 title/body/notes + 形状位置/版式名）。
  - `apply`：按 `edit_sheet.json` 应用编辑；**白名单放行、禁改科学事实**（改数字/图号/引用/单位/表数据一律拒绝，
    确需改须带 `source_quote` 且逐字命中材料）；只改文本与页序，**保留母版/版式/配色/字体**；
    写版本快照 + 逐页 diff + `version_log.json` + `edit_report.json`。
  - `rollback`：从版本快照回退到指定版本。
- **harbor_run 编辑路由**：探测 `starting_deck` + `edit_instructions`（递归直查，列表不被 flatten 吃掉）→ 编辑路径；
  非结构化文字指令则 scaffold `edit_sheet.json` 交 Agent 填后重跑。
- **negative_controls_test.py**：新增编辑反例（允许动作应用 / 禁改数字被拒 / 回退还原 / 版式页数保留），23→27 项。
- SKILL.md：新增「编辑流程」节 + 编辑白名单/硬门槛；name 改为 `academic-ppt-edit`。

## 0.8.0 (2026-12-14)

补中文论文支持（不同论文类型 × 可靠性矩阵）。

- common.read_text：先按 utf-8-sig 读，剥离 BOM（标题不再带 \ufeff）。
- extract_paper.py：新增中文序号标题识别（一、引言 / 二、方法 / 第一章）；摘要分隔符补全角冒号「：」；
  摘要截断支持中文序号标题。
- chinese_paper_test.py：中文论文全链路（抽取标题/章节/图注/摘要 → 校验 → 建 deck CJK 保留 → 成品校验）7 项。

## 0.7.0 (2026-12-14)

自检修复 + 全流程集成回归。

- harbor_run.py：修复 `sources` 被探测列表覆盖导致模板来源丢失的 bug（现合并 paper+template）；
  `uncertainty`/`limits` 改为列表拼接，不再因 make_result 产出非空而丢渲染/校验提示。
- harbor_integration_test.py：真实 PDF + 真实模板 + case.json 跑 harbor_run 两阶段，验证 deck/evidence_map/
  speaker_notes/result.json 全产物、output_contract 全字段、sources 含 paper+template、渲染缺失诚实 partial（9 项）。

## 0.6.0 (2026-12-14)

补真实 PDF 端到端验证与起始稿旧内容清除。

- real_pdf_test.py：用 fpdf2（仅测试夹具依赖，非运行时依赖）生成真实多页 PDF，验证 pdftotext 抽取标题/章节/
  图注/表注/页码拆分/数字原样保留（7 项）。
- build_deck.py：`remove_stale_content` 就地编辑起始稿时清除旧图片/旧表格，避免旧图残留。
- template_preservation_test.py：新增「旧图清除」反例，2→3 项。
- measure_efficiency.py：新增 n_automated_validation_checks（18 项自动校验 = 人工修改页数下降的代理指标）。

## 0.5.0 (2026-12-14)

补模板真实使用验证与两项科学正确性启发式。

- template_preservation_test.py：证明 build_deck.py 真实复用模板母版/版式（母版页脚保留、版式数量不变），
  起始稿就地编辑（旧内容清除、多余页移除、页脚保留）。
- validate_plan.py 两项启发式（WARNING）：measurement/stated_conclusion 引用示意/流程/框图 → 预警「示意图当数据」；
  第一人称 claim 但 quote 报告他人工作 → 预警「他人结果当本文结果」。
- negative_controls_test.py：新增 schematic-as-data、other-work-as-ours 两个反例，21→23 项。

## 0.4.0 (2026-12-14)

补图注/单位保留与表格渲染，负对照增至 21 项。

- validate_plan.py：`figures[].caption` 须逐字在源材料（防图表张冠李戴）；claim 数字须在 evidence quote 找到原文锚点（防数值改写）；
  一页一句判定不再把小数点当句号。
- build_deck.py + build_pptx.py：`table` 字段渲染为真实表格（纯 OOXML 回退渲染为分行文本）。
- 大表格/多图并列表规则：每页 ≤2 图、表格 ≤6 行，超出拆页或转备用页。
- negative_controls_test.py：新增图注不在源、跨页重复 claim、claim 数字无锚点三个反例，18→21 项。

## 0.3.0 (2026-12-14)

按评分标准逐点补强可靠性、效率与正确性。

- validate_plan.py：新增「跨页不复读」（同一 claim 不得在两页重复）、长标题预警（>80 字符）、一页一句预警（多句 claim）。
- build_deck.py：模板缺标题/正文占位符时回退到显式文本框，内容不静默丢失。
- exception_test.py：六类异常（页数超限/缺图/不可提取 PDF/模板占位符不足/字体缺失/渲染器缺失）人造触发并验证诚实降级。
- measure_efficiency.py：端到端耗时（约 1s）与 6 项自动化操作量化。

## 0.2.0 (2026-12-14)

对齐 Harbor 参考接口（plan.json schema），并加入独立验证。

- plan.json 中间表示：spine（research_question/method/results/limitations）、slides[]（claim/claim_type/
  evidence_strength/points/figures/evidence/notes/transition/time_seconds/qa）、qa_prep、omissions。
- validate_plan.py：结构/闭环/逐字核对（quote 在原文、图表编号存在、页码越界、备注不重复、时长闭环、索引连续）。
- build_deck.py：python-pptx 打开模板、复用母版/版式、编辑起始 deck、挂图、写 speaker_notes.md + evidence_map.json。
- verify_deck.py：成品级核对（页数/标题/claim/备注/图表真实挂上/占位残留/几何越界）。
- make_result.py：result.json 骨架（含 output_contract 字段映射）。
- harbor_run.py：两阶段编排（探测→抽取→脚手架 plan / 校验→建 deck→成品校验→渲染→result.json）。
- build_pptx.py：纯标准库 OOXML 回退，自动识别 plan.json，无 python-pptx 依赖。
- extract_paper.py：新增 source_text.json（{"text","pages"}）供逐字核对；Markdown 标题识别。
- scaffold_plan.py：由论文骨架 + 约束生成 plan 脚手架，归一听众。

## 0.1.0 (2026-12-14)

首个版本（deck.json schema）。修复：`_notes_text` 误用 `"\n".join(str)` 按字符拆分；约束键后缀匹配；
slide→notesSlide 关系缺失。之后整体重构为 plan.json schema（本版本）。
