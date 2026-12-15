# 创新证据

本 Skill 的创新点与证据，相对已有方案（通用 PPT 生成工具、手工排版流程、其他课题产出）的边界与价值。

## 1. 显式 plan.json 中间表示（页级主张 + 逐字证据 + 讲稿 + 问答 + 取舍）

把「论文 → PPT」拆成 LLM 判断（写 plan.json）与确定性构建（build_deck/build_pptx + validate/verify）两步。
通用 PPT 工具让 LLM 直接拼页面，无法校验「每页主张是否被论文图表支持、数字是否被改写」。

- **证据**：validate_plan.py 作用在这个中间表示上，其中 quote 逐字核对、图表编号存在性、页码越界、
  备注与页面分离、时长闭环，都是通用工具做不到的结构化校验；negative_controls_test.py 35/35（含编辑白名单、
  母版保留、回退、导出页数/文字校验）证明每项都能抓错。

## 2. 证据可回溯 + 逐字核对（防编造）

每页 evidence 记录 section / figure_or_table / page / quote（逐字原文）/ role；validate_plan.py 把 quote 去引注/
标点/换行后与源材料全文逐字比对，figure_or_table 编号须在原文出现，page 须落在页码范围。这直接拦截题面点名的
「引用不存在的图」「数字与单位被改写」「把他人结果当本文结果」。

- **证据**：quote_not_in_source / figure_not_in_source / page_out_of_range 三个反例各自触发对应 VIOLATION。

## 3. 纯标准库 OOXML 生成（零依赖回退）

build_pptx.py 用 zipfile + 字符串模板直接生成带 slide master / layout / theme / notes slide 的完整 OOXML PPTX，
不依赖 python-pptx、不依赖网络。评测环境只声明 scientific-python + office-renderer；通用方案硬依赖 python-pptx
会在缺包环境失败，本 Skill 在 harbor_run.py 里自动回退。

- **证据**：本地用 python-pptx 反解析验证可打开、页数正确、备注存在；44 个 XML 部件全部 well-formed；
  stability_test.py 证明同一 plan 恒产生同一 PPTX 滑页 XML。

## 4. 讲解备注与页面分离 + 问答准备

备注三字段（notes/transition/time_seconds）与页面 claim/points 独立，validate_plan.py 强制「备注不逐字重复页面」；
qa_prep 针对机制/数据/对照/局限四类追问各预判。题面点名「备注缺失或复读页面文字」为常见失败。

- **证据**：notes_repeat 反例触发 VIOLATION；qa_prep 空触发 VIOLATION；baseline 的 notes_present 维从 0→1。

## 5. 模板母版复用 + 字体稳健 + 取舍可复核

build_deck.py 打开模板、复用其版式与母版（不新建冲突样式）；无模板用内置 16:9；缺字时 LibreOffice 度量兼容替换
不崩版。omissions[] 记录「砍了什么、为什么、去向」，让页数裁剪可被第三方复核。

- **证据**：verify_deck.py 校验「每页标题==计划标题（占位已替换）、图表真挂上、无占位残留」；omissions 缺失
  触发 WARNING，disposition 非法触发 VIOLATION。

## 6. 起始稿局部编辑 + 编辑红线（本题核心，相对「论文转 PPT」的新增能力）

edit_deck.py 在已有起始 deck 上按指令只改目标页：白名单放行「改表达」（换受众/压缩/扩写/换语言/改页序/换标题/改备注），
禁改「科学事实」（数字/图号/引用/单位/表数据），确需改须 source_quote 逐字命中材料；只动文本与页序，
**保留母版/版式/配色/字体**（不动版式与主题）。这直接回应题面「改一页时顺手改坏母版和后面所有页」的核心痛点。

- **证据**：`master_layout_preserved`（版式名 before/after 全等）+ `touched_slides`/`untouched_slides`（逐页 diff 推出）
  写入 version_log/edit_report；反例「改第 1 页不动第 2 页」「母版/版式保留」「仅目标页 touched」「禁改数字被拒」全部 fail/pass 符合预期。

## 7. 版本迭代 + 回退 + 逐页 diff

多轮修改保持版本可比对：每轮 edit_deck.apply 写版本快照（versions/vNNN_时间戳.pptx）+ 逐页 diff（title/body/notes 的
before/after）+ version_log.json（history 含 applied/rejected/diff）+ edit_report.json（透明列出拒绝项）；
`edit_deck.py rollback` 可回退到任意历史版本快照。

- **证据**：反例「回退还原」验证 rollback 后标题回到原始值；「改坏后回到上一版」由版本快照 + rollback 保证。

## 8. 导出后真校验（字体/溢出/裁切的机器闸）

verify_export.py 在 LibreOffice 导出 PDF 后做真校验：PDF 页数==预期页数、每页标题/主张去引注/空白后逐字出现在对应
导出页（抓空页/截断/换字体丢字）、字体嵌入情况如实报告（pdffonts 缺工具记 unavailable 不编造）。harbor_run 的
success 门槛收紧为「render ok + export ok」。

- **证据**：反例「导出页数不齐 fail」「每页标题缺失 fail」「标题齐备 pass」；图表 `kind ∈ {reference,redraw}` 分类
  （redraw 无 data 即 fail，位图无数据只能 reference 不臆造）由 validate_plan 强制。

## 相对其他课题产出的边界

- 相对生物机制图/科学示意图课题（产 SVG/PNG 图）：本 Skill 产**可编辑 Office 演示** + 讲稿 + 证据映射，
  证据单位是「论文章节/图表/页码/原文」而非「机制实体/关系」。
- 相对通用 PPT 生成：通用工具不提供逐字证据核对、页级自检、问答准备、取舍记录和零依赖 OOXML 回退。
