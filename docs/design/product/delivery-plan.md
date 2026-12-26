# PPTForge 交付计划与任务拆分（Backlog / 验收矩阵）

状态：v1.3（2026-12-26，DOC-004 设计先行新路线同步；基线 `origin/main` `cd8b7c1`：GEN-001..005、RF-018/023/024/026、AESTH-001/002/003/004/005a/006a/006b、STYLE-002、C0 #156 `9919e88` done；**AESTH-005b #166 in_review（未合并）**；AESTH-007a in_progress、AESTH-007b pending；旧规则化 optimize RF-027 #153 CLOSED、DOC-003 #155 CLOSED；新路线 Golden A/B 尚未通过）
规则：每个卡片 = 一个 change-harness PR（单一主题）；必须有自动化测试/真实渲染证据；范围不触 C0（root/**、.github/**、scripts/**、pyproject.toml 依赖）除非走 root 审批；默认不新增依赖。

> **路线取代声明（2026-12-25/26）**：用户否决旧规则化 `optimize`（RF-027 PR #153 CLOSED；DOC-003 PR #155 CLOSED），旧双场景「规则化 optimize + 文档生成」主线**已暂停/被取代**。当前主线为**设计先行/开源组合新路线**：3 方向 HTML 设计（editorial/swiss/technical）→ DOM snapshot/浏览器提取 → `NativeDeckBlueprint` → SlideForge 原生适配器 → 原生可编辑 PPTX + 设计评审/可编辑语义/静态/OOXML/视觉门。旧 `refine`/`plan`/`generate` 命令与历史卡片记录保留（可追溯、兼容运行），但不再作为新交付主线；旧 Golden A 冻结、旧 Golden B 证据属老管线、待新路线复验。本地私有稿 spike 只记脱敏指标（未入库），不当作仓库能力或正式验收。

## 1. 当前主线与下一步队列（设计先行新路线，2026-12-26 起）

### 1.1 新路线里程碑

| 阶段 | 目标 | 状态 / 退出标准 |
| --- | --- | --- |
| **D0 评审/原生底座（done）** | AESTH-001 评审内核、AESTH-002 review CLI/可编辑语义门/VLM adapter、AESTH-003 SlideForge 适配器、AESTH-004 模板优先级与 3 stylepacks、AESTH-006a/b 原生保真与门禁校准、AESTH-005a 离线 HTML→原生桥接、STYLE-002 通用 HTML 模板引擎 | 已合并到 `origin/main` `cd8b7c1`；无新增依赖；本地私有稿 wide 20×11.25in spike 达 B 672/672、C 869/870、A 615/615 约 100% 原生（仅指标，私稿未入库） |
| **D1 端到端可用（进行中）** | 合并 AESTH-005b #166（浏览器提取/安全隔离/CLI `.html`）；完成 AESTH-007a/b：内容 → outline/HTML → 原生 PPTX 的端到端 redesign/generate CLI 与交付包 | #166 in_review；AESTH-007a in_progress、AESTH-007b pending；一条命令产出原生 PPTX + 交付包；静态/OOXML/语义/视觉门全过；标准 13.333in 与 wide 口径明确 |
| **D2 交付成熟（pending）** | 人工盲评/Golden 验收、标准 13.333×7.5in 密集页适配、默认 profile 定稿、真实 VLM 视觉评审/校准、PowerPoint 桌面端核验 | 真实私有稿/3 SV 丑稿/4 源文档盲评 ≥4/5“可直接交付或小改”（当前 0）；标准画布与默认 profile 定稿；PowerPoint 核验记录；新路线 Golden A/B 通过 |
| **D3 外部与分发（pending）** | docs/示例/分发、外部用户验收、稳定性与依赖治理 | 外部 ≥3–5 样例达到“可直接交付/小改”；文档与状态一致；可分发；#149 draft 待上游 collector 401（issue #1297）修复后评估 |

| 历史里程碑（旧双场景路线，已暂停/被取代，保留可追溯） | 原目标 / 退出标准 | 现状 |
| --- | --- | --- |
| **M0 止血（0–2 天）** | Refine 保真不丢装饰图；需求/方案/计划入库；文档不夸大；C0 batch 待审批 | RF-019（PR #124）、本目录 4 份文档（PR #123）、DOC-001（PR #128 `0228741`）、WIP-001（PR #133 `902297b`）done；C0 后由 #156（`9919e88`）完成 |
| **M1 双场景可用（≈1 周）** | 场景 A 保真 + 优化重设计 + 交付级验证；场景 B 文档摄取 + 离线生成全链路 | 旧 GEN-001..004、RF-022/023/024/026 等已合并并可运行；但旧规则化 optimize 被用户否决（RF-027 #153 CLOSED），旧 Golden 未通过；被设计先行新路线取代 |
| **M2 交付成熟（≈1 个月）** | 真实语料回归、live LLM 评测、模板/主题选择、示例画廊与 PyPI/文档 | 旧管线 GEN-005 live 评测已执行（`completed_with_failures`，§3 历史 B）；GEN-004 模板/多画布 done；外部验收/分发无通过证据；随旧路线冻结 |
| **M3 差异化头部候选（≈3 个月）** | 图示语法扩展、模板资产、MCP/Agent 接入、benchmark 与社区闭环 | 未启动；旧路线冻结；外部/分发目标由新路线 D3 承接 |

旧 M0–M3 定义留档于上表与历史卡片表/旧 Golden 验收段落，不再作为当前退出标准；当前退出标准以 §1.1 新路线里程碑为准。

### 1.2 下一步队列（按顺序）

1. **AESTH-005b PR #166（in_review，未合并）**：先完成评审并合并——浏览器实时 HTML/DOM 提取、Chromium 沙箱/网络阻断/栅格隔离清洗、`report.security`、CLI `.html` 入口，以及 v3 残余混排折行/路线页布局修复；合并前不把浏览器 HTML 输入写入 main 能力。
2. **AESTH-007 端到端 redesign/generate CLI**：AESTH-007a（in_progress，内容/大纲 → `DeckOutline`/HTML/stylepack 衔接）→ AESTH-007b（pending，端到端 redesign/generate CLI + 交付包，复用 `design html-to-pptx` 与 `review`，一条命令产出原生 PPTX + 报告/预览）。
3. **人评 / 标准画布 / 默认 profile**：新路线正式 Golden A/B 人工盲评（0 → 目标 ≥4/5“可直接交付或小改”）；标准 13.333×7.5in 密集页字号/溢出适配；默认 profile 选择与文档化；真实 VLM 视觉评审/校准；PowerPoint 桌面端核验。
4. **docs / 分发**：同步 `docs/status.md`、本文件、`golden-acceptance.md` 与 README；外部用户验收（目标 ≥3–5 样例）、分发与文档站点；#149 draft 视上游 collector 401（issue #1297）状态推进（当前 main 为 #142 临时 inline workflows，C0 #156 已接入字体/schema 门）。

## 2. 设计先行路线卡片清单（当前主线）

| 卡片 | 优先级 | 状态 | 依赖 | 范围 | 内容与验收 |
| --- | --- | --- | --- | --- | --- |
| **AESTH-001** 离线设计评审内核 | P0 | **done**（PR #158，`d60b0ab`） | 无 | `src/pptforge/design/**` + `tests/test_design_review_core.py` + `docs/design/design-review-core.md` | 5 套中文 profile、7 维度 rubric/红线/AI-slop、版本化 schema v1、Heuristic/Replay/Composite、`review_deck`、脱敏与原子写；Heuristic 不伪造 `pass`（缺视觉能力时 `needs_human`）；不新增依赖 |
| **AESTH-002** 渲染、可编辑语义门、VLM critic 与 review CLI | P0 | **done**（PR #159，`97ea527`） | AESTH-001 | `src/pptforge/design/{render,editability,vlm_critic,report}.py`、`src/pptforge/cli.py` + tests + `docs/design/design-review-cli.md` | `pptforge review <deck.pptx>`（默认渲染+contact sheet、heuristic/replay/vlm、`--report/--markdown/--json`）；可编辑语义门与 `--native-mode`；VLM adapter（仅 mock 测试，未真实校准）；YAML spec 评审旧行为兼容；退出码 pass=0，其余 2 |
| **AESTH-003** SlideForge 原生适配器底座 | P0 | **done**（PR #157，`0b318e3`） | OSS-003 | `src/pptforge/adapters/**` + `tests/test_adapters_native.py` + `docs/design/native-adapter.md` | `NativeDeckBlueprint` → 原生 PPTX + editable_map/report；受控 vendor MIT `pptx_kit.py`；static/OOXML/语义/GatePolicy 门禁；原子 no-replace；清 `<p:style>`；图表显式 skipped；仅 Python API |
| **AESTH-004** 风格模板优先级与内置 stylepacks | P0 | **done**（PR #160，`c90735a7`） | AESTH-001 | `src/pptforge/design/{tokens,template,stylepacks/**}.py` + tests + `docs/design/design-template-priority.md` | 优先级 `user_template > user_style > source_theme > preset_style（默认 swiss）`；editorial/swiss/technical 3 套 MIT token/WCAG/语义版式/反 slop；无 CLI 接线 |
| **AESTH-005a** HTML→原生核心离线桥接 | P0 | **done**（PR #164，`dd97c94`） | AESTH-003/006 | `src/pptforge/design/html_native.py`、`src/pptforge/cli.py`（`design html-to-pptx`）+ tests + `docs/design/html-native-bridge.md` | snapshot/blueprint → 原生 PPTX 包；standard 13.333×7.5 / wide 20×11.25；整页位图拒绝；离线无浏览器；main 上 `.html` 显式 `html_extraction_not_available`；标准密集页存在字号/溢出边界 |
| **AESTH-005b** 浏览器 HTML 提取、安全隔离与 CLI `.html` | P0 | **in_review**（PR #166 OPEN，未合并） | AESTH-005a / 006 | `src/pptforge/design/html_native.py`、`src/pptforge/cli.py` + tests + `docs/design/html-native-bridge.md` | Playwright+Chrome 实时提取、默认 Chromium 沙箱、网络阻断、栅格隔离清洗、`report.security`、`.html` CLI、rich runs；含 v3 残余混排折行/路线页布局修复；**未合并，不计入 main 能力** |
| **AESTH-006a** 原生字体保真与圆角修复 | P0 | **done**（PR #163，`cbb5967`） | AESTH-003 | `src/pptforge/adapters/**` + tests + `docs/design/native-adapter-fidelity.md` | 显式字体族/per-run 富文本/italic/char spacing；`allowed_font_families`；projection/reading 字段；`radius<=0` 真 `RECTANGLE`；默认 YaHei/旧行为不变 |
| **AESTH-006b** 设计门禁校准与 heuristic 修复 | P0 | **done**（PR #165，`23594e1`） | AESTH-006a | `src/pptforge/design/{critics,editability,models,rules}.py` + tests + `docs/design/native-fidelity-and-gates.md` | 阅读/投影分档（13pt 硬下限保留）、字体白名单接线、SLOP/深色页/密度校准；本地 B/C/A 校准 review B/C 100、A 93.6（P13 墨迹边界）；heuristic 未统计校准、非人工签收 |
| **STYLE-002** 通用 HTML 风格模板引擎 | P0 | **done**（PR #167，`cd8b7c1`） | AESTH-004 | `src/pptforge/design/html_template.py`、`src/pptforge/design/html_templates/*.json` + tests + `docs/design/style-002-html-template-engine.md` | `DeckOutline` → 3 风格 standalone 1920×1080 HTML；`outline_to_snapshot` 离线 snapshot → html-to-pptx；严格校验/确定性/无外链；未接 CLI |
| **AESTH-007a** 内容→outline/HTML 集成 | P0 | **in_progress**（未合并，main 不含） | AESTH-005a/b、STYLE-002 | `src/pptforge/**` + tests + docs | 设计先行端到端链路的内容/大纲→`DeckOutline`/HTML/stylepack 衔接（本地分支在途）；不得把未合并分支写成 main 能力 |
| **AESTH-007b** 端到端 redesign/generate CLI 与交付包 | P0 | **pending** | AESTH-007a、#166 | `src/pptforge/cli.py`、`generate/**` + tests + docs | 一条命令产出原生 PPTX + 交付包（含报告/预览/评审）；静态/OOXML/语义/视觉门串联；失败 rc=2 无假产物；标准画布/默认 profile 口径确认 |
| **VLM 评审与校准** | P0 | **pending**（adapter 已合并但仅 mock） | AESTH-002、AESTH-007b | `src/pptforge/design/vlm_critic.py` + docs/evals | 真实 VLM 视觉评审执行与人工评分统计校准；当前无真实服务评审记录、profile 阈值仍为工程先验 |
| **人评 / 标准画布 / 默认 profile / PowerPoint 核验** | P0 | **pending** | AESTH-007b | docs + 本地/外部验收 | 人工盲评 0 → 目标 ≥4/5“可直接交付或小改”；标准 13.333×7.5in 密集页适配；默认 profile 定稿；PowerPoint 桌面端核验；失败用例入档 |
| **外部用户验收 / 分发 / docs** | P1 | **pending** | 上述 | docs + 分发流程 | 外部 ≥3–5 样例验收；README/status/golden/delivery 同步；分发与文档站点 |

### 本地 spike 输入（非仓库卡片/资产，未入库）

| 项 | 内容 | 现状 |
| --- | --- | --- |
| **OSS-001** PPT Master | 开源调研/对比 | 最终只作参考/受控借鉴，未引入代码 |
| **OSS-002** HTML 设计方向 | 3 风格 × 14 页 HTML 参考稿 | 本地 spike（未入库），支撑 stylepacks/STYLE-002 方向 |
| **OSS-003** SlideForge 原生适配器 | P0 方案 | 已按 AESTH-003 落地（MIT 单文件受控 vendor） |
| **NATIVE-001 / INTEG-001 / INTEG-002（native v1→v2→v3）** | 本地真实私有稿（未入库）wide 20×11.25in 集成 | v3：B 672/672、C 869/870、A 615/615 约 100% 原生；真实字体/italic/字距/notes 14/14/design_gate 通过；B/C 校准 review 100、A 93.6（P13 墨迹边界）；标准 13.333in 密集页仍有字号/溢出问题，wide 仅当前合格主交付；PowerPoint 桌面端未核；无人工盲评签收；视觉 VLM 仅 mock 未真实校准；v3 残余混排折行/路线页布局在 #166 分支修复待合并 |

## 3. 历史卡片清单（旧双场景路线，已暂停/被取代；保留可追溯）

> 以下为旧路线卡片与合并记录，保留历史可追溯性；除「保留能力」外不再作为当前主线。旧 `refine --strategy optimize`（RF-021/023/026）与旧 `plan/generate`（GEN-001..005）代码保留但已被设计先行新路线取代；旧 Golden A 冻结、旧 Golden B 待新路线复验。

### 场景 A：Refine 现有 PPT 优化（历史）

| 卡片 | 优先级 | 状态 | 依赖 | 范围（路径） | 内容与验收 / 取代说明 |
| --- | --- | --- | --- | --- | --- |
| **RF-019** Refine 保留 AUTO_SHAPE/连接线 | P0 | done（PR #124） | 无 | `src/pptforge/refine/**` + `tests/**` | 原生重建 autoshape（几何/填充/线条/旋转/名称/文本）；`sample.pptx` preserved ≥99%；保留为旧管线保真能力 |
| **RF-020** Refine 保真补全（主题/表格/图表/媒体/备注） | P0 | done（PR #125） | RF-019 | `src/pptforge/refine/**` + `tests/**` | 表格/图表样式与数据、主题继承、图片裁切、组合/备注回归；保留为旧管线保真能力 |
| **RF-021** Refine 优化策略（redesign/optimize） | P0 | done（PR #126，`12fee16`）**旧 optimize 路线已暂停/被取代** | RF-019,RF-020 | `src/pptforge/refine/**` + tests + CLI | 原规则化 `plan --strategy optimize|preserve` 文本页重排；用户否决旧规则化 optimize，代码保留但不再作为交付主线（RF-027 CLOSED） |
| **RF-022** Refine 交付级验证与报告 | P0 | done（PR #130，`7a9589e`） | RF-019 | `src/pptforge/refine/**` + CLI + tests | `--verify-quality` opt-in 静态/OOXML/渲染/视觉门、失败阻断不产假成功；作为旧管线质量验证保留 |
| **RF-023** Refine optimize 扩展到表格/图表/图片/不规则文本页 + 默认策略迁移评估 | P0 | **done**（PR #134，`bf8111c`，已合并）**旧 optimize 扩展被取代** | RF-021,RF-022 | `src/pptforge/refine/**` + CLI + tests + docs | `p:style` 主题形状保真与 optimize 扩展已合并，但旧规则化 optimize 路线被用户否决（RF-027 #153 CLOSED）；旧 Golden A 冻结未通过；不再作为当前主线 |
| **RF-026** 稀疏 cover/summary optimize | P0 | **done**（PR #147，`6b32e62`，已合并）**旧 optimize 路径被取代** | RF-023 | `src/pptforge/refine/**` + 骨架/model + tests + docs | 旧 optimize 下 cover/summary 稀疏页确定性重排；随旧 optimize 路线暂停，不作为主交付依据 |
| **RF-027** Golden A native table/chart/picture optimize | P0 | **CLOSED**（PR #153，用户否决旧规则化 optimize；已暂停/被取代） | RF-023 | 未合并 | 旧规则化 optimize 方案被否决；不纳入能力，不再推进 |
| **RF-025** 字体别名与诊断一致 | P0 | done（PR #132，`418e962`） | 无 | `gates/checks.py`、`refine/diagnose.py`、`theme.py` + tests | ST001 接受微软雅黑别名；保留 |

### 场景 B：文档素材生成 PPT（旧生成管线，保留）

| 卡片 | 优先级 | 状态 | 依赖 | 范围（路径） | 内容与验收 / 现状 |
| --- | --- | --- | --- | --- | --- |
| **GEN-001** 文档素材摄取 | P0 | **done**（PR #129，`bd153ac`，已合并） | 无 | `src/pptforge/io/**` + tests + `examples/product/` | md/txt/docx/pdf → `DocumentContent`；章节/段落/表格/图片/定位；错误路径与 sanitize；旧管线输入能力 |
| **GEN-002** 素材大纲/证据规划（离线 Replay + 规则 fallback） | P0 | **done**（PR #145，`662d08d`，已合并） | GEN-001 | `src/pptforge/roles/**` + `src/pptforge/io/*`（规划相关） + tests + `docs/design/gen-002-planning-provenance.md` | `DeckBrief`/`ClaimCard`/`ProvenanceMap`、受保护字段/gap、规则 fallback/Replay；文档见 `docs/design/gen-002-planning-provenance.md` |
| **GEN-003** `plan`/`generate --from` CLI + 端到端出片 | P0 | **done**（PR #148，`e9f2abf`，已合并） | GEN-002 | `src/pptforge/cli.py`、`generate/**` + tests + `docs/design/gen-003-cli-delivery.md` | 交付包 `deck.pptx` + `brief/evidence/report`；门禁+预览；rc=2 无假产物；旧管线主入口 |
| **GEN-004** 模板/品牌与多画布交付 | P1 | **done**（PR #151，`18ff949`，已合并） | GEN-003 | `generate/**` + tests + `docs/design/gen-004-template-delivery.md` | `--template` 模板优先、多画布 16:9/4:3/16:10/自定义、门禁与模板报告；旧管线保留 |
| **GEN-005** live LLM 端点评测与真实语料 | P1 | **done**（PR #150，`3454acd`，已合并；`completed_with_failures`） | GEN-003 | `examples/product/live_eval/**`、`docs/reviews/**`、`tests/**` | 已实际执行 live 评测并落盘：生产提示词 generate 0/4（不支持骨架阻断）、诊断约束 2/4 全门禁通过、规则 fallback 4/4 通过；不构成 Golden B 通过，属旧管线证据 |

### 跨场景 / 工程（历史）

| 卡片 | 优先级 | 状态 | 依赖 | 范围（路径） | 内容与验收 |
| --- | --- | --- | --- | --- | --- |
| **DOC-001** docs/status + README 真实性收口 | P0 | done（PR #128，`0228741`） | 无 | `README.md` + `docs/**` + `tests/**` | 建立 `docs/status.md`、校正超前声明 |
| **DOC-002** 状态与计划同步 | P1 | done（PR #144，`bb5fb31`） | 无 | `docs/**` | 同步 2026-12-25 前基线事实 |
| **DOC-003** 状态/交付计划/Golden B 技术证据同步 | P1 | **CLOSED**（PR #155；未合并，被 DOC-004 取代） | 无 | `docs/**` | 旧草稿关闭；当前由 DOC-004 按设计先行新路线同步 |
| **WIP-001** 本地 stale main WIP 只读审计 | P1 | done（PR #133，`902297b`） | 无 | 只读；不修改本地 WIP | 67 项 WIP 只读审计与可移植清单；审计报告保留 |
| **SV-001** Golden A/B 验收语料与入口 | P0 | done（PR #131，`fed75d5`） | 无 | `examples/product/**` + `golden-acceptance.md` + tests | 3 通用合成丑稿 + 4 份 md/txt/docx/pdf 素材与生成脚本/回归测试；仅语料，不代表验收通过 |
| **SV-002** 脱敏真实案例等价合成丑稿 | P0 | done（PR #143，`1b46bb5`） | SV-001 | `examples/product/**` + `golden-acceptance.md` + tests | `theme_card_audit_ugly.pptx`（4 页，`p:style` AUTO_SHAPE 等）；仅补语料，不改变旧 Golden A 结论 |
| **RF-024** flow/matrix 骨架视觉语法 | P1 | **done**（PR #138，`bd9c1a1`，已合并） | 无 | `engine/skeletons.py`、`models.py` + tests + `docs/design/skeleton-grammar-rf024.md` | 确定性 `flow`（3–5 步）与 `matrix`（4–6 条 2 列）骨架；旧 YAML 骨架管线保留 |
| **RF-018** 非 PPT 独立图片格式能力设计 | P2 | **done**（PR #146，`11bb1b9`，已合并） | 无 | `docs/design/image-formats.md` | 设计评估文档（独立图片/导出/截图反向重建）；非已实现能力 |
| **C0-BATCH** CI fonts-noto-cjk + OOXML schema + workflow 修复 | P0 | **done**（PR #156，`9919e88`，已合并） | 用户 root approval | `.github/**` 等 C0 | base-ref 测试依赖修复；`render-preview` 安装 `fonts-noto-cjk` 并校验中文字体；`quality` 接入固定 `ooxml-validate@0.0.6` Open XML SDK schema 门（不可用失败闭合）；当前 main 仍为 #142 临时 inline workflows（上游 collector 401 issue #1297）；#149 draft（迁移最新 templates）仍 open |

### 设计文档清单与缺口

仅列 `origin/main` 当前已存在的设计文档；开放 PR 中尚未合并的文档不计入现有资产。

| 主题 | 现有文档（main 已存在） | 缺口 / 后续动作 |
| --- | --- | --- |
| **AESTH-001 / 002** 设计评审内核与 CLI | [`../design-review-core.md`](../design-review-core.md)、[`../design-review-cli.md`](../design-review-cli.md) | 真实 VLM 校准、人工盲评统计校准待 AESTH-007/后续卡 |
| **AESTH-003 / 006a** 原生适配器与保真 | [`../native-adapter.md`](../native-adapter.md)、[`../native-adapter-fidelity.md`](../native-adapter-fidelity.md)、[`../native-fidelity-and-gates.md`](../native-fidelity-and-gates.md) | 原生图表（当前显式 skipped）、模板/母版继承、PowerPoint 桌面端核验 |
| **AESTH-004 / STYLE-002** 模板优先级、stylepacks 与 HTML 引擎 | [`../design-template-priority.md`](../design-template-priority.md)、[`../style-002-html-template-engine.md`](../style-002-html-template-engine.md) | 与 CLI/内容转换接线（AESTH-007）；真实插画图层方案 |
| **AESTH-005a/b** HTML→原生桥接 | [`../html-native-bridge.md`](../html-native-bridge.md)（main 为 005a 说明；005b 扩写见 PR #166，未合并） | 浏览器安全/沙箱/CLI `.html` 待 #166 合并；标准画布密集页适配 |
| **GEN-001** 摄取设计 | 概要：[`solution-design.md`](solution-design.md) §3.1；实现见 `src/pptforge/io/**` | 独立摄取设计文档 **todo**：main 无 `docs/design/gen-001-*.md`；解析边界/错误码/schema 待后续补 |
| **GEN-002/003/004** 规划/CLI/模板 | [`../gen-002-planning-provenance.md`](../gen-002-planning-provenance.md)、[`../gen-003-cli-delivery.md`](../gen-003-cli-delivery.md)、[`../gen-004-template-delivery.md`](../gen-004-template-delivery.md) | 旧管线文档保留；新路线复验时注意边界 |
| **RF-024 / RF-026 / RF-018** | [`../skeleton-grammar-rf024.md`](../skeleton-grammar-rf024.md)、[`../rf-026-sparse-pages.md`](../rf-026-sparse-pages.md)、[`../image-formats.md`](../image-formats.md) | 旧 optimize 相关文档保留历史；RF-027 无独立设计文档（已 CLOSED） |
| **DOC / WIP / Golden** | [`golden-acceptance.md`](golden-acceptance.md)、[`wip-audit.md`](wip-audit.md)、[`../../status.md`](../../status.md) | DOC-004 同步设计先行事实；新路线正式验收协议见 golden-acceptance |

## 4. 目标场景 Golden 验收（设计先行新路线 + 历史旧路线）

定义“可直接面向用户交付”的硬定义见 [`docs/design/product/README.md`](README.md)；新路线正式验收协议、技术与本地 spike 证据见 [`golden-acceptance.md`](golden-acceptance.md) §1–§3。**旧规则化 optimize 结果已被用户否决并冻结（RF-027 #153 CLOSED；DOC-003 #155 CLOSED）；旧 Golden A/B 均尚未通过；新路线 Golden A/B 也尚未通过（人工盲评 0，目标 ≥4/5“可直接交付或小改”）。**

### 新路线验收（当前有效协议，尚未通过）

输入：真实私有稿（未入库，仅本地脱敏复验）/ 3 份 SV 丑稿（`examples/product/ugly_decks/`，SV-002 `theme_card_audit_ugly.pptx` 为补充回归）/ 4 份源文档（`examples/product/source_docs/`）。目标一条命令（AESTH-007 落地后启用；当前 main 尚无）产出原生 PPTX + 交付包；静态/OOXML/语义/视觉门全过；原生比例 ≥0.9、文本可编辑、notes/字体/富文本保真；人工盲评 ≥4/5“可直接交付或小改”；标准 13.333×7.5in、默认 profile、PowerPoint 桌面端核验待完成；失败用例入档。当前仅有本地 spike 证据（wide 20×11.25in B 672/672、C 869/870、A 615/615 约 100% 原生；标准密集页仍有字号/溢出问题；无人工盲评）。

### 历史 A（旧规则化 optimize，已否决/冻结）

流程：3 份真实已有 `.pptx` → `refine diagnose` → `refine plan --strategy optimize` → `refine transform --strategy optimize` → 硬门 + 逐页回看 + 人评。该路线已被用户否决（RF-027 #153 CLOSED），旧 Golden A 语料与基线保留但**冻结且尚未通过**；见 `golden-acceptance.md` 历史章节。

### 历史 B（旧文档生成管线，保留技术证据，待新路线复验）

流程：md/docx/pdf 素材 → 摄取 `DocumentContent` → 大纲/证据规划（离线 Replay/规则 fallback）→ 骨架引擎出片 → 静态/OOXML/视觉硬门 + 真实渲染逐页回看 + 人评。GEN-001..005 已合并并可用；GEN-005 live 评测已执行（生产提示词 generate 0/4、诊断约束 2/4 全门禁通过、规则 fallback 4/4 通过，见 `docs/reviews/live-eval-2026-12-25.md`），但**旧 Golden B 尚未通过，也不构成新路线验收**；待设计先行新管线复验。

## 5. 验收/测试矩阵（每卡适用）

| 层级 | 检查 | 门禁 |
| --- | --- | --- |
| 单元/契约 | pytest 新增+回归；schema/错误路径/确定性 | 全绿 |
| 静态 | `ruff check src tests`、`mypy src` | 零错误 |
| 干净环境 | 独立干净 venv（如 `<clean-venv>`）editable 安装后全套 pytest | 零失败 |
| 静态质量门 | `run_gates`（ST* critical=0）、OOXML 包校验 | 通过 |
| 渲染视觉 | soffice→pdftoppm→`check-visual`（role 分档）+ 逐页回看；记录证据文档 | 通过或显式阻断（不假称通过） |
| 交付完整性 | 产物/报告/映射/预览齐全；失败无假产物；源文件只读 | 通过 |
| 评审 | change-harness 双评审 + base-ref trusted tests + verdict/merger | 无 critical |

## 6. 执行与治理

- 每张卡按 change-harness PR 闭环到合并/明确 blocked（规则见 `AGENTS.md` 与仓库 PR/CI 配置）；卡片完成后更新进度列与本文件状态。当前主线：**AESTH-005b #166（in_review）→ AESTH-007a/b（端到端 redesign/generate CLI）→ 人评/标准画布/默认 profile → 真实 VLM 校准/PowerPoint 核验 → docs/分发**。已合并基线：`origin/main` `cd8b7c1`（GEN-001..005、RF-018/023/024/026、AESTH-001/002/003/004/005a/006a/006b、STYLE-002、C0 #156、RF-019/020/021/022/025、DOC-001/002、WIP-001、SV-001/002）；RF-027 #153 / DOC-003 #155 CLOSED；旧 optimize 路线暂停/被取代。
- 人工介入点仅：①目标/KPI 与范围取舍；②root/C0 与凭据授权；③视觉审美最终签收；④对外发布/社区动作。
- 本计划动态维护：每张新卡必须关联 `requirements.md` 的需求编号与验收要点，否则不进入队列；新路线卡片同时关联 `golden-acceptance.md` 新协议。
