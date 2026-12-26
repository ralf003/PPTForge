# PPTForge 交付计划与任务拆分（Backlog / 验收矩阵）

状态：v1.4（2026-12-26，DOC-005 最终 redesign 状态同步；基线 `origin/main` `390cab3`：GEN-001..005、RF-018/023/024/026、AESTH-001/002/003/004/005a/005b/006a/006b/007a/007b/008、STYLE-002、DOC-004、C0 #156 `9919e88` done；**AESTH-009 模板/源品牌注入 pending/new**；**Golden A/B 人工验收 pending（人工盲评 0）**；DOC-005 done（本次 PR，随 PR 合入）；旧规则化 optimize RF-027 #153 CLOSED、DOC-003 #155 CLOSED；正式 Golden A/B 尚未通过）
规则：每个卡片 = 一个 change-harness PR（单一主题）；必须有自动化测试/真实渲染证据；范围不触 C0（root/**、.github/**、scripts/**、pyproject.toml 依赖）除非走 root 审批；默认不新增依赖。

> **路线取代声明（2026-12-25/26）**：用户否决旧规则化 `optimize`（RF-027 PR #153 CLOSED；DOC-003 PR #155 CLOSED），旧双场景「规则化 optimize + 文档生成」主线**已暂停/被取代**。当前主线为**设计先行/开源组合新路线**：旧 PPT/文档 → `DeckOutline` → 3 风格 HTML/原生 PPTX（editorial/swiss/technical）→ 原生可编辑 PPTX + 设计评审/可编辑语义/静态/OOXML/视觉门交付包。旧 `refine`/`plan`/`generate` 命令与历史卡片记录保留（可追溯、兼容运行），但不再作为新交付主线；旧 Golden A 冻结、旧 Golden B 证据属老管线、待新路线复验。本地私有稿 spike 与 `redesign-v2` 只记脱敏指标（未入库），不当作仓库能力或正式验收。

## 1. 当前主线与下一步队列（设计先行新路线，2026-12-26 起）

### 1.1 新路线里程碑

| 阶段 | 目标 | 状态 / 退出标准 |
| --- | --- | --- |
| **D0 评审/原生底座（done）** | AESTH-001 评审内核、AESTH-002 review CLI/可编辑语义门/VLM adapter、AESTH-003 SlideForge 适配器、AESTH-004 模板优先级与 3 stylepacks、AESTH-006a/b 原生保真与门禁校准、AESTH-005a 离线 HTML→原生桥接、STYLE-002 通用 HTML 模板引擎 | 已合并到 `origin/main` `390cab3`；无新增依赖；本地私有稿 wide 20×11.25in spike 达 B 672/672、C 869/870、A 615/615 约 100% 原生（仅指标，私稿未入库） |
| **D1 端到端可用（done，技术闭环）** | AESTH-005b #166 浏览器提取/安全隔离/CLI `.html`；AESTH-007a #169 内容→outline 映射；AESTH-007b #170 端到端 `redesign` CLI 与交付包；AESTH-008 #171 质量标定/分页布局/阻断式视觉门 | 全部已合并到 `origin/main` `390cab3`；一条命令 `pptforge redesign <source> --out <dir> [--style ...] [--preview]` 产出原生 PPTX + HTML/outline/design-review/editable-map/report 交付包；adapter static/OOXML/semantic/policy + editability + `--preview` 渲染视觉门（阻断）全过；默认 `wide 20×11.25in`；本地 `redesign-v2` 7 稿 rc=0/visual 0 issues/native=1/edit=1/notes 全页/needs_human（仅本地指标）。**模板/品牌母版注入单列 AESTH-009 pending/new；标准 13.333in 密集页限制仍在** |
| **D2 交付成熟（pending）** | 人工盲评/Golden 验收、AESTH-009 模板/源品牌 tokens 注入、标准 13.333×7.5in 密集页适配、默认 profile 定稿、真实 VLM 视觉评审/校准、PowerPoint 桌面端核验 | 真实私有稿/3 SV 丑稿/4 源文档盲评 ≥4/5“可直接交付或小改”（当前 0）；AESTH-009 真实注入模板母版/主题/字体并过真实模板 smoke；标准画布与默认 profile 定稿；PowerPoint 核验记录；真实 VLM 与人工一致率校准记录；新路线 Golden A/B 通过 |
| **D3 外部与分发（pending）** | docs/示例/分发、外部用户验收、稳定性与依赖治理 | 外部 ≥3–5 样例达到“可直接交付/小改”；文档与状态一致；可分发；#149 draft 待上游 collector 401（issue #1297）修复后评估 |

| 历史里程碑（旧双场景路线，已暂停/被取代，保留可追溯） | 原目标 / 退出标准 | 现状 |
| --- | --- | --- |
| **M0 止血（0–2 天）** | Refine 保真不丢装饰图；需求/方案/计划入库；文档不夸大；C0 batch 待审批 | RF-019（PR #124）、本目录 4 份文档（PR #123）、DOC-001（PR #128 `0228741`）、WIP-001（PR #133 `902297b`）done；C0 后由 #156（`9919e88`）完成 |
| **M1 双场景可用（≈1 周）** | 场景 A 保真 + 优化重设计 + 交付级验证；场景 B 文档摄取 + 离线生成全链路 | 旧 GEN-001..004、RF-022/023/024/026 等已合并并可运行；但旧规则化 optimize 被用户否决（RF-027 #153 CLOSED），旧 Golden 未通过；被设计先行新路线取代 |
| **M2 交付成熟（≈1 个月）** | 真实语料回归、live LLM 评测、模板/主题选择、示例画廊与 PyPI/文档 | 旧管线 GEN-005 live 评测已执行（`completed_with_failures`，§4 历史 B）；GEN-004 模板/多画布 done；外部验收/分发无通过证据；随旧路线冻结 |
| **M3 差异化头部候选（≈3 个月）** | 图示语法扩展、模板资产、MCP/Agent 接入、benchmark 与社区闭环 | 未启动；旧路线冻结；外部/分发目标由新路线 D3 承接 |

旧 M0–M3 定义留档于上表与历史卡片表/旧 Golden 验收段落，不再作为当前退出标准；当前退出标准以 §1.1 新路线里程碑为准。

### 1.2 下一步队列（按顺序）

1. **AESTH-009 模板/源品牌 tokens 注入（pending/new，P0）**：把用户模板/源稿品牌的母版、版式、主题色、字体 tokens 真正注入 STYLE-002/redesign/native（当前 `--template`/源品牌仅 provenance/limitations，不注入母版/主题/字体）；补优先级/测试/docs 与真实模板 smoke；合并前不宣称已套用外观。
2. **人工盲评 / Golden A/B（pending，当前 0 份）**：基于本地 `redesign-v2` 的 contact sheet / `deck.pptx`，按 A/B/C（editorial/swiss/technical）三风格与 4 份源文档样例盲评“可直接交付/需小改/不可用”并记录失败原因；目标 **≥4/5“可直接交付或小改”**；失败用例入档；正式 Golden A/B 尚未通过（可执行步骤见 `golden-acceptance.md` §3.5）。
3. **真实 VLM 校准、标准画布、默认 profile、PowerPoint（pending）**：真实 VLM（非 mock）对渲染页评审，与人工盲评统计一致率/红线召回并写入 profile 版本记录（目标见 §1.3）；标准 13.333×7.5in 密集页字号/溢出适配与复验；默认 profile 定稿；PowerPoint 桌面端核验（字体度量/圆角/透明度/字距/notes）并记录环境。
4. **docs / 分发 / 外部用户**：同步 `docs/status.md`、本文件、`golden-acceptance.md` 与 README（DOC-005 完成本次最终同步）；外部用户验收（目标 ≥3–5 样例，见 §1.3）、分发与文档站点；#149 draft 视上游 collector 401（issue #1297）状态推进（当前 main 为 #142 临时 inline workflows，C0 #156 已接入字体/schema 门）。

### 1.3 量化验收卡（D2/D3，当前均未完成）

| 验收卡 | 量化目标 | 当前 | 验证方式 / 证据 |
| --- | --- | --- | --- |
| 人工盲评（Golden A/B 必需） | ≥4/5 份产物达到“可直接交付或小改”；任何“不可用”必须记录失败原因并阻断通过 | **0 份**（redesign-v2 技术产出已具备） | 按 `golden-acceptance.md` §3.5 对本地 `redesign-v2` 私有稿 A/B/C 三风格 + 4 份源文档样例（可按需加入 SV 丑稿）盲评；记录评分人/日期/产物/理由；填入 §8 签收表 |
| VLM judge agreement 目标（真实 VLM，非 mock） | 与人工三档盲评判定的逐稿一致率 ≥80%（至少 4/5 稿判定一致），红线召回 100%；不一致样本全部记录并用于 profile 校准 | **未开始**（adapter 仅本地 mock，profile 未校准） | 真实 VLM `pptforge review --critic vlm`（或 redesign 扩展接入）对渲染页评审；输出 agreement 统计/分歧清单/profile 版本记录；未达标前 VLM 不作正式 gate |
| 标准 13.333×7.5in 画布 | 真实私有稿 + 4 份源文档 + SV 丑稿在 `--canvas standard` 下全部通过硬门（static/OOXML/semantic/policy/editability/visual）且逐页回看无溢出/重叠/异常留白 | **未通过**；`wide 20×11.25in` 是当前唯一合格主交付画布，standard 密集页仍有字号/溢出限制 | 固定语料批量 `pptforge redesign ... --canvas standard --preview`；记录逐稿 visual 指标与失败页用例 |
| PowerPoint 桌面端检查 | 在 Microsoft PowerPoint 桌面端打开 redesign-v2 7 稿与标准画布输出，核对字体度量/圆角/透明度/字距/notes/放映无阻断缺陷或显式记录差异 | **0**（仅本地 LibreOffice + Pillow 回看） | 记录 PowerPoint 版本/OS/字体安装/逐稿检查结果与差异截图（不提交私有内容） |
| 模板/源品牌注入（AESTH-009） | `--template` 真正注入母版/版式/主题色/字体且优先级不回退；合成+真实模板 smoke 通过；报告 provenance 与实际应用一致 | **pending/new**（当前仅 provenance/limitations） | AESTH-009 测试 + 真实模板 smoke + report limitations 清理 |
| 外部用户验收 / 分发 | ≥3–5 个外部样例达到“可直接交付或小改”（1 个月内）；可安装分发与文档站点 | **0**；未分发 | 外部用户评分表（用户/日期/样例/结论/理由）；分发与发布记录 |

## 2. 设计先行路线卡片清单（当前主线）

| 卡片 | 优先级 | 状态 | 依赖 | 范围 | 内容与验收 |
| --- | --- | --- | --- | --- | --- |
| **AESTH-001** 离线设计评审内核 | P0 | **done**（PR #158，`d60b0ab`） | 无 | `src/pptforge/design/**` + `tests/test_design_review_core.py` + `docs/design/design-review-core.md` | 5 套中文 profile、7 维度 rubric/红线/AI-slop、版本化 schema v1、Heuristic/Replay/Composite、`review_deck`、脱敏与原子写；Heuristic 不伪造 `pass`（缺视觉能力时 `needs_human`）；不新增依赖 |
| **AESTH-002** 渲染、可编辑语义门、VLM critic 与 review CLI | P0 | **done**（PR #159，`97ea527`） | AESTH-001 | `src/pptforge/design/{render,editability,vlm_critic,report}.py`、`src/pptforge/cli.py` + tests + `docs/design/design-review-cli.md` | `pptforge review <deck.pptx>`（默认渲染+contact sheet、heuristic/replay/vlm、`--report/--markdown/--json`）；可编辑语义门与 `--native-mode`；VLM adapter（仅 mock 测试，未真实校准）；YAML spec 评审旧行为兼容；退出码 pass=0，其余 2 |
| **AESTH-003** SlideForge 原生适配器底座 | P0 | **done**（PR #157，`0b318e3`） | OSS-003 | `src/pptforge/adapters/**` + `tests/test_adapters_native.py` + `docs/design/native-adapter.md` | `NativeDeckBlueprint` → 原生 PPTX + editable_map/report；受控 vendor MIT `pptx_kit.py`；static/OOXML/语义/GatePolicy 门禁；原子 no-replace；清 `<p:style>`；图表显式 skipped；仅 Python API |
| **AESTH-004** 风格模板优先级与内置 stylepacks | P0 | **done**（PR #160，`c90735a7`） | AESTH-001 | `src/pptforge/design/{tokens,template,stylepacks/**}.py` + tests + `docs/design/design-template-priority.md` | 优先级 `user_template > user_style > source_theme > preset_style（默认 swiss）`；editorial/swiss/technical 3 套 MIT token/WCAG/语义版式/反 slop；已接入 redesign/STYLE-002；**用户模板/源品牌当前仅 provenance/limitations，实际注入待 AESTH-009** |
| **AESTH-005a** HTML→原生核心离线桥接 | P0 | **done**（PR #164，`dd97c94`） | AESTH-003/006 | `src/pptforge/design/html_native.py`、`src/pptforge/cli.py`（`design html-to-pptx`）+ tests + `docs/design/html-native-bridge.md` | snapshot/blueprint → 原生 PPTX 包；standard 13.333×7.5 / wide 20×11.25；整页位图拒绝；离线无浏览器；标准密集页存在字号/溢出边界 |
| **AESTH-005b** 浏览器 HTML 提取、安全隔离与 CLI `.html` | P0 | **done**（PR #166，`8218b48`，已合并） | AESTH-005a / 006 | `src/pptforge/design/html_native.py`、`src/pptforge/cli.py` + tests + `docs/design/html-native-bridge.md` | Playwright+Chrome 实时提取、默认 Chromium 沙箱、非本地网络阻断、栅格隔离清洗、`report.security`、`.html` CLI、rich runs；含 v3 残余混排折行/路线页布局修复；重资源上限与显式 `html_extraction_not_available` |
| **AESTH-006a** 原生字体保真与圆角修复 | P0 | **done**（PR #163，`cbb5967`） | AESTH-003 | `src/pptforge/adapters/**` + tests + `docs/design/native-adapter-fidelity.md` | 显式字体族/per-run 富文本/italic/char spacing；`allowed_font_families`；projection/reading 字段；`radius<=0` 真 `RECTANGLE`；默认 YaHei/旧行为不变 |
| **AESTH-006b** 设计门禁校准与 heuristic 修复 | P0 | **done**（PR #165，`23594e1`） | AESTH-006a | `src/pptforge/design/{critics,editability,models,rules}.py` + tests + `docs/design/native-fidelity-and-gates.md` | 阅读/投影分档（13pt 硬下限保留）、字体白名单接线、SLOP/深色页/密度校准；本地 B/C/A 校准 review B/C 100、A 93.6（P13 墨迹边界）；heuristic 未统计校准、非人工签收 |
| **STYLE-002** 通用 HTML 风格模板引擎 | P0 | **done**（PR #167，`cd8b7c1`） | AESTH-004 | `src/pptforge/design/html_template.py`、`src/pptforge/design/html_templates/*.json` + tests + `docs/design/style-002-html-template-engine.md` | `DeckOutline` → 3 风格 standalone 1920×1080 HTML；`outline_to_snapshot` 离线 snapshot → html-to-pptx；严格校验/确定性/无外链；已接入 redesign 主路径 |
| **AESTH-007a** 内容→outline/HTML 集成 | P0 | **done**（PR #169，`0352c4b`，已合并） | AESTH-005a/b、STYLE-002 | `src/pptforge/design/content_outline.py` + tests + `docs/design/content-outline.md` | `outline_from_pptx` / `outline_from_document`（md/txt/docx/pdf）→ 严格 `DeckOutline` + 脱敏 provenance/warnings/unsupported；文本/数字/引用/notes 保留；装饰形状/图表类型/合并等显式 unsupported；离线无 LLM/网络 |
| **AESTH-007b** 端到端 redesign/generate CLI 与交付包 | P0 | **done**（PR #170，`c002e4e`，已合并） | AESTH-007a、#166 | `src/pptforge/design/redesign.py`、`src/pptforge/cli.py` + tests + `docs/design/redesign-pipeline.md` | `pptforge redesign <source> --out <dir> [--style/--template/--canvas/--preview/--dpi/--profile/--report/--json]`；离线 snapshot → 原生 PPTX + 7 文件交付包 + 可选 preview/contact sheet；硬门 adapter static/OOXML/semantic/policy + editability + `--preview` visual（阻断）；design-review advisory（needs_human 不伪报 pass）；默认 wide 20×11.25in；失败 rc=2 无假产物；模板注入限制如实入 report |
| **AESTH-008** Redesign 质量标定与分页/阻断式视觉门 | P0 | **done**（PR #171，`390cab3`，已合并） | AESTH-007b | `src/pptforge/design/redesign.py`、`html_template.py`、`cli.py` + tests + `docs/design/redesign-{pipeline,quality-calibration}.md` | 修复超密分页过度（私有稿 v1 31 页 → v2 14 页）、稀疏页留白/墨迹不足与视觉门非阻断误导；阈值/角色分档未放宽；`--preview` visual 阻断（失败 rc=2 无假产物）；warnings_summary 分类；本地 redesign-v2 7 稿 rc=0/visual 0 issues/native=1/edit=1/notes 全页/needs_human |
| **AESTH-009** 模板/源品牌 tokens 注入 | P0 | **pending / new** | AESTH-004、AESTH-007b | `src/pptforge/design/{template,html_template,redesign}.py` + tests + docs | 用户模板/源稿品牌的母版/版式/主题色/字体 tokens 真正注入 STYLE-002/redesign/native；优先级与 provenance 一致；合成+真实模板 smoke；当前 `--template` 仅 provenance/limitations，不得宣称已套用外观 |
| **VLM 评审与校准** | P0 | **pending**（adapter 已合并但仅 mock） | AESTH-002、AESTH-007b | `src/pptforge/design/vlm_critic.py` + docs/evals | 真实 VLM 视觉评审执行与人工盲评统计校准（agreement 目标见 §1.3）；当前无真实服务评审记录、profile 阈值仍为工程先验；未校准前不作正式 gate |
| **人评 / Golden A/B 验收** | P0 | **pending（人工盲评 0 份）** | AESTH-007b/008、AESTH-009 | docs + 本地/外部验收 | 人工盲评 ≥4/5“可直接交付或小改”（当前 0）；失败用例入档；正式 Golden A/B 通过；评估标准见 `golden-acceptance.md` §3.5 |
| **标准画布 / 默认 profile / PowerPoint 核验** | P0 | **pending** | AESTH-007b | docs + 本地验收 | 标准 13.333×7.5in 密集页适配与复验；默认 profile 定稿；PowerPoint 桌面端字体度量/圆角/透明度/字距/notes 核验并记录环境 |
| **外部用户验收 / 分发 / docs** | P1 | **pending** | 上述 | docs + 分发流程 | 外部 ≥3–5 样例验收；README/status/golden/delivery 同步（DOC-005 已同步最终 redesign 事实）；分发与文档站点 |

### 本地 spike 输入（非仓库卡片/资产，未入库）

| 项 | 内容 | 现状 |
| --- | --- | --- |
| **OSS-001** PPT Master | 开源调研/对比 | 最终只作参考/受控借鉴，未引入代码 |
| **OSS-002** HTML 设计方向 | 3 风格 × 14 页 HTML 参考稿 | 本地 spike（未入库），支撑 stylepacks/STYLE-002 方向 |
| **OSS-003** SlideForge 原生适配器 | P0 方案 | 已按 AESTH-003 落地（MIT 单文件受控 vendor） |
| **NATIVE-001 / INTEG-001 / INTEG-002（native v1→v2→v3）** | 本地真实私有稿（未入库）wide 20×11.25in 集成 | v3：B 672/672、C 869/870、A 615/615 约 100% 原生；真实字体/italic/字距/notes 14/14/design_gate 通过；B/C 校准 review 100、A 93.6（P13 墨迹边界）；标准 13.333in 密集页仍有字号/溢出限制，wide 仅当前合格主交付；PowerPoint 桌面端未核；无人工盲评签收；视觉 VLM 仅 mock 未真实校准；v3 残余布局问题已由 AESTH-005b #166 修复并合并 |
| **redesign-v2（AESTH-007b/008 本地端到端复验）** | 7 稿：真实私有稿 × swiss/editorial/technical + 4 份 `examples/product/source_docs/` 文档 × swiss，`pptforge redesign ... --preview`（wide 20×11.25in） | 全部 rc=0、`quality.ok=true`、visual 0 issues（阻断）、native/edit=1.0、notes 全页、字体 Microsoft YaHei、`min_font_pt` 17.94–21.0；私有稿 3 风格各 14 页（v1 swiss 31→14），文档按 report 为 md 14 / txt 15 / docx 11 / pdf 13 页；`design-review` 全部 `needs_human`（私有 100.0，文档 94.6–98.2，残余 HIER003 advisory）；私有 warning 193–194（unsupported 189 = 109+80，转换 4–5），文档 3；**仅本地技术证据，非正式 Golden**：人评 0、VLM 未校准、PowerPoint 未核、模板未注入、标准画布限制仍在；页数以各 report 为准 |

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
| **GEN-001** 文档素材摄取 | P0 | **done**（PR #129，`bd153ac`，已合并） | 无 | `src/pptforge/io/**` + tests + `examples/product/` | md/txt/docx/pdf → `DocumentContent`；章节/段落/表格/图片/定位；错误路径与 sanitize；旧管线输入能力（新路线 `outline_from_document` 复用） |
| **GEN-002** 素材大纲/证据规划（离线 Replay + 规则 fallback） | P0 | **done**（PR #145，`662d08d`，已合并） | GEN-001 | `src/pptforge/roles/**` + `src/pptforge/io/*`（规划相关） + tests + `docs/design/gen-002-planning-provenance.md` | `DeckBrief`/`ClaimCard`/`ProvenanceMap`、受保护字段/gap、规则 fallback/Replay；文档见 `docs/design/gen-002-planning-provenance.md` |
| **GEN-003** `plan`/`generate --from` CLI + 端到端出片 | P0 | **done**（PR #148，`e9f2abf`，已合并） | GEN-002 | `src/pptforge/cli.py`、`generate/**` + tests + `docs/design/gen-003-cli-delivery.md` | 交付包 `deck.pptx` + `brief/evidence/report`；门禁+预览；rc=2 无假产物；旧管线主入口 |
| **GEN-004** 模板/品牌与多画布交付 | P1 | **done**（PR #151，`18ff949`，已合并） | GEN-003 | `generate/**` + tests + `docs/design/gen-004-template-delivery.md` | `--template` 模板优先、多画布 16:9/4:3/16:10/自定义、门禁与模板报告；旧管线保留 |
| **GEN-005** live LLM 端点评测与真实语料 | P1 | **done**（PR #150，`3454acd`，已合并；`completed_with_failures`） | GEN-003 | `examples/product/live_eval/**`、`docs/reviews/**`、`tests/**` | 已实际执行 live 评测并落盘：生产提示词 generate 0/4（不支持骨架阻断）、诊断约束 2/4 全门禁通过、规则 fallback 4/4 通过；不构成 Golden B 通过，属旧管线证据 |

### 跨场景 / 工程（历史与文档同步）

| 卡片 | 优先级 | 状态 | 依赖 | 范围（路径） | 内容与验收 |
| --- | --- | --- | --- | --- | --- |
| **DOC-001** docs/status + README 真实性收口 | P0 | done（PR #128，`0228741`） | 无 | `README.md` + `docs/**` + `tests/**` | 建立 `docs/status.md`、校正超前声明 |
| **DOC-002** 状态与计划同步 | P1 | done（PR #144，`bb5fb31`） | 无 | `docs/**` | 同步 2026-12-25 前基线事实 |
| **DOC-003** 状态/交付计划/Golden B 技术证据同步 | P1 | **CLOSED**（PR #155；未合并，被 DOC-004 取代） | 无 | `docs/**` | 旧草稿关闭；由 DOC-004/DOC-005 按设计先行新路线同步 |
| **DOC-004** 设计先行新路线状态同步 | P1 | **done**（PR #168，`63e37e7`，已合并） | DOC-002 | `docs/status.md`、`docs/design/product/{delivery-plan,golden-acceptance}.md`、`README.md` | 路线切换后首次同步；AESTH-007/008 完成前记录 |
| **DOC-005** 最终 redesign 状态与 Golden 证据同步 | P1 | **done**（本次 PR，docs-only） | DOC-004、AESTH-007b/008 | `docs/status.md`、`docs/design/product/{delivery-plan,golden-acceptance}.md`、`README.md` | 同步 AESTH-005b/007a/007b/008、STYLE-002 合入事实；清除过期 007/008 pending；记录 redesign CLI、阻断视觉门、模板限制、redesign-v2 技术证据与人工盲评 0/待办；不夸大、不改代码/测试/示例/C0/依赖/私有素材 |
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
| **AESTH-001 / 002** 设计评审内核与 CLI | [`../design-review-core.md`](../design-review-core.md)、[`../design-review-cli.md`](../design-review-cli.md) | 真实 VLM 校准、人工盲评统计校准待完成；redesign 中设计评审为 advisory |
| **AESTH-003 / 006a** 原生适配器与保真 | [`../native-adapter.md`](../native-adapter.md)、[`../native-adapter-fidelity.md`](../native-adapter-fidelity.md)、[`../native-fidelity-and-gates.md`](../native-fidelity-and-gates.md) | 模板/母版/主题注入（AESTH-009）、PowerPoint 桌面端核验；图表仍按 STYLE-002 重绘 |
| **AESTH-004 / STYLE-002** 模板优先级、stylepacks 与 HTML 引擎 | [`../design-template-priority.md`](../design-template-priority.md)、[`../style-002-html-template-engine.md`](../style-002-html-template-engine.md) | 用户模板/源品牌 tokens 真正注入（AESTH-009）；当前仅 provenance/limitations |
| **AESTH-005a/b** HTML→原生桥接 | [`../html-native-bridge.md`](../html-native-bridge.md)（含 005b 实时提取/安全隔离/CLI `.html`） | 标准画布密集页适配；浏览器提取依赖系统 Playwright+Chrome（可选路径） |
| **AESTH-007a** 内容抽取/大纲映射 | [`../content-outline.md`](../content-outline.md) | 启发式角色/标题需人工在 outline 层微调；装饰形状/图片/图表类型等显式 unsupported |
| **AESTH-007b / 008** redesign CLI 与质量标定 | [`../redesign-pipeline.md`](../redesign-pipeline.md)、[`../redesign-quality-calibration.md`](../redesign-quality-calibration.md) | 人工盲评、VLM 校准、PowerPoint 核验、标准画布；模板注入待 AESTH-009 |
| **GEN-001** 摄取设计 | 概要：[`solution-design.md`](solution-design.md) §3.1；实现见 `src/pptforge/io/**` | 独立摄取设计文档 **todo**：main 无 `docs/design/gen-001-*.md`；解析边界/错误码/schema 待后续补 |
| **GEN-002/003/004** 规划/CLI/模板 | [`../gen-002-planning-provenance.md`](../gen-002-planning-provenance.md)、[`../gen-003-cli-delivery.md`](../gen-003-cli-delivery.md)、[`../gen-004-template-delivery.md`](../gen-004-template-delivery.md) | 旧管线文档保留；新路线复验时注意边界 |
| **RF-024 / RF-026 / RF-018** | [`../skeleton-grammar-rf024.md`](../skeleton-grammar-rf024.md)、[`../rf-026-sparse-pages.md`](../rf-026-sparse-pages.md)、[`../image-formats.md`](../image-formats.md) | 旧 optimize 相关文档保留历史；RF-027 无独立设计文档（已 CLOSED） |
| **DOC / WIP / Golden** | [`golden-acceptance.md`](golden-acceptance.md)、[`wip-audit.md`](wip-audit.md)、[`../../status.md`](../../status.md) | DOC-005 同步 redesign 最终事实与 Golden 可执行人工验收步骤；新路线正式验收协议见 golden-acceptance |

## 4. 目标场景 Golden 验收（设计先行新路线 + 历史旧路线）

定义“可直接面向用户交付”的硬定义见 [`docs/design/product/README.md`](README.md)；新路线正式验收协议、技术证据与人工盲评步骤见 [`golden-acceptance.md`](golden-acceptance.md) §1–§3。**旧规则化 optimize 结果已被用户否决并冻结（RF-027 #153 CLOSED；DOC-003 #155 CLOSED）；旧 Golden A/B 均尚未通过；新路线技术闭环已有 redesign-v2 7 稿本地证据，但正式 Golden A/B 仍尚未通过（人工盲评 0，目标 ≥4/5“可直接交付或小改”）。**

### 新路线验收（当前有效协议，尚未通过）

输入：真实私有稿（未入库，仅本地脱敏复验）/ 3 份 SV 丑稿（`examples/product/ugly_decks/`，SV-002 `theme_card_audit_ugly.pptx` 为补充回归）/ 4 份源文档（`examples/product/source_docs/`）。当前入口：`pptforge redesign <source> --out <dir> [--style editorial|swiss|technical] [--preview]`（默认 wide 20×11.25in；AESTH-007b/008 已合入 main），产出原生 PPTX + 交付包（`deck.pptx`/`deck.html`/`outline.json`/`design-review.json`/`editable-map.json`/`conversion-report.json`/`report.json`，`--preview` 含 preview/contact sheet）；adapter static/OOXML/semantic/policy + editability + `--preview` 视觉门全过；原生比例 ≥0.9、文本可编辑、notes/字体/富文本保真；人工盲评 ≥4/5“可直接交付或小改”；AESTH-009 模板注入、标准 13.333×7.5in、默认 profile、PowerPoint 桌面端核验、真实 VLM 校准待完成；失败用例入档。当前本地技术证据：redesign-v2 7 稿 rc=0、visual 0 issues、native/edit=1.0、notes 全页、heuristic `needs_human`（私有 100.0，文档 94.6–98.2）；无人工盲评，正式未通过。

### 历史 A（旧规则化 optimize，已否决/冻结）

流程：3 份真实已有 `.pptx` → `refine diagnose` → `refine plan --strategy optimize` → `refine transform --strategy optimize` → 硬门 + 逐页回看 + 人评。该路线已被用户否决（RF-027 #153 CLOSED），旧 Golden A 语料与基线保留但**冻结且尚未通过**；见 `golden-acceptance.md` 历史章节。

### 历史 B（旧文档生成管线，保留技术证据，待新路线复验）

流程：md/docx/pdf 素材 → 摄取 `DocumentContent` → 大纲/证据规划（离线 Replay/规则 fallback）→ 骨架引擎出片 → 静态/OOXML/视觉硬门 + 真实渲染逐页回看 + 人评。GEN-001..005 已合并并可用；GEN-005 live 评测已执行（生产提示词 generate 0/4、诊断约束 2/4 全门禁通过、规则 fallback 4/4 通过，见 `docs/reviews/live-eval-2026-12-25.md`），但**旧 Golden B 尚未通过，也不构成新路线验收**；新路线文档输入已可由 `pptforge redesign` 产出技术交付并待人工盲评。

## 5. 验收/测试矩阵（每卡适用）

| 层级 | 检查 | 门禁 |
| --- | --- | --- |
| 单元/契约 | pytest 新增+回归；schema/错误路径/确定性 | 全绿 |
| 静态 | `ruff check src tests`、`mypy src` | 零错误 |
| 干净环境 | 独立干净 venv（如 `<clean-venv>`）editable 安装后全套 pytest | 零失败 |
| 静态质量门 | `run_gates`（ST* critical=0）、OOXML 包校验 | 通过 |
| 渲染视觉 | soffice→pdftoppm→`check-visual`（role 分档）+ 逐页回看；记录证据文档 | 通过或显式阻断（不假称通过）；`redesign --preview` 下 visual 为阻断硬门 |
| 交付完整性 | 产物/报告/映射/预览齐全；失败无假产物；源文件只读 | 通过；`redesign` 原子提交/回滚、失败 rc=2 |
| 评审 | change-harness 双评审 + base-ref trusted tests + verdict/merger | 无 critical |

## 6. 执行与治理

- 每张卡按 change-harness PR 闭环到合并/明确 blocked（规则见 `AGENTS.md` 与仓库 PR/CI 配置）；卡片完成后更新进度列与本文件状态。当前主线：**AESTH-009 模板/源品牌注入（pending/new）→ 人工盲评/Golden A/B（0 → ≥4/5，见 `golden-acceptance.md` §3.5）→ 真实 VLM 校准/PowerPoint 桌面端/标准画布与默认 profile → docs/分发与外部用户 → 上游 #149 draft**。已合并基线：`origin/main` `390cab3`（GEN-001..005、RF-018/023/024/026、AESTH-001/002/003/004/005a/005b/006a/006b/007a/007b/008、STYLE-002、C0 #156、RF-019/020/021/022/025、DOC-001/002/004、WIP-001、SV-001/002；DOC-005 随本 PR）；RF-027 #153 / DOC-003 #155 CLOSED；旧 optimize 路线暂停/被取代。
- 人工介入点仅：①目标/KPI 与范围取舍；②root/C0 与凭据授权；③视觉审美最终签收；④对外发布/社区动作。
- 本计划动态维护：每张新卡必须关联 `requirements.md` 的需求编号与验收要点，否则不进入队列；新路线卡片同时关联 `golden-acceptance.md` 新协议。
