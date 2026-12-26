# PPTForge 能力状态（单一事实来源）

更新：2026-12-26（DOC-004 设计先行新路线状态同步；基线 `origin/main` `cd8b7c1`，含 GEN-001..005、RF-018/023/024/026、AESTH-001/002/003/004/005a/006a/006b、STYLE-002、C0 #156 `9919e88`；`AESTH-005b` #166 评审中未合并，`AESTH-007a` 在途、`AESTH-007b` 待办；旧规则化 optimize 路线已暂停/被取代）
口径：只记录已在 `origin/main` 实现并有可复现证据或明确验证边界的能力；未实现、未验证与已知缺口单列。本地 spike 仅记录脱敏指标（私有稿未入库，不记录原文/截图/本机路径），不代表仓库已实现能力或正式验收。产品目标与验收定义见 [`docs/design/product/README.md`](design/product/README.md)、[`requirements.md`](design/product/requirements.md)、[`solution-design.md`](design/product/solution-design.md)、[`delivery-plan.md`](design/product/delivery-plan.md)、[`golden-acceptance.md`](design/product/golden-acceptance.md)。

> 路线变更（2026-12-25/26）：用户否决旧规则化 `optimize`（`RF-027` PR #153 已 CLOSED；`DOC-003` PR #155 已 CLOSED）；旧双场景「规则化 optimize + 文档生成」主线暂停并被**设计先行/开源组合**新路线取代。旧 `refine` / `plan` / `generate` 命令与历史记录保留，但旧 Golden A 已冻结且未通过，旧 Golden B 证据属老管线、待新路线复验；不得据旧 optimize 结果宣称可交付。

## 1. 当前已实现且已验证

### 1.1 设计先行新路线（当前主线，`origin/main` 已合并）

| 能力 | 现状 | 证据 / 边界 |
| --- | --- | --- |
| 设计评审内核（AESTH-001） | 离线、确定性、可插拔评审内核：7 维度、5 套中文 profile（editorial / consulting / swiss / technical / executive）、版本化 JSON Schema v1、`HeuristicCritic` / `ReplayVisualCritic` / `CompositeCritic`、`review_deck` 原子写；红线一票否决、分歧/失败/低置信显式 `needs_human`；Heuristic 不判断纯视觉审美（缺 `visual_aesthetics` 时不给 `pass`，不伪造通过）；输入路径/凭据递归脱敏；未引入 pydantic（标准库 dataclass 契约） | PR #158（`d60b0ab`）、`src/pptforge/design/{models,critics,review,schema,profiles/**}.py`、`docs/design/design-review-core.md`、`tests/test_design_review_core.py` |
| 评审 CLI 与可编辑语义门（AESTH-002） | `pptforge review <deck.pptx>`：默认真实渲染逐页 PNG + contact sheet（缺 soffice/pdftoppm 显式失败）、`--profile`、`--critic heuristic|replay|vlm`、`--no-render`、`--report/--markdown/--json`；可编辑语义门 `evaluate_editability`（原生对象比例、文本可编辑、notes、字体族/有效字号、SVG-only blip、外部关系）与 `--require-editable/--min-native-ratio/--require-notes/--native-mode`（失败强制 `verdict=fail`、rc=2）；VLM `VLMVisualCritic`（OpenAI-compatible、环境变量、超时/重试/响应上限/重定向拒绝/脱敏）已实现但**仅本地 mock 测试，未做真实 VLM 调用与校准**；原 YAML spec 评审委员会保持 0/1 兼容 | PR #159（`97ea527`）、`src/pptforge/design/{render,editability,vlm_critic,report}.py`、`src/pptforge/cli.py`、`docs/design/design-review-cli.md`、`tests/test_aesth002_render_review.py` |
| SlideForge 原生适配器（AESTH-003） | `NativeDeckBlueprint` → 原生可编辑 PPTX：`deck.pptx` + `editable_map.json` + `report.json`；受控 vendor MIT SlideForge `pptx_kit.py`（pinned commit，保留 `LICENSE`/`NOTICE`，未引入 AGPL 组件）；staging + 静态/OOXML/语义/`GatePolicy` 门禁 + 原子 no-replace 发布；清除全部 `<p:style>`、字体写 latin/ea/cs、zip 时间戳归一；图表显式 `skipped` + warning（不冒充已交付）；当前仅 Python API、未接 CLI，不读模板/不直接解析 HTML | PR #157（`0b318e3`）、`src/pptforge/adapters/**`、`docs/design/native-adapter.md`、`tests/test_adapters_native.py` |
| 模板优先级与 3 套风格包（AESTH-004） | `resolve_design_source(...)` 严格按 **用户模板 > 用户显式风格 > 源稿品牌主题（仅继承主题/字体/母版/画布/Logo 元数据，旧版式不保留、布局重建） > 内置预设（确定性默认 `swiss`）**；3 套自有 MIT stylepack（editorial / swiss / technical）：9 槽 palette、WCAG 对比度校验、字阶/间距/网格 token、8 类语义版式槽位（禁止坐标键）、SLOP001–005 红线、review profile 映射与 provenance；模板/源稿只读、缺失/损坏/加密/超大显式错误，不静默换模板；尚未接 CLI/generate（待 AESTH-007） | PR #160（`c90735a7`）、`src/pptforge/design/{tokens,template,stylepacks/**}.py`、`docs/design/design-template-priority.md`、`tests/test_design_template_priority.py` |
| 原生保真与门禁校准（AESTH-006a/b） | 蓝图/适配器支持显式字体族、per-run 富文本（bold/italic/color/size/char spacing），覆盖标题/副标题/文本/形状/表格单元格/notes 并报告实测 `font_families`；`GatePolicy.allowed_font_families` 白名单与 `font_size_mode=projection|reading`（默认投影型；全稿 13pt 硬下限不因 reading 放宽）；`radius<=0` 输出真 `RECTANGLE`（不再 `roundRect adj=0`）；heuristic 假阳性校准（标题带、SLOP001 全宽网格线、SLOP002 数据条/页眉 chrome、深色满版页、架构图密度阈值、profile 字体/字号过滤）；默认行为与旧测试不变 | PR #163（`cbb5967`）、PR #165（`23594e1`）、`docs/design/native-adapter-fidelity.md`、`docs/design/native-fidelity-and-gates.md`、`tests/test_aesth006_adapter_fidelity.py`、`tests/test_aesth006_native_fidelity.py`。边界：heuristic 仍是确定性代理、profile 未做人工统计校准；本地 A/B/C 校准为 spike 证据；未在 PowerPoint 桌面端核验 |
| HTML→原生离线桥接（AESTH-005a） | `pptforge design html-to-pptx <snapshot.json|blueprint.json> --out <dir|pptx> [--canvas standard|wide|WxH] [--title/--author]`：DOM snapshot JSON/mapping 或 `NativeDeckBlueprint` → `NativeDeckBlueprint` → `SlideForgeNativeAdapter` → 可编辑语义门复验 → 原子发布；目录包含 `deck.pptx`、`editable_map.json`、`report.json`、`blueprint.json`、`conversion_report.json`（可选 `assets/`）；`standard` 13.333×7.5in 默认、`wide` 20×11.25in；拒绝整页位图（`full_page_raster_forbidden`）；无新增依赖、不绕过适配器；`.html` 输入在当前 main 显式报 `html_extraction_not_available`（待 #166） | PR #164（`dd97c94`）、`src/pptforge/design/html_native.py`、`docs/design/html-native-bridge.md`、`tests/test_aesth005_html_native.py`。边界：标准画布对密集 1920×1080 稿因 13pt 下限相对放大，密集页仍可能折行/拥挤/溢出；`wide` 为当前合格主交付画布；无浏览器实时提取（#166 评审中） |
| 通用 HTML 风格模板引擎（STYLE-002） | 严格语义大纲 `DeckOutline` → 3 风格 standalone 1920×1080 HTML（editorial / swiss / technical；无外链/脚本/字体二进制/时间戳；CSS token 来自 stylepacks；备注入 `data-notes`；支持 cover/agenda/section/content/key-points/cards/data/chart/table/timeline/roadmap/comparison/quote/summary 与 text/bullets/cards/kv/stat/table/comparison/chart/image/timeline/quote/callout 元素）；`outline_to_snapshot` 离线确定性产出 `dom_snapshot` 直接供 AESTH-005a 桥接；未知风格/非法 outline 显式报错；不新增依赖；尚未接 CLI/content 转换（AESTH-007） | PR #167（`cd8b7c1`）、`src/pptforge/design/html_template.py`、`src/pptforge/design/html_templates/*.json`、`docs/design/style-002-html-template-engine.md`、`tests/test_style002_html_template.py` |
| 在途（未合并，不计入 main 能力） | **AESTH-005b PR #166**（浏览器实时 HTML DOM 提取 + Chromium 沙箱/网络阻断/栅格隔离清洗 + CLI `.html` + `report.security` + v3 残余混排折行/路线页布局修复）仍为 OPEN/in review；合并前 main 的 `design html-to-pptx` 不接受 `.html` 实时输入 | `docs/design/html-native-bridge.md` 的 005b 扩写仅在 PR #166 分支；main 不含相关代码 |

### 1.2 保留的旧管线能力（非当前主线）

| 能力 | 现状 | 证据 / 边界 |
| --- | --- | --- |
| YAML→PPTX 生成与门禁 | `pptforge doctor` / `validate` / `build` / `verify` / `review` / `check-visual` 可用；`build` 确定性渲染，未知骨架/非法 spec 报错；11 个声明式骨架（`track`/`stat`/`topology`/`hero`/`split`/`table`/`chart`/`flow`/`matrix`/`cover`/`summary`） | `src/pptforge/cli.py`、`src/pptforge/models.py:20`、`src/pptforge/engine/skeletons.py`、`tests/test_smoke.py`、`tests/test_skeletons.py`、`tests/test_skeleton_grammar_rf024.py` |
| 静态门（ST001–ST006）与 OOXML 预检 | 字体名、投影级字号（下限 13pt）、越界、WCAG 对比度、文本溢出估算、文本框重叠；OOXML001–004/006–009 与轴 ID 修复；`verify` 集成预检 | `src/pptforge/gates/checks.py`、`src/pptforge/gates/ooxml.py`、`src/pptforge/engine/ooxml_fix.py`、`tests/test_gates.py`、`tests/test_ooxml.py` |
| 视觉门（VS001/VS002）与真实渲染 | 按页型分档阈值（内容页墨迹 ≥15% / 最大空白块 ≤28%，封面 2%/72%、分隔页 2%/70%、结论页 2%/60%）；深底满版页豁免留白判定；`verify` 串起静态/OOXML → soffice→PDF→pdftoppm → 视觉门 + 可选 SDK schema | `src/pptforge/gates/visual.py`、`src/pptforge/engine/verify.py`、`tests/test_visual.py`、`tests/test_verify.py`、`docs/verification.md`、`docs/design/render-verification.md` |
| Refine 保真/规范化/改写/质量验证（保留部分） | `pptforge refine diagnose / plan / transform / normalize / rewrite`；verbatim 保真重建、模板/母版/版式继承、交付包与 before/after、已确认 normalize 应用、opt-in 拆页、RF-019/020 保真、RF-025 字体别名、RF-022 `--verify-quality`（opt-in 交付级门禁）；`rewrite` 仍仅建议报告、未接自动应用 | `src/pptforge/refine/**`、`src/pptforge/cli.py`、`tests/test_refine_*.py`、`docs/design/refine-v1-architecture.md`、`docs/design/render-verification.md` |
| Refine 规则化 optimize（已暂停/被取代） | RF-021/023/026 的 `--strategy optimize`（含 `p:style` 保真、稀疏 cover/summary 重排、`--preserve-theme-shapes`）代码已合并，但用户否决旧规则化 optimize 路线（RF-027 PR #153 CLOSED），由设计先行新路线取代；**不再作为交付主线，不宣称 Golden A 通过**，旧 Golden A 冻结 | PR #126（`12fee16`）、PR #134（`bf8111c`）、PR #147（`6b32e62`）；历史记录见 `docs/design/product/golden-acceptance.md` §6/§9 |
| 文档素材生成旧管线（GEN-001..005） | `pptforge plan/generate --from`：md/txt/docx/pdf 摄取、离线 Replay/规则 fallback 大纲与证据/provenance、骨架出片、静态/OOXML/真实渲染视觉门、原子交付包 `deck.pptx` + `brief.json` + `evidence.json` + `report.json`、`--template` 模板/多画布；**保留为旧生成管线，非当前设计先行主线** | PR #129（`bd153ac`）、PR #145（`662d08d`）、PR #148（`e9f2abf`）、PR #151（`18ff949`）、PR #150（`3454acd`）、`docs/design/gen-00{2,3,4}-*.md`、`tests/test_document_ingest.py`、`tests/test_gen002_planning.py`、`tests/test_gen003_cli.py`、`tests/test_gen004_template_delivery.py` |
| GEN-005 live LLM 端点评测 | 已实际执行并落盘报告（`completed_with_failures`，诚实记录失败）：生产提示词 generate 0/4（Director 可选骨架含交付通路不支持骨架，页面构建前阻断）；诊断约束 prompt 2/4 全门禁通过（ai_ops 8 页、manufacturing 7 页）、2 个真实门禁失败；规则 fallback 4/4 通过；50 次 live 调用 0 transport/JSON 解析失败 | PR #150（`3454acd`）、[`docs/reviews/live-eval-2026-12-25.md`](reviews/live-eval-2026-12-25.md)、`examples/product/live_eval/**`、`tests/test_gen005_live_eval.py`。**不构成 Golden B 通过**，属旧管线证据，待新路线复验 |
| Golden 语料与验收入口 | `examples/product/` 已入库 SV-001/SV-002 语料：3 份通用合成丑稿 + 1 份脱敏等价合成丑稿（含 `p:style` AUTO_SHAPE）+ 4 份 md/txt/docx/pdf 素材与确定性生成脚本；仅语料/回归入口，不代表验收通过 | PR #131（`fed75d5`）、PR #143（`1b46bb5`）、`examples/product/**`、`tests/test_golden_fixtures.py` |
| 文档事实来源、WIP 审计与 RF-018 评估 | DOC-001 建立 `docs/status.md` 并校正 README；DOC-002 同步；WIP-001 本地 stale main 67 项 WIP 只读审计；RF-018 非 PPT 独立图片/导出设计评估（仅文档，非已实现能力） | PR #128（`0228741`）、PR #144（`bb5fb31`）、PR #133（`902297b`）、PR #146（`11bb1b9`）、`docs/design/product/wip-audit.md`、`docs/design/image-formats.md` |
| CI 与 C0（#156 已完成） | C0 PR #156（`9919e88`）已合并：base-ref 测试依赖修复、`render-preview` 安装 `fonts-noto-cjk` 并显式校验中文字体、`quality` 接入固定版本 `ooxml-validate@0.0.6` Open XML SDK schema 校验（不可用失败闭合）、最小权限；当前 main 仍为 #142 临时 inline workflows（上游 collector 401 issue #1297）；#149 draft（迁移最新 change-harness templates）仍 open 未合并 | PR #156（`9919e88`）、`.github/workflows/ci.yml`、`.github/workflows/base-ref-reusable.yml`；历史 #127 → #140 → #142 |

### 1.3 本地 spike 技术证据（未入库私有稿，仅记指标；不计入 main 能力）

| 项目 | 本地证据（脱敏指标） | 结论 / 边界 |
| --- | --- | --- |
| OSS-001 PPT Master | 本地开源调研/对比 spike；未引入代码或依赖 | 最终仅作参考/受控借鉴（`docs/design/research/oss-landscape.md` 记调研边界） |
| OSS-002 HTML 设计方向 | 3 风格 × 14 页 HTML 参考稿（本地产物未入库） | 支撑 editorial / swiss / technical 三方向与 STYLE-002 模板引擎；不把参考稿当已交付产物 |
| OSS-003 SlideForge 原生适配器 | P0 推荐方案为 SlideForge 原生 OOXML 构造底座 | 已按 AESTH-003 落地（受控 vendor 单文件 MIT `pptx_kit.py`） |
| NATIVE-001 / INTEG-001 / INTEG-002（native v1→v2→v3） | 在真实私有稿（未入库、不记录原文/路径）上做本地集成：v3 在 `wide 20×11.25in` 上 B 672/672、C 869/870、A 615/615 约 100% 原生；真实字体/italic/字距/notes 14/14/design_gate 已通；B/C 校准 review 100、A 93.6（P13 墨迹边界）；v1 阶段已入库文档记录 B 669/669、C 1317/1318 与 heuristic 64.0/45.2 fail，v2 引入 AESTH-006 真实字体/富文本/门禁校准并扩展到 A/B/C | **仅本地 spike 证据**：标准 13.333×7.5in 密集页仍有字号/溢出问题，wide 仅当前合格主交付画布；PowerPoint 桌面端未核；尚无人工盲评签收；视觉 VLM 仅 mock 未真实校准；v3 残余混排折行/路线页布局已在 AESTH-005b #166 分支修复待合并 |

## 2. 未实现 / 未验证 / 已知缺口

| 项 | 事实 | 影响 / 关联 |
| --- | --- | --- |
| AESTH-005b #166 浏览器桥接 | PR #166 OPEN/in review，含实时 HTML/DOM 提取、Chromium 沙箱/网络阻断/栅格隔离清洗、`report.security`、CLI `.html` 与 v3 残余修复；**尚未合并，不计入 main** | 合并前 main 的 `design html-to-pptx` 仅支持离线 snapshot/blueprint，`.html` 显式报 `html_extraction_not_available`；下一步先合 #166 |
| AESTH-007a / AESTH-007b | AESTH-007a in_progress（内容→outline/HTML 集成，本地在途未落 main）；AESTH-007b pending（端到端 redesign/generate CLI 与交付编排） | 当前 main 无完整 redesign/generate 单命令、无内容→大纲→HTML 自动转换、无新路线正式交付包；下一步主线 |
| 标准画布与默认 profile | 标准 13.333×7.5in 密集页仍有字号提升导致的折行/拥挤/溢出问题；wide 20×11.25in 是当前唯一合格主交付画布；默认 profile 尚未最终确定 | 新路线正式交付前需收敛标准画布适配与默认 profile（或明确产品口径） |
| 真实 VLM 视觉评审与校准 | `pptforge review --critic vlm` adapter 已实现但仅本地 mock 测试；无真实 VLM 服务评审记录、无人工评分统计校准；5 套 profile 权重/阈值仍为工程先验（`offline_heuristic_v1_uncalibrated`）；Heuristic 不判断纯审美、默认不产生 `pass` | 视觉评审/校准未完成；不得把 heuristic 分数或 mock VLM 当正式审美验收 |
| 人工盲评与 Golden 验收 | 新路线正式 Golden A/B 尚未通过：人工盲评 0 份（目标 ≥4/5“可直接交付或小改”）；无人工签收；旧规则化 optimize Golden A 已冻结、RF-027 #153 CLOSED；旧文档生成管线 Golden B 仅有 GEN-005 证据，待新路线复验 | 见 [`golden-acceptance.md`](design/product/golden-acceptance.md)；不得宣称可直接交付 |
| PowerPoint 桌面端核验 | 仅在本地 LibreOffice + Pillow 渲染/回看；Microsoft PowerPoint 桌面端字体度量、圆角/透明度/字距呈现未验证；Windows/WPS 未核 | 交付前必须补 PowerPoint 核验并记录环境/字体 |
| 外部用户验收 / 分发 | 无外部用户样例验收（目标 ≥3–5 个外部样例达到“可直接交付/小改”）、无 PyPI/对外分发/文档站点发布 | 外部验收与分发待完成 |
| 旧管线遗留缺口（非当前主线） | 旧 `plan/generate` live 生产提示词 generate 0/4（骨架契约不一致、table 无表格晚失败、长标题 cover 溢出、稀疏页视觉边界）；`refine rewrite` 仅建议报告；主 CLI 无 `inspect` / `mcp`；旧 `refine` 复杂对象/拆页版面均衡仍有限制 | 保留追溯；不作为新路线前置，除非新路线复用相关模块 |
| 旧规则化 optimize（已暂停/被取代） | 默认 `refine` 策略仍 `preserve`；旧 `--strategy optimize`（RF-021/023/026）代码保留但不再作为交付主线；旧 Golden A 冻结 | 不再以旧 optimize 结果宣称优化能力成功；新路线取代 |

补充验证边界：

- `pptforge build` 只负责渲染（含轴 ID 修复）；静态门与 OOXML 包预检在 `pptforge verify` / `bridge` 闭环中执行，或按 `docs/verification.md` 单独调用；完整交付仍以 `verify` + 真实渲染逐个 PNG 回看为准。
- `pptforge verify <spec> -o <out.pptx> [--report <json>]`：`--report` 写出含 `ok/static_issues/visual_issues/pages[]/schema_status/schema_issues/notes` 的 JSON 验证报告（见 `src/pptforge/cli.py` 的 `--report` 选项与 `engine/verify.py` 的 `VerifyResult.summary`）；`--schema` 在校验器可用时运行 Open XML SDK，`--require-schema` 不可用时返回 2。
- Open XML SDK schema 校验需要外部校验器（`ooxml-validate` / `OOXMLValidatorCLI` / `PPTFORGE_OOXML_VALIDATOR`）；不可用时 `verify --schema` 显式记 `unavailable`，`--require-schema` 退出码 2，不冒充通过。CI 已由 C0 #156（`9919e88`）接入 `ooxml-validate@0.0.6` 与 `fonts-noto-cjk`。
- 设计评审 `pptforge review <deck.pptx>` 的退出码：`pass=0`，`fail` / `needs_human` / 执行错误均为 2；`--no-render` 跳过渲染，`--critic vlm` 是唯一会发起网络请求的路径且需显式 `PPTFORGE_VISION_*` 环境变量。

## 3. Golden 验收定义（新路线；历史旧路线冻结）

“可直接面向用户交付”的硬定义见 [`docs/design/product/README.md`](design/product/README.md)：内容保真、原生可编辑、结构硬门 critical=0、真实渲染视觉门通过并逐页回看、交付包完整且失败路径不产假成功、可复现；视觉审美最终保留人工确认。

- **旧规则化 optimize / 旧文档生成（已暂停/冻结）**：旧 Golden A（3 份真实丑稿 → `refine --strategy optimize`）已被用户否决（RF-027 #153 CLOSED），旧结果不通过且冻结；旧 Golden B 的 GEN-001..004/GEN-005 证据保留为老管线记录，待新路线复验。历史命令与基线见 [`golden-acceptance.md`](design/product/golden-acceptance.md) §6/§7/§9。
- **设计先行新路线（当前验收协议，尚未通过）**：输入为真实私有稿（未入库）/ 3 份 SV 丑稿 / 4 份源文档；目标是一条命令产出原生 PPTX + 交付包，静态/OOXML/语义/视觉门全过、原生比例 ≥0.9、文本可编辑、盲评 ≥4/5“可直接交付或小改”，并记录失败用例。当前人工盲评 0 份，新路线正式 Golden 尚未通过；标准 13.333in、默认 profile、PowerPoint 核验、真实 VLM 校准均待完成。详见 [`golden-acceptance.md`](design/product/golden-acceptance.md) §1–§3。

## 4. 下一步队列

当前主线：**AESTH-005b PR #166（in review，合并前不写已合）→ AESTH-007a / AESTH-007b 端到端 redesign/generate CLI → 人评（盲评 ≥4/5）/标准 13.333in 画布/默认 profile → 真实 VLM 评审与校准、PowerPoint 桌面端核验 → docs/分发与外部用户验收**。

已合并基线（`origin/main` `cd8b7c1`）：GEN-001..005、RF-018/023/024/026、AESTH-001/002/003/004/005a/006a/006b、STYLE-002、C0 #156、DOC-001/002、WIP-001、SV-001/002、RF-019/020/021/022/025；旧规则化 optimize（RF-021/023/026）已暂停/被设计先行取代；RF-027 #153 与 DOC-003 #155 已 CLOSED。

- **AESTH-005b（PR #166，in_review，未合并）**：完成浏览器提取安全隔离、CLI `.html` 入口与 v3 残余混排折行/路线页布局修复；合并后同步更新本文与 `golden-acceptance.md`。
- **AESTH-007a（in_progress）**：设计先行链路的内容/大纲 → HTML 模板衔接（复用 STYLE-002 `DeckOutline`/`outline_to_snapshot` 与 stylepack）。
- **AESTH-007b（pending）**：端到端 redesign/generate CLI 与交付包（一条命令产出原生 PPTX + 报告/预览；沿用 `design html-to-pptx` 与 `review` 的能力）。
- **之后（pending）**：标准 13.333×7.5in 密集页字号/溢出适配；默认 profile 与盲评流程定稿；真实 VLM 视觉评审/校准；PowerPoint 桌面端核验；新路线正式 Golden A/B 人工盲评（0 → 目标 ≥4/5）；外部用户验收/分发；#149 draft 待上游 collector 401（issue #1297）修复后推进（当前 main 为临时 inline workflows，C0 #156 已完成字体/schema 接入）。
- 旧 `refine --strategy optimize` / 旧 `plan/generate` 不作为下一步主线；保留兼容运行与历史文档，不据此宣称 Golden 通过。

## 5. 相关文档

- 设计评审内核：[`docs/design/design-review-core.md`](design/design-review-core.md)
- 设计评审 CLI 与 VLM/可编辑语义门：[`docs/design/design-review-cli.md`](design/design-review-cli.md)
- SlideForge 原生适配器：[`docs/design/native-adapter.md`](design/native-adapter.md)、[`docs/design/native-adapter-fidelity.md`](design/native-adapter-fidelity.md)
- 原生保真与门禁校准：[`docs/design/native-fidelity-and-gates.md`](design/native-fidelity-and-gates.md)
- 风格模板优先级与风格包：[`docs/design/design-template-priority.md`](design/design-template-priority.md)
- HTML→原生桥接：[`docs/design/html-native-bridge.md`](design/html-native-bridge.md)（005b 扩写见 PR #166，未合并）
- 通用 HTML 模板引擎：[`docs/design/style-002-html-template-engine.md`](design/style-002-html-template-engine.md)
- Golden 验收与语料：[`docs/design/product/golden-acceptance.md`](design/product/golden-acceptance.md)
- 交付计划与任务：[`docs/design/product/delivery-plan.md`](design/product/delivery-plan.md)
- 本地 stale main WIP 审计：[`docs/design/product/wip-audit.md`](design/product/wip-audit.md)
- GEN-005 live 端点评测报告：[`docs/reviews/live-eval-2026-12-25.md`](reviews/live-eval-2026-12-25.md)
- 验证方案 / OOXML schema / 真实渲染 / Refine E2E：[`docs/verification.md`](verification.md)、[`docs/ooxml-schema-validation.md`](ooxml-schema-validation.md)、[`docs/design/render-verification.md`](design/render-verification.md)、[`docs/design/refine-e2e-verification.md`](design/refine-e2e-verification.md)
- 产品需求 / 方案 / 交付计划：[`docs/design/product/README.md`](design/product/README.md)
