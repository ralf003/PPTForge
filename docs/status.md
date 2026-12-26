# PPTForge 能力状态（单一事实来源）

更新：2026-12-26（DOC-005 最终 redesign 状态同步；基线 `origin/main` `390cab3`，含 GEN-001..005、RF-018/023/024/026、AESTH-001/002/003/004/005a/005b/006a/006b/007a/007b/008、STYLE-002、DOC-004、C0 #156 `9919e88`；**AESTH-009 模板/源品牌注入 pending/new**；旧规则化 optimize 路线已暂停/被取代；**Golden A/B 人工盲评签收仍为 0，正式未通过**）
口径：只记录已在 `origin/main` 实现并有可复现证据或明确验证边界的能力；未实现、未验证与已知缺口单列。本地 spike 与 `redesign-v2` 仅记录脱敏指标（私有稿未入库，不记录原文/截图/本机路径），不代表仓库已实现能力或正式验收。产品目标与验收定义见 [`docs/design/product/README.md`](design/product/README.md)、[`requirements.md`](design/product/requirements.md)、[`solution-design.md`](design/product/solution-design.md)、[`delivery-plan.md`](design/product/delivery-plan.md)、[`golden-acceptance.md`](design/product/golden-acceptance.md)。

> 路线变更（2026-12-25/26）：用户否决旧规则化 `optimize`（`RF-027` PR #153 已 CLOSED；`DOC-003` PR #155 已 CLOSED）；旧双场景「规则化 optimize + 文档生成」主线暂停并被**设计先行/开源组合**新路线取代。旧 `refine` / `plan` / `generate` 命令与历史记录保留，但旧 Golden A 已冻结且未通过，旧 Golden B 证据属老管线、待新路线复验；不得据旧 optimize 结果宣称可交付。
>
> 合入基线（`origin/main` `390cab3`）：`AESTH-005b` #166 `8218b48`（浏览器实时 HTML 提取/安全隔离/CLI `.html`）、`AESTH-007a` #169 `0352c4b`（内容→outline 映射）、`AESTH-007b` #170 `c002e4e`（一条命令端到端 redesign CLI）、`AESTH-008` #171 `390cab3`（分页/稀疏页布局与阻断式视觉门）、`STYLE-002` #167 `cd8b7c1`、`DOC-004` #168 `63e37e7`、C0 #156 `9919e88`；`DOC-005`（本次 docs-only 最终同步）随本 PR 合并。

## 1. 当前已实现且已验证

### 1.1 设计先行新路线（当前主线，`origin/main` 已合并）

| 能力 | 现状 | 证据 / 边界 |
| --- | --- | --- |
| 设计评审内核（AESTH-001） | 离线、确定性、可插拔评审内核：7 维度、5 套中文 profile（editorial / consulting / swiss / technical / executive）、版本化 JSON Schema v1、`HeuristicCritic` / `ReplayVisualCritic` / `CompositeCritic`、`review_deck` 原子写；红线一票否决、分歧/失败/低置信显式 `needs_human`；Heuristic 不判断纯视觉审美（缺 `visual_aesthetics` 时不给 `pass`，不伪造通过）；输入路径/凭据递归脱敏；未引入 pydantic（标准库 dataclass 契约） | PR #158（`d60b0ab`）、`src/pptforge/design/{models,critics,review,schema,profiles/**}.py`、`docs/design/design-review-core.md`、`tests/test_design_review_core.py` |
| 评审 CLI 与可编辑语义门（AESTH-002） | `pptforge review <deck.pptx>`：默认真实渲染逐页 PNG + contact sheet（缺 soffice/pdftoppm 显式失败）、`--profile`、`--critic heuristic|replay|vlm`、`--no-render`、`--report/--markdown/--json`、`--render-dir`、`--dpi`；可编辑语义门 `evaluate_editability`（原生对象比例、文本可编辑、notes、字体族/有效字号、SVG-only blip、外部关系）与 `--require-editable/--min-native-ratio/--require-notes/--native-mode`（失败强制 `verdict=fail`、rc=2）；VLM `VLMVisualCritic`（OpenAI-compatible、环境变量、超时/重试/响应上限/重定向拒绝/脱敏）已实现但**仅本地 mock 测试，未做真实 VLM 调用与校准**；原 YAML spec 评审委员会保持 0/1 兼容 | PR #159（`97ea527`）、`src/pptforge/design/{render,editability,vlm_critic,report}.py`、`src/pptforge/cli.py`、`docs/design/design-review-cli.md`、`tests/test_aesth002_render_review.py` |
| SlideForge 原生适配器（AESTH-003） | `NativeDeckBlueprint` → 原生可编辑 PPTX：`deck.pptx` + `editable_map.json` + `report.json`；受控 vendor MIT SlideForge `pptx_kit.py`（pinned commit，保留 `LICENSE`/`NOTICE`，未引入 AGPL 组件）；staging + 静态/OOXML/语义/`GatePolicy` 门禁 + 原子 no-replace 发布；清除全部 `<p:style>`、字体写 latin/ea/cs、zip 时间戳归一；图表显式 `skipped` + warning（不冒充已交付）；当前不读模板/不直接解析 HTML（经 AESTH-005a/b 桥接） | PR #157（`0b318e3`）、`src/pptforge/adapters/**`、`docs/design/native-adapter.md`、`tests/test_adapters_native.py` |
| 模板优先级与 3 套风格包（AESTH-004） | `resolve_design_source(...)` 严格按 **用户模板 > 用户显式风格 > 源稿品牌主题（仅继承主题/字体/母版/画布/Logo 元数据，旧版式不保留、布局重建） > 内置预设（确定性默认 `swiss`）**；3 套自有 MIT stylepack（editorial / swiss / technical）：9 槽 palette、WCAG 对比度校验、字阶/间距/网格 token、8 类语义版式槽位（禁止坐标键）、SLOP001–005 红线、review profile 映射与 provenance；模板/源稿只读、缺失/损坏/加密/超大显式错误，不静默换模板；**已接入 redesign 与 STYLE-002 tokens**；**当前 `user_template`/`source_theme` 只解析 provenance/limitations，未注入母版/版式/主题色/字体（AESTH-009 待做）** | PR #160（`c90735a7`）、`src/pptforge/design/{tokens,template,stylepacks/**}.py`、`docs/design/design-template-priority.md`、`tests/test_design_template_priority.py`；`redesign-pipeline.md` §3 |
| 原生保真与门禁校准（AESTH-006a/b） | 蓝图/适配器支持显式字体族、per-run 富文本（bold/italic/color/size/char spacing），覆盖标题/副标题/文本/形状/表格单元格/notes 并报告实测 `font_families`；`GatePolicy.allowed_font_families` 白名单与 `font_size_mode=projection|reading`（默认投影型；全稿 13pt 硬下限不因 reading 放宽）；`radius<=0` 输出真 `RECTANGLE`（不再 `roundRect adj=0`）；heuristic 假阳性校准（标题带、SLOP001 全宽网格线、SLOP002 数据条/页眉 chrome、深色满版页、架构图密度阈值、profile 字体/字号过滤）；默认行为与旧测试不变 | PR #163（`cbb5967`）、PR #165（`23594e1`）、`docs/design/native-adapter-fidelity.md`、`docs/design/native-fidelity-and-gates.md`、`tests/test_aesth006_adapter_fidelity.py`、`tests/test_aesth006_native_fidelity.py`。边界：heuristic 仍是确定性代理、profile 未做人工统计校准；本地 A/B/C 校准为 spike 证据；未在 PowerPoint 桌面端核验 |
| HTML→原生桥接（AESTH-005a/b） | `pptforge design html-to-pptx <snapshot.json|blueprint.json|deck.html> --out <dir|pptx> [--canvas standard|wide|WxH] [--title/--author] [--page-selector/--raster-selector/--raster-pages/--raster-scale/--extractor/--asset-root]`：离线 DOM snapshot/blueprint 与**实时 `.html/.htm` 提取**（系统已有 Playwright+Chrome 或外部提取器；无新增 Python 依赖）→ `NativeDeckBlueprint` → `SlideForgeNativeAdapter` → 可编辑语义门复验 → 原子发布；目录含 `deck.pptx`、`editable_map.json`、`report.json`、`blueprint.json`、`conversion_report.json`（可选 `assets/`）；实时提取默认 Chromium 进程沙箱、非本地网络阻断、栅格隔离清洗（仅允许显式局部 SVG/插画，拒绝整页位图 `full_page_raster_forbidden`）与资源上限，`report.security` 记录安全边界；工具缺失/不可用显式报 `html_extraction_not_available`；`standard` 13.333×7.5in 默认、`wide` 20×11.25in；**标准画布密集 1920×1080 稿仍受 13pt 下限相对放大影响，`wide` 为当前合格主交付画布** | PR #164（`dd97c94`）、PR #166（`8218b48`）、`src/pptforge/design/html_native.py`、`docs/design/html-native-bridge.md`、`tests/test_aesth005_html_native.py` |
| 通用 HTML 风格模板引擎（STYLE-002） | 严格语义大纲 `DeckOutline` → 3 风格 standalone 1920×1080 HTML（editorial / swiss / technical；无外链/脚本/字体二进制/时间戳；CSS token 来自 stylepacks；备注入 `data-notes`；支持 cover/agenda/section/content/key-points/cards/data/chart/table/timeline/roadmap/comparison/quote/summary 与 text/bullets/cards/kv/stat/table/comparison/chart/image/timeline/quote/callout 元素）；`outline_to_snapshot` 离线确定性产出 `dom_snapshot` 直接供 AESTH-005a/b 桥接；未知风格/非法 outline 显式报错；无新增依赖；**已由 AESTH-007a/007b 接入 redesign 主路径** | PR #167（`cd8b7c1`）、`src/pptforge/design/html_template.py`、`src/pptforge/design/html_templates/*.json`、`docs/design/style-002-html-template-engine.md`、`tests/test_style002_html_template.py` |
| 内容抽取与大纲映射（AESTH-007a） | `outline_from_pptx(path, asset_dir=None)` / `outline_from_document(path, title=None, author=None, max_items_per_page=5)`：只读旧 PPTX（`refine.extract.extract_deck` + python-pptx）或 md/txt/docx/pdf（`io.ingest`）→ 严格 `DeckOutline` + 脱敏 provenance/warnings/unsupported；源文本/数字/引用/notes 原样保留（标题/角色为确定性启发式）；装饰形状/组合/表格合并/图表类型/文档图片等显式记入 `unsupported` 分类，不静默丢失；报告不含绝对路径/源正文/源文件名；无 LLM/网络 | PR #169（`0352c4b`）、`src/pptforge/design/content_outline.py`、`docs/design/content-outline.md`、`tests/test_aesth007a_content_outline.py` |
| 端到端 redesign CLI（AESTH-007b） | `pptforge redesign <source> --out <dir> [--style editorial|swiss|technical] [--template PPTX] [--canvas standard|wide] [--preview] [--dpi N] [--profile editorial|consulting|swiss|technical|executive] [--report FILE] [--json]`：`.pptx/.md/.txt/.docx/.pdf` 只读 → 内容抽取 → design source 解析（用户模板 > 显式风格 > 源稿品牌 > 内置预设，默认渲染回退 `swiss`）→ STYLE-002 snapshot/HTML（默认离线，无浏览器/LLM/网络）→ 原生可编辑 PPTX → 评审/门禁 → 原子交付包；默认 `wide 20×11.25in`；固定交付 `deck.pptx`、`deck.html`、`outline.json`、`design-review.json`、`editable-map.json`、`conversion-report.json`、`report.json`（`--preview` 另含 `preview/slide-N.png`、`preview/contact-sheet.png`、根 `contact-sheet.png`）；失败 rc=2、stderr `错误：`、不产生/不覆盖已有交付、源文件只读；同一输入确定（PNG 字节依赖本机 LibreOffice/pdftoppm）。**硬门（阻断）**：adapter static/OOXML/semantic/policy + editability + `--preview` 渲染视觉门（未过即 rc=2，不交假成功）；**advisory（不阻断）**：离线 `design-review`（verdict 通常 `needs_human`，`blocking=false`，不伪报 pass，需人工复核 `design-review.json`）。`--template` 仅 provenance/limitations，不注入模板母版/主题（AESTH-009）；图片保留 STYLE-002 占位框、图表按原生柱/条重绘；超密要点页优先自适应版式，仍重叠时按 24/18/12/8 条上限均衡续页 | PR #170（`c002e4e`）、`src/pptforge/design/redesign.py`、`src/pptforge/design/html_template.py`、`src/pptforge/cli.py`、`docs/design/redesign-pipeline.md`、`tests/test_aesth007b_redesign_pipeline.py` |
| Redesign 质量标定与阻断式视觉门（AESTH-008） | 修复真实导出暴露的超密分页过度、稀疏页留白/墨迹不足与视觉门非阻断误导：swiss/editorial 密集要点自适应多栏、swiss 稀疏编号行、swiss section 标题多行拟合 + 实心章节号面板、单文本 statement 面板、原生换行/扩宽安全边距；**视觉门阈值/角色分档未放宽**（content 墨迹 ≥15% 且最大空白 ≤28%，cover 2%/72%、section 2%/70%、summary 2%/60%，深底满版页沿用豁免）；`--preview` 时 visual 为阻断硬门（`quality.visual.ok != true` → rc=2、无假产物/不覆盖已有交付），未用 `--preview` 时 `visual.status=not_run`；新增 `warnings_summary` 分类汇总（不逐条倾倒）；本地 `redesign-v2` 7 稿 rc=0、visual 0 issues、native/editable=1.0、notes 全页、review `needs_human`（详见 §1.3） | PR #171（`390cab3`）、`docs/design/redesign-pipeline.md`、`docs/design/redesign-quality-calibration.md`、`tests/test_aesth008_redesign_quality.py` |

### 1.2 保留的旧管线能力（非当前主线）

| 能力 | 现状 | 证据 / 边界 |
| --- | --- | --- |
| YAML→PPTX 生成与门禁 | `pptforge doctor` / `validate` / `build` / `verify` / `review` / `check-visual` 可用；`build` 确定性渲染，未知骨架/非法 spec 报错；11 个声明式骨架（`track`/`stat`/`topology`/`hero`/`split`/`table`/`chart`/`flow`/`matrix`/`cover`/`summary`） | `src/pptforge/cli.py`、`src/pptforge/models.py:20`、`src/pptforge/engine/skeletons.py`、`tests/test_smoke.py`、`tests/test_skeletons.py`、`tests/test_skeleton_grammar_rf024.py` |
| 静态门（ST001–ST006）与 OOXML 预检 | 字体名、投影级字号（下限 13pt）、越界、WCAG 对比度、文本溢出估算、文本框重叠；OOXML001–004/006–009 与轴 ID 修复；`verify` 集成预检 | `src/pptforge/gates/checks.py`、`src/pptforge/gates/ooxml.py`、`src/pptforge/engine/ooxml_fix.py`、`tests/test_gates.py`、`tests/test_ooxml.py` |
| 视觉门（VS001/VS002）与真实渲染 | 按页型分档阈值（内容页墨迹 ≥15% / 最大空白块 ≤28%，封面 2%/72%、分隔页 2%/70%、结论页 2%/60%）；深底满版页豁免留白判定；`verify` 串起静态/OOXML → soffice→PDF→pdftoppm → 视觉门 + 可选 SDK schema | `src/pptforge/gates/visual.py`、`src/pptforge/engine/verify.py`、`tests/test_visual.py`、`tests/test_verify.py`、`docs/verification.md`、`docs/design/render-verification.md` |
| Refine 保真/规范化/改写/质量验证（保留部分） | `pptforge refine diagnose / plan / transform / normalize / rewrite`；verbatim 保真重建、模板/母版/版式继承、交付包与 before/after、已确认 normalize 应用、opt-in 拆页、RF-019/020 保真、RF-025 字体别名、RF-022 `--verify-quality`（opt-in 交付级门禁）；`rewrite` 仍仅建议报告、未接自动应用 | `src/pptforge/refine/**`、`src/pptforge/cli.py`、`tests/test_refine_*.py`、`docs/design/refine-v1-architecture.md`、`docs/design/render-verification.md` |
| Refine 规则化 optimize（已暂停/被取代） | RF-021/023/026 的 `--strategy optimize`（含 `p:style` 保真、稀疏 cover/summary 重排、`--preserve-theme-shapes`）代码已合并，但用户否决旧规则化 optimize 路线（RF-027 PR #153 CLOSED），由设计先行新路线取代；**不再作为交付主线，不宣称 Golden A 通过**，旧 Golden A 冻结 | PR #126（`12fee16`）、PR #134（`bf8111c`）、PR #147（`6b32e62`）；历史记录见 `docs/design/product/golden-acceptance.md` §6/§9 |
| 文档素材生成旧管线（GEN-001..005） | `pptforge plan/generate --from`：md/txt/docx/pdf 摄取、离线 Replay/规则 fallback 大纲与证据/provenance、骨架出片、静态/OOXML/真实渲染视觉门、原子交付包 `deck.pptx` + `brief.json` + `evidence.json` + `report.json`、`--template` 模板/多画布；**保留为旧生成管线，非当前设计先行主线**（新路线文档输入走 `pptforge redesign`） | PR #129（`bd153ac`）、PR #145（`662d08d`）、PR #148（`e9f2abf`）、PR #151（`18ff949`）、PR #150（`3454acd`）、`docs/design/gen-00{2,3,4}-*.md`、`tests/test_document_ingest.py`、`tests/test_gen002_planning.py`、`tests/test_gen003_cli.py`、`tests/test_gen004_template_delivery.py` |
| GEN-005 live LLM 端点评测 | 已实际执行并落盘报告（`completed_with_failures`，诚实记录失败）：生产提示词 generate 0/4（Director 可选骨架含交付通路不支持骨架，页面构建前阻断）；诊断约束 prompt 2/4 全门禁通过（ai_ops 8 页、manufacturing 7 页）、2 个真实门禁失败；规则 fallback 4/4 通过；50 次 live 调用 0 transport/JSON 解析失败 | PR #150（`3454acd`）、[`docs/reviews/live-eval-2026-12-25.md`](reviews/live-eval-2026-12-25.md)、`examples/product/live_eval/**`、`tests/test_gen005_live_eval.py`。**不构成 Golden B 通过**，属旧管线证据，待新路线复验 |
| Golden 语料与验收入口 | `examples/product/` 已入库 SV-001/SV-002 语料：3 份通用合成丑稿 + 1 份脱敏等价合成丑稿（含 `p:style` AUTO_SHAPE）+ 4 份 md/txt/docx/pdf 素材与确定性生成脚本；仅语料/回归入口，不代表验收通过 | PR #131（`fed75d5`）、PR #143（`1b46bb5`）、`examples/product/**`、`tests/test_golden_fixtures.py` |
| 文档事实来源、WIP 审计与 RF-018 评估 | DOC-001 建立 `docs/status.md` 并校正 README；DOC-002 与 DOC-004 同步；DOC-005 本次将状态/交付计划/Golden/README 同步到 AESTH-007b/008 最终事实；WIP-001 本地 stale main 67 项 WIP 只读审计；RF-018 非 PPT 独立图片/导出设计评估（仅文档，非已实现能力） | PR #128（`0228741`）、PR #144（`bb5fb31`）、PR #168（`63e37e7`）、DOC-005（本 PR）、PR #133（`902297b`）、PR #146（`11bb1b9`）、`docs/design/product/wip-audit.md`、`docs/design/image-formats.md` |
| CI 与 C0（#156 已完成） | C0 PR #156（`9919e88`）已合并：base-ref 测试依赖修复、`render-preview` 安装 `fonts-noto-cjk` 并显式校验中文字体、`quality` 接入固定版本 `ooxml-validate@0.0.6` Open XML Schema 校验（不可用失败闭合）、最小权限；当前 main 仍为 #142 临时 inline workflows（上游 collector 401 issue #1297）；#149 draft（迁移最新 change-harness templates）仍 open 未合并 | PR #156（`9919e88`）、`.github/workflows/ci.yml`、`.github/workflows/base-ref-reusable.yml`；历史 #127 → #140 → #142 |

### 1.3 本地 spike 与 redesign-v2 技术证据（未入库私有稿，仅记指标；不计入 main 能力）

| 项目 | 本地证据（脱敏指标） | 结论 / 边界 |
| --- | --- | --- |
| OSS-001 PPT Master | 本地开源调研/对比 spike；未引入代码或依赖 | 最终仅作参考/受控借鉴（`docs/design/research/oss-landscape.md` 记调研边界） |
| OSS-002 HTML 设计方向 | 3 风格 × 14 页 HTML 参考稿（本地产物未入库） | 支撑 editorial / swiss / technical 三方向与 STYLE-002 模板引擎；不把参考稿当已交付产物 |
| OSS-003 SlideForge 原生适配器 | P0 推荐方案为 SlideForge 原生 OOXML 构造底座 | 已按 AESTH-003 落地（受控 vendor 单文件 MIT `pptx_kit.py`） |
| NATIVE-001 / INTEG-001 / INTEG-002（native v1→v2→v3） | 在真实私有稿（未入库、不记录原文/路径）上做本地集成：v3 在 `wide 20×11.25in` 上 B 672/672、C 869/870、A 615/615 约 100% 原生；真实字体/italic/字距/notes 14/14/design_gate 已通；B/C 校准 review 100、A 93.6（P13 墨迹边界）；v1 记录 B 669/669、C 1317/1318 与 heuristic 64.0/45.2 fail；v2 引入 AESTH-006 真实字体/富文本/门禁校准并扩展到 A/B/C；v3 残余混排折行/路线页布局已在 AESTH-005b #166 修复并合并 | **仅本地 spike 证据**：标准 13.333×7.5in 密集页仍有字号/溢出问题，wide 仅当前合格主交付画布；PowerPoint 桌面端未核；尚无人工盲评签收；视觉 VLM 仅 mock 未真实校准；当前 redesign 默认主路径为离线 snapshot（不依赖浏览器） |
| redesign-v2 端到端复验（AESTH-007b/008，本地 `redesign-v2` 目录，未入库） | 干净 venv + `pptforge redesign <src> --style ... --out <dir> --preview`，7 稿（真实私有稿 × swiss/editorial/technical + `examples/product/source_docs/` md/txt/docx/pdf × swiss）：全部 rc=0、`status=passed`、`quality.ok=true`、`blocking_gates` 含 adapter static/OOXML/semantic/policy + editability + **visual**、**visual 0 issues**、**native_ratio=1.0**、**editable_text_ratio=1.0**、notes 全页、字体 Microsoft YaHei、`min_font_pt` 17.94–21.0；私有稿 3 风格各 14 页（v1 swiss 31 页 → v2 14 页，`adapted=false`），源文档按 report 为 md 14 / txt 15 / docx 11 / pdf 13 页；`design-review` 全部 `verdict=needs_human`（私有 3 风格 100.0；文档 94.6–98.2，残余 `HIER003` advisory）；私有 warning 193–194（未映射源装饰形状 189 = `decoration_not_preserved` 109 + `unsupported_shape` 80，另转换 4–5），文档 3（转换提示） | **技术闭环通过（仅本地证据）**：一条命令产出原生 PPTX + HTML/outline/design-review/editable-map/report + preview/contact sheet，全部硬门通过；**不等于正式 Golden A/B**：人工盲评 0 份、无 VLM 真实校准、无 PowerPoint 桌面端核验；`--template` 仅 provenance/limitations 未注入模板（AESTH-009）；私有 189 个装饰形状为显式 unsupported（不宣称已还原原装饰/母版外观）；标准画布密集页限制仍在；页数以各 `report.json` 为准 |

## 2. 未实现 / 未验证 / 已知缺口

| 项 | 事实 | 影响 / 关联 |
| --- | --- | --- |
| **AESTH-009 模板/源品牌注入（pending/new）** | `--template` / 源稿品牌目前仅解析 provenance、优先级与 limitations；STYLE-002 只接受内置三风格 tokens，**不注入用户模板/源稿的母版、版式、主题色、字体**，`report`/`design-review` 明确声明未套用外观；AESTH-009 待做真正 tokens/品牌注入与真实模板 smoke | 模板/品牌真实交付与“模板优先”外观一致性未完成；合并前不得声称已套用用户模板母版/主题；见 `redesign-pipeline.md` §3/§7 |
| **真实 VLM 视觉评审与校准** | `pptforge review --critic vlm` adapter 已实现但仅本地 mock 测试；无真实 VLM 服务评审记录、无人工评分统计校准；5 套 profile 权重/阈值仍为工程先验（`offline_heuristic_v1_uncalibrated`）；Heuristic 不判断纯审美、默认不产生 `pass`，redesign 中设计评审为 advisory（`blocking=false`，verdict 通常 `needs_human`） | 视觉评审/校准未完成；不得把 heuristic 分数或 mock VLM 当正式审美验收；需真实 VLM 与人工盲评对齐校准 |
| **人工盲评与 Golden A/B 正式验收** | 新路线技术证据已具备（redesign-v2 7 稿全部 rc=0/visual 0 issues/native=1/edit=1/notes 全页/needs_human），但**人工盲评 0 份**（目标 ≥4/5“可直接交付或小改”）；无人工签收；正式 Golden A/B **尚未通过**；旧规则化 optimize Golden A 已冻结（RF-027 #153 CLOSED）；旧文档生成管线 Golden B 仅有 GEN-005 证据，待新路线复验 | 见 [`golden-acceptance.md`](design/product/golden-acceptance.md) §3（含可执行人工盲评步骤）；不得宣称可直接交付或已通过 Golden |
| **标准 13.333×7.5in 画布与默认 profile** | `redesign` 默认 `wide 20×11.25in`（当前唯一合格主交付画布）；`--canvas standard` 13.333×7.5in 可用，但密集 1920×1080 稿仍受 13pt 下限相对放大影响，存在字号提升导致的折行/拥挤/溢出限制；评审 profile 当前按 design source/stylepack 映射（`--profile` 可覆盖），最终默认 profile 与阈值统计校准未定稿 | 新路线正式交付前需收敛标准画布适配与默认 profile 口径 |
| **PowerPoint 桌面端核验** | 仅在本地 LibreOffice + Pillow 渲染/回看；Microsoft PowerPoint 桌面端字体度量、圆角/透明度/字距/notes 呈现未验证；Windows/WPS 未核 | 交付前必须补 PowerPoint 核验并记录环境/字体 |
| **外部用户验收 / 分发** | 无外部用户样例验收（目标 ≥3–5 个外部样例达到“可直接交付/小改”）、无 PyPI/对外分发/文档站点发布 | 外部验收与分发待完成 |
| **上游 CI collector / #149 draft** | 当前 main 仍为 #142 临时 inline workflows（上游 collector 401 issue #1297）；#149 draft（迁移最新 change-harness templates）仍 open 未合并；C0 #156 已完成字体/schema 接入 | 待上游 issue #1297 修复后推进 #149；不阻塞本路线单测/门禁 |
| **Redesign 已知产品边界** | 图片元素保留 STYLE-002 占位框 + 相对路径文本，不导出/内嵌源图片二进制；图表按 STYLE-002 原生柱/条重绘（数据保留、原图表类型不保留）；源稿非文本装饰形状可能记为 unsupported（私有稿 189 条分类记录）；离线 Heuristic 不替代人工/VLM 审美确认；超密要点页仅在仍重叠时均衡续页（页数/续页结果以 report 为准）；`deck.html` 为静态独立审阅产物，默认不跑 live HTML/浏览器提取 | 保留诚实边界；不得把结构化成功等同视觉审美通过；后续按 AESTH-009/人评/VLM/标准画布队列收敛 |
| 旧管线遗留缺口（非当前主线） | 旧 `plan/generate` live 生产提示词 generate 0/4（骨架契约不一致、table 无表格晚失败、长标题 cover 溢出、稀疏页视觉边界）；`refine rewrite` 仅建议报告；主 CLI 无 `inspect` / `mcp`；旧 `refine` 复杂对象/拆页版面均衡仍有限制 | 保留追溯；不作为新路线前置，除非新路线复用相关模块 |
| 旧规则化 optimize（已暂停/被取代） | 默认 `refine` 策略仍 `preserve`；旧 `--strategy optimize`（RF-021/023/026）代码保留但不再作为交付主线；旧 Golden A 冻结 | 不再以旧 optimize 结果宣称优化能力成功；新路线取代 |

补充验证边界：

- `pptforge build` 只负责渲染（含轴 ID 修复）；静态门与 OOXML 包预检在 `pptforge verify` / `bridge` / `redesign` 闭环中执行，或按 `docs/verification.md` 单独调用；完整交付仍以硬门 + 真实渲染逐个 PNG 回看为准。
- `pptforge verify <spec> -o <out.pptx> [--report <json>]`：`--report` 写出含 `ok/static_issues/visual_issues/pages[]/schema_status/schema_issues/notes` 的 JSON 验证报告（见 `src/pptforge/cli.py` 的 `--report` 选项与 `engine/verify.py` 的 `VerifyResult.summary`）；`--schema` 在校验器可用时运行 Open XML SDK，`--require-schema` 不可用时返回 2。
- Open XML SDK schema 校验需要外部校验器（`ooxml-validate` / `OOXMLValidatorCLI` / `PPTFORGE_OOXML_VALIDATOR`）；不可用时 `verify --schema` 显式记 `unavailable`，`--require-schema` 退出码 2，不冒充通过。CI 已由 C0 #156（`9919e88`）接入 `ooxml-validate@0.0.6` 与 `fonts-noto-cjk`。
- 设计评审 `pptforge review <deck.pptx>` 的退出码：`pass=0`，`fail` / `needs_human` / 执行错误均为 2；`--no-render` 跳过渲染，`--critic vlm` 是唯一会发起网络请求的路径且需显式 `PPTFORGE_VISION_*` 环境变量。
- `pptforge redesign` 退出码：成功（`quality.ok=true` 且 `status=passed`；`--preview` 时 `visual.ok=true`）为 0；参数/输入/模板/门禁/渲染/提交失败为 2（stderr `错误：`，stdout 为空，不产生/不覆盖交付）；`design-review` 的 `needs_human`/`fail` 为 advisory，不单独阻断（硬门失败仍阻断）。

## 3. Golden 验收定义（新路线；历史旧路线冻结）

“可直接面向用户交付”的硬定义见 [`docs/design/product/README.md`](design/product/README.md)：内容保真、原生可编辑、结构硬门 critical=0、真实渲染视觉门通过并逐页回看、交付包完整且失败路径不产假成功、可复现；视觉审美最终保留人工确认。

- **旧规则化 optimize / 旧文档生成（已暂停/冻结）**：旧 Golden A（3 份真实丑稿 → `refine --strategy optimize`）已被用户否决（RF-027 #153 CLOSED），旧结果不通过且冻结；旧 Golden B 的 GEN-001..004/GEN-005 证据保留为老管线记录，待新路线复验。历史命令与基线见 [`golden-acceptance.md`](design/product/golden-acceptance.md) §6/§7/§9。
- **设计先行新路线（当前验收协议，尚未通过）**：输入为真实私有稿（未入库）/ 3 份 SV 丑稿 / 4 份源文档；一条命令 `pptforge redesign <source> --out <dir> [--style ...] [--preview]` 产出原生 PPTX + 交付包，静态/OOXML/语义/可编辑/视觉门全过、原生比例 ≥0.9、文本可编辑、盲评 ≥4/5“可直接交付或小改”，并记录失败用例。**当前技术证据**：本地 `redesign-v2` 7 稿全部 rc=0、visual 0 issues、native/edit=1.0、notes 全页、heuristic `needs_human`（§1.3）；**但人工盲评 0 份**，AESTH-009 模板注入、标准 13.333in 画布、默认 profile、PowerPoint 核验、真实 VLM 校准均待完成，因此**正式 Golden A/B 尚未通过**。验收协议、人工盲评可执行步骤与签收表见 [`golden-acceptance.md`](design/product/golden-acceptance.md) §1–§3/§8。

## 4. 下一步队列

当前主线：**AESTH-009 模板/源品牌 tokens 注入（pending/new，合并前 `--template` 仅 provenance/limitations）→ 人工盲评/Golden A/B（当前 0 → 目标 ≥4/5“可直接交付或小改”，按 `golden-acceptance.md` §3.5 执行；含 A/B/C 三风格与 4 份源文档样例）→ 真实 VLM 视觉评审/校准、PowerPoint 桌面端核验、标准 13.333in 画布/默认 profile 收敛 → 分发与外部用户验收 → 上游 #149 draft 待 collector 401（issue #1297）修复后推进**。

已合并基线（`origin/main` `390cab3`）：GEN-001..005、RF-018/023/024/026、AESTH-001/002/003/004/005a/005b/006a/006b/007a/007b/008、STYLE-002、C0 #156、DOC-001/002/004、WIP-001、SV-001/002、RF-019/020/021/022/025；旧规则化 optimize（RF-021/023/026）已暂停/被设计先行取代；RF-027 #153 与 DOC-003 #155 已 CLOSED。

- **AESTH-009（pending/new）**：用户模板/源品牌 tokens 注入 STYLE-002/redesign/native（母版/版式/主题色/字体），补优先级/测试/docs 与真实模板 smoke；合并前不宣称 `--template` 已套用外观。
- **人工盲评 / Golden A/B（pending，0 份）**：按 `golden-acceptance.md` §3.5 打开本地 `redesign-v2` 的 contact sheet / `deck.pptx` 盲评 A/B/C 三风格与文档样例，记录“可直接交付/需小改/不可用”与失败原因；目标 ≥4/5；失败用例入档；正式 Golden A/B 仍未通过。
- **真实 VLM 校准（pending）**：用真实 VLM（非 mock）对渲染页评审并与人工盲评统计一致率/红线漏检；profile 阈值与版本记录校准；未校准前不把 VLM 作为正式门。
- **标准画布 / 默认 profile / PowerPoint 核验（pending）**：标准 13.333×7.5in 密集页适配与复验；默认 profile 定稿；PowerPoint 桌面端字体度量/圆角/透明度/字距/notes 检查并记录环境。
- **docs / 分发 / 外部用户（pending）**：外部用户验收（目标 ≥3–5 样例）、分发与文档站点；#149 draft 待上游 collector 401（issue #1297）修复后推进（当前 main 为临时 inline workflows，C0 #156 已完成字体/schema 接入）。
- 旧 `refine --strategy optimize` / 旧 `plan/generate` 不作为下一步主线；保留兼容运行与历史文档，不据此宣称 Golden 通过。

## 5. 相关文档

- 设计评审内核：[`docs/design/design-review-core.md`](design/design-review-core.md)
- 设计评审 CLI 与 VLM/可编辑语义门：[`docs/design/design-review-cli.md`](design/design-review-cli.md)
- SlideForge 原生适配器：[`docs/design/native-adapter.md`](design/native-adapter.md)、[`docs/design/native-adapter-fidelity.md`](design/native-adapter-fidelity.md)
- 原生保真与门禁校准：[`docs/design/native-fidelity-and-gates.md`](design/native-fidelity-and-gates.md)
- 风格模板优先级与风格包：[`docs/design/design-template-priority.md`](design/design-template-priority.md)
- HTML→原生桥接（含 005b 实时提取/安全隔离）：[`docs/design/html-native-bridge.md`](design/html-native-bridge.md)
- 通用 HTML 模板引擎：[`docs/design/style-002-html-template-engine.md`](design/style-002-html-template-engine.md)
- 内容抽取与大纲映射（AESTH-007a）：[`docs/design/content-outline.md`](design/content-outline.md)
- 端到端 redesign CLI（AESTH-007b）：[`docs/design/redesign-pipeline.md`](design/redesign-pipeline.md)
- Redesign 质量标定与阻断式视觉门（AESTH-008）：[`docs/design/redesign-quality-calibration.md`](design/redesign-quality-calibration.md)
- Golden 验收与语料：[`docs/design/product/golden-acceptance.md`](design/product/golden-acceptance.md)
- 交付计划与任务：[`docs/design/product/delivery-plan.md`](design/product/delivery-plan.md)
- 本地 stale main WIP 审计：[`docs/design/product/wip-audit.md`](design/product/wip-audit.md)
- GEN-005 live 端点评测报告：[`docs/reviews/live-eval-2026-12-25.md`](reviews/live-eval-2026-12-25.md)
- 验证方案 / OOXML schema / 真实渲染 / Refine E2E：[`docs/verification.md`](verification.md)、[`docs/ooxml-schema-validation.md`](ooxml-schema-validation.md)、[`docs/design/render-verification.md`](design/render-verification.md)、[`docs/design/refine-e2e-verification.md`](design/refine-e2e-verification.md)
- 产品需求 / 方案 / 交付计划：[`docs/design/product/README.md`](design/product/README.md)
