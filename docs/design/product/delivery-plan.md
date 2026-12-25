# PPTForge 交付计划与任务拆分（Backlog / 验收矩阵）

状态：v1.3（2026-12-25，DOC-003 状态同步，基线 `origin/main` `3454acd`：GEN-001 #129 `bd153ac`、GEN-002 #145 `662d08d`、GEN-003 #148 `e9f2abf`、GEN-004 #151 `18ff949`、GEN-005 #150 `3454acd`、RF-018 #146 `11bb1b9`、RF-023 #134 `bf8111c`、RF-024 #138 `bd9c1a1`、RF-026 #147 `6b32e62`、RF-019/020/021/022/025、DOC-001/DOC-002、WIP-001、SV-001/SV-002 done；RF-027 in_progress/pending；C0-BATCH blocked_root（PR #149 draft C0 未合并）；#1297 旧 inline workflows 仍临时生效；Golden A 尚未通过（4 份 SV 丑稿仍被质量门阻断，待 RF-027 + 人评）；Golden B 技术门通过（4 份素材 rc=0 全门禁 passed、Reviewer critical=0）但人评未签，正式验收尚未通过）
规则：每个卡片 = 一个 change-harness PR（单一主题）；必须有自动化测试/真实渲染证据；范围不触 C0（root/**、.github/**、scripts/**、pyproject.toml 依赖）除非走 root 审批；默认不新增依赖。

## 1. 里程碑与退出标准

| 里程碑 | 目标 | 退出标准 |
| --- | --- | --- |
| **M0 止血（0–2 天）** | Refine 保真不丢装饰图；需求/方案/计划入库；文档不夸大；C0 batch 待审批 | RF-019 合并并重跑 `docs/design/render-verification.md` §2/§3 视觉门通过（done，PR #124）；本目录 4 份文档合并（done，PR #123）；`docs/status.md` 真实性收口（done，DOC-001 PR #128 `0228741`）；WIP-001 只读审计（done，PR #133 `902297b`）；C0-BATCH 仍 blocked_root |
| **M1 双场景可用（≈1 周）** | 场景 A：保真 + 优化重设计 + 交付级验证；场景 B：文档摄取 + 离线生成全链路 | `sample.pptx`/手工坏稿 Refine 优化输出过全部硬门+回看；md/txt/docx/pdf 样例 → `generate` 产出交付包过门禁+回看；CLI 端到端测试全绿。现状：场景 B 规则 fallback 链路已通（GEN-001..004 done；4 份素材技术门通过，人评待签）；场景 A 待 RF-027 后 4 份丑稿过门禁与回看 |
| **M2 交付成熟（≈1 个月）** | 真实语料回归、live LLM 评测、模板/主题选择、示例画廊与 PyPI/文档 | 真实语料 ≥ 90% 一次过硬门；live 评测记录入 `docs/reviews/`（GEN-005 已执行，见报告中的诚实失败与 F1–F9）；examples/画廊/README/status 一致；外部 3–5 个样例验收（含人评签收） |
| **M3 差异化头部候选（≈3 个月）** | 图示语法扩展（流程/架构/矩阵/时间线/数据图）、模板资产、MCP/Agent 接入、benchmark 与社区闭环 | 可发布 v1 候选；跨渲染器/字体保真报告；社区反馈→卡片闭环 |

## 2. 卡片清单（按优先级；每 tick 取一项闭环）

### 场景 A：Refine 现有 PPT 优化

| 卡片 | 优先级 | 状态 | 依赖 | 范围（路径） | 内容与验收 |
| --- | --- | --- | --- | --- | --- |
| **RF-019** Refine 保留 AUTO_SHAPE/连接线 | P0 | done（PR #124） | 无 | `src/pptforge/refine/**` + `tests/**` | IR/extract/plan/transform 原生重建 autoshape（几何/填充/线条/旋转/名称/文本），纯装饰不丢；`sample.pptx` preserved ≥99%；真实渲染 `deliver_verbatim` 视觉门通过；重跑 `docs/design/render-verification.md` §2/§3 记录 |
| **RF-020** Refine 保真补全（主题/表格/图表/媒体/备注） | P0 | done（PR #125） | RF-019 | `src/pptforge/refine/**` + `tests/**` | 表格/图表样式与数据、母版/主题继承、图片裁切、组合/嵌套、备注迁移回归；真实稿保真报告；unsupported 显式 |
| **RF-021** Refine 优化策略（redesign/optimize） | P0 | done（PR #126） | RF-019,RF-020 | `src/pptforge/refine/**` + `tests/**` +（如需 CLI 选项）`src/pptforge/cli.py` | `plan --strategy optimize|preserve`：初始覆盖文本 content 页 → `track` 骨架重排；数字/引用/术语保护；复杂页显式回退；report 记录理由与变更；后续由 RF-023/RF-026 扩展非文本卡片/稀疏页 |
| **RF-022** Refine 交付级验证与报告 | P0 | done（PR #130，`7a9589e`） | RF-019 | `src/pptforge/refine/**` + `src/pptforge/cli.py` + `tests/**` | transform 交付前跑静态/OOXML/渲染/视觉门，结果入 `report.json.quality`；硬门失败阻断且不产出假成功；渲染不可用显式标注；CLI 退出码明确（opt-in `--verify-quality`，默认不启用保持旧行为） |
| **RF-023** p:style 主题形状保真 + 卡片/多栏 optimize（+ 默认策略迁移评估） | P0 | done（PR #134，`bf8111c`） | RF-021,RF-022 | `src/pptforge/refine/**` + `src/pptforge/cli.py` + `tests/**` + `docs/**` | 已实现：`--preserve-theme-shapes` opt-in 原生重建 `p:style` AUTO_SHAPE；`--strategy optimize --preserve-theme-shapes` 的 `preserve-layout` 覆盖卡片/多栏/封面/结论页并统一字体字号间距对比度，无法安全容纳显式 `OPT-001` 回退；默认 `preserve`/`False` 与旧断言不变；14 页私有稿本地验证视觉门 14/14（不入库）；证据 `render-verification.md` §9。未覆盖的原生表格/图表/图片等非文本内容页转 RF-027 |
| **RF-026** 稀疏 cover/summary optimize | P0 | done（PR #147，`6b32e62`） | RF-023 | `src/pptforge/engine/skeletons.py`、`src/pptforge/gates/background.py`、`src/pptforge/refine/**` + `tests/**` + `docs/**` | 已实现：`--strategy optimize --preserve-theme-shapes` 下确定性稀疏 `cover`/`summary` 骨架、背景三态判定、文本页重排/显式 `OPT-001` 回退；不改视觉门阈值；设计/边界见 `docs/design/rf-026-sparse-pages.md`；`theme_card_audit_ugly.pptx` 4/4 视觉门通过但整稿仍被其他页质量门阻断 |
| **RF-027** 原生表格/图表/图片内容页 optimize（Golden A 非文本阻断项） | P0 | in_progress/pending（未合并） | RF-023,RF-026 | `src/pptforge/refine/**`、`src/pptforge/engine/skeletons.py` 等 + `tests/**` + `docs/**` | 目标：对表格/图表/图片等原生内容页做确定性 optimize，保留原生可编辑、数据与受保护字段不丢，无法安全映射显式 fallback；在 `3454acd` 上 4 份 SV 丑稿在 `--strategy optimize --preserve-theme-shapes --verify-quality` 下仍 rc=2（视觉门 P4–P6 空页/留白失败；`theme_card_audit_ugly` 静态门 P3 字体/字号失败）；合并后需 4 份丑稿硬门通过 + 逐页回看 + 人评签收；设计文档仅存在于在途分支，未合并前不计入 main 现状 |

### 场景 B：文档素材生成 PPT

| 卡片 | 优先级 | 状态 | 依赖 | 范围（路径） | 内容与验收 |
| --- | --- | --- | --- | --- | --- |
| **GEN-001** 文档素材摄取 | P0 | done（PR #129，`bd153ac`） | 无 | `src/pptforge/io/**` + `src/pptforge/connectors/**` + `tests/**` + `examples/product/` | `ingest_document(path)` → `DocumentContent`：md/txt/docx（zip+xml）/pdf（pdftotext）；章节/段落/表格/图片/来源定位；损坏/空/超大显式报错；sanitize；单元+fixture 测试；4 份 Golden B 素材解析验证 |
| **GEN-002** 素材大纲/证据规划（离线 Replay + 规则 fallback） | P0 | done（PR #145，`662d08d`） | GEN-001 | `src/pptforge/roles/**` + `tests/**` + `docs/design/gen-002-planning-provenance.md` | `DeckBrief` 从 `DocumentContent` 生成（Director schema 扩展来源引用）；Researcher 产出 claim/evidence + `ProvenanceMap`；无 LLM 规则 fallback；数字/引用/术语保护与 gap 标记；Replay 与错误路径回归；设计边界见 `gen-002-planning-provenance.md` |
| **GEN-003** `plan`/`generate --from` CLI + 端到端出片 | P0 | done（PR #148，`e9f2abf`） | GEN-002 | `src/pptforge/cli.py`、`src/pptforge/generate/**` + `tests/**` + `docs/design/gen-003-cli-delivery.md` | 主 CLI `plan --from` / `generate --from`；交付包 `deck.pptx`/`brief.json`/`evidence.json`/`report.json`（可选 `preview/`）；Reviewer + 静态/OOXML/真实渲染视觉门串联；原子提交/回滚；错误路径 rc=2 无假产物；CLI 端到端测试 |
| **GEN-004** 模板/品牌与交付验证 | P1 | done（PR #151，`18ff949`） | GEN-003 | `src/pptforge/generate/template.py`、`src/pptforge/engine/**`、`src/pptforge/cli.py` + `tests/**` + `docs/design/gen-004-template-delivery.md` | `generate --template <pptx>` 只读模板；主题色/字体策略/画布/母版版式优先级；安全继承或显式回退并写 `report.json.template`；4:3/16:10/16:9/自定义 12×7 多画布；模板不安全/损坏 rc=2；旧无模板行为兼容 |
| **GEN-005** live LLM 端点评测与真实语料 | P1 | done（PR #150，`3454acd`；评测已执行并入库，结果诚实失败） | GEN-003（评测基线 `e9f2abf`，合并后离线回归，未重跑 live） | `tests/**`、`docs/reviews/**`、`examples/product/live_eval/**` | 已完成：`run_live_eval.py` + `docs/reviews/live-eval-2026-12-25.md` + `docs/reviews/live-eval-README.md`。生产提示词 plan 4/4 schema 合法、generate **0/4 rc=2**（Director 骨架与交付通路不一致、table 缺表数据等）；诊断约束骨架 prompt 2/4 rc=0、1 份视觉门 28.3% 边界失败、1 份 cover 标题静态溢出；规则 fallback 对照 4/4 rc=0；50 次 live 调用 0 transport/0 JSON 解析失败；凭据缺失 `blocked_external` rc=3；F1–F9 记录未修复。**不把 live 结果写成生成通过** |

### 跨场景 / 工程

| 卡片 | 优先级 | 状态 | 依赖 | 范围（路径） | 内容与验收 |
| --- | --- | --- | --- | --- | --- |
| **DOC-001** docs/status + README 真实性收口（RF-016） | P0 | done（PR #128，`0228741`） | 无 | `README.md` + `docs/**` + `tests/**` | 新建 `docs/status.md`（真实已验证/未验证/边界/下一步）；删除/修正 README 对 `plan/generate/inspect/mcp` 等未实现能力的超前声明；产品文档索引 |
| **DOC-002** 状态同步到 `1b46bb5` | P0 | done（PR #144，`bb5fb31`） | DOC-001 | `docs/status.md`、`docs/design/product/**`、`README.md` | 同步 SV-002/DOC-001 后的能力事实与开放 PR 状态；DOC-003 继续同步到 `3454acd` |
| **WIP-001** 本地 stale main WIP 只读审计 | P1 | done（PR #133，`902297b`） | 无 | 只读；不修改本地 WIP | 审计 67 项 WIP（含 `cmd_plan/cmd_generate/cmd_inspect/cmd_mcp`、`io/inspect.py`、`connectors/mcp.py`、`io/edit.py`、roles/engine 改动），输出可移植清单与新卡；**不丢不改不 commit WIP** |
| **SV-001** Golden A/B 验收语料与入口 | P0 | done（PR #131，`fed75d5`） | 无 | `examples/product/**` + `docs/design/product/golden-acceptance.md` + `tests/**` | 入库 3 份通用合成丑稿 + 4 份 md/txt/docx/pdf 素材与确定性生成脚本/语料回归测试；**仅语料与验收入口，不代表 Golden A/B 通过** |
| **SV-002** 脱敏真实案例等价合成丑稿 | P0 | done（PR #143，`1b46bb5`） | SV-001 | `examples/product/**` + `docs/design/product/golden-acceptance.md` + `tests/**` | 新增 `theme_card_audit_ugly.pptx`（4 页；含 22 个带 `p:style` 的 AUTO_SHAPE 等）补齐 Golden A 语料与回归测试；不改变验收结论 |
| **RF-024** flow/matrix 骨架视觉语法 | P1 | done（PR #138，`bd9c1a1`） | 无 | `src/pptforge/engine/skeletons.py`、`src/pptforge/models.py` + `tests/**` + `docs/design/skeleton-grammar-rf024.md` | 新增确定性 `flow`（3–5 步）与 `matrix`（4–6 条 2 列）骨架、容量/未知骨架报错契约；注册表/`models.SKELETONS`/测试同步；视觉语法契约见 `docs/design/skeleton-grammar-rf024.md` |
| **RF-025** 字体别名与诊断一致 | P0 | done（PR #132，`418e962`） | 无 | `src/pptforge/gates/checks.py` + `src/pptforge/refine/diagnose.py` + `src/pptforge/theme.py` + `tests/**` | ST001 接受 `Microsoft YaHei UI` / `微软雅黑`（忽略大小写并折叠空白）别名，`Arial`/`Consolas` 仍报错；Refine diagnose 共用判定 |
| **C0-BATCH** CI fonts-noto-cjk + OOXML schema + workflow 修复 | P0 | blocked_root（PR #121 已合并；workflow #127 → #140 415 修复 → #142 上游 collector 401 issue #1297 临时回旧 inline；#149 draft C0 未合并；fonts/schema 待 root 授权） | 用户 root approval | `.github/**` 等 C0 | CI `close-ticket` 按当前分支限定已合并（PR #121）；PR #140（`4020a89`）固定 change-harness ref 修复 415 artifact download；PR #142（`9851dcc`）因上游 collector 401 临时恢复旧 inline workflows；PR #149 为 draft 迁移最新 change-harness templates，未合并不当作已合并；CI 当前只装 `libreoffice-impress poppler-utils`（`render-preview` 非阻断）、未安装 fonts-noto-cjk、未接线 Open XML SDK schema 校验步骤；字体与 schema 两项待 root 授权核实后写实并在 `docs/status.md` 同步。验收：CI 干净环境字体/schema 检查生效且不冒充通过 |
| **RF-018** 非 PPT 独立图片格式能力设计 | P2 | done（PR #146，`11bb1b9`；仅设计评估，未实现） | 无 | `docs/design/image-formats.md` | 评估独立图片→页面/骨架、PPT→PNG/PDF 导出、图表截图反向重建、格式矩阵与依赖；后续实现另开卡片，不计入当前能力 |

### 设计文档清单与缺口（DOC-003）

仅列 `origin/main` 当前已存在的设计/评测文档；在途分支中的文档不计入现有资产。

| 卡片/主题 | 现有文档（main 已存在） | 缺口 / 后续动作 |
| --- | --- | --- |
| **GEN-001** 摄取设计 | 概要：[`solution-design.md`](solution-design.md) §3.1「摄取层（GEN-001）」；实现与回归：`src/pptforge/io/**`、`tests/test_document_ingest.py` | 独立摄取设计文档 **todo**：main 无 `docs/design/gen-001-*.md`；解析边界、错误码、安全上限与 `DocumentContent` schema 后续可补 |
| **GEN-002** 规划 schema / Provenance | [`gen-002-planning-provenance.md`](../gen-002-planning-provenance.md) | 已覆盖规则 fallback、来源定位、受保护字段、gap 与 Replay 契约；live 缺陷（骨架契约/校验 F1/F2/F5/F7）见 GEN-005 报告，后续修正设计 |
| **GEN-003** CLI / 交付包设计 | [`gen-003-cli-delivery.md`](../gen-003-cli-delivery.md) | 已覆盖 CLI/交付包 schema、原子提交/回滚、错误路径、确定性；`inspect`/`mcp` 与 chart 页规划仍不在范围 |
| **GEN-004** 模板/多画布设计 | [`gen-004-template-delivery.md`](../gen-004-template-delivery.md) | 已覆盖模板优先级/安全校验/回退、theme token、多画布与边界；模板占位符几何绑定与 section 自动插入仍为显式边界 |
| **GEN-005** live 评测 | [`docs/reviews/live-eval-2026-12-25.md`](../../reviews/live-eval-2026-12-25.md)、[`docs/reviews/live-eval-README.md`](../../reviews/live-eval-README.md) | 生产提示词 generate 0/4、F1–F9 已记录未修复；后续卡收敛骨架/校验/内容密度/可观测性 |
| **RF-023** `p:style` 保真 + optimize 设计 | 验收与证据：[`../render-verification.md`](../render-verification.md) §9；概要：[`solution-design.md`](solution-design.md) §2.2/§2.3 | 默认策略迁移方案已记录“未获产品确认前不改默认”；独立 RF-023 文档可由 §9 承担，无需另开 |
| **RF-026** 稀疏页优化 | [`../rf-026-sparse-pages.md`](../rf-026-sparse-pages.md) | 已覆盖稀疏 cover/summary 骨架、背景三态与边界；非文本内容页转 RF-027 |
| **RF-024** flow/matrix 语法 | [`../skeleton-grammar-rf024.md`](../skeleton-grammar-rf024.md) | 已覆盖容量/报错契约与视觉语法 |
| **RF-018** 图片格式评估 | [`../image-formats.md`](../image-formats.md) | 仅设计评估；实现卡待排期 |
| **RF-027** Golden A 非文本优化 | 无 main 文档（设计文档仅在 RF-027 在途分支，未合并） | 合并后补入本清单；标题/范围/验收以 RF-027 PR 为准 |

> live 评测记录与入口说明统一落在 `docs/reviews/`（原 evals 目录停用）。

## 3. 目标场景 Golden 验收（A/B）

定义“可直接面向用户交付”的端到端验收；每个场景取 3 份真实输入，记录可复现命令、产物、门禁指标、逐页渲染回看与人工评分。任一份出现硬门失败、静默丢失或人工评分“不可用”即整体不通过并登记根因。SV-001（PR #131 `fed75d5`）与 SV-002（PR #143 `1b46bb5`）已将 Golden A/B 语料与验收入口入库（`examples/product/`、`docs/design/product/golden-acceptance.md`）。当前结论：**Golden A 尚未通过（4 份丑稿在 RF-027 前仍被质量门阻断，待 RF-027 + 人评）；Golden B 技术门通过（4 份素材 rules fallback rc=0、静态/OOXML/真实渲染视觉门全 passed、Reviewer critical=0）但人评未签，正式验收尚未通过**。

### A. Refine：3 份真实“丑”PPT → optimize

流程：3 份真实已有 `.pptx`（覆盖自产坏稿与手工丑稿）→ `refine diagnose` → `refine plan --strategy optimize` → `refine transform --strategy optimize` → 静态/OOXML/视觉硬门 + 真实渲染逐页回看 + 人评。

验收定义：
- 3/3 份产出完整交付包（`optimized.pptx`、`report.json`、`content-map.json`、before/after 预览），源文件只读不变，失败路径不产出假成功。
- 静态门 critical=0、OOXML 包预检通过；有校验器时 schema `passed`，不可用则显式标注；真实渲染视觉门按页型分档通过。
- 文本/数字/术语/表格/图表/图片/备注无静默丢失；无法处理项显式进入 `needs_user`/`unsupported`/回退报告；不达标样例被阻断并给出原因。
- 逐页多模态/人工回看无溢出、重叠、阴影残留与异常留白；人工评分每份为“可直接交付”或“需小改”（出现“不可用”即不通过）。
- 前置/现状：RF-022（done，PR #130 `7a9589e`）、RF-023（done，PR #134 `bf8111c`，opt-in `--preserve-theme-shapes`）、RF-026（done，PR #147 `6b32e62`，稀疏 cover/summary）已合并；RF-027（原生表格/图表/图片内容页 optimize）in_progress/pending。在 `3454acd` 上 4 份 SV 丑稿用 `--strategy optimize --preserve-theme-shapes --verify-quality` 实测 **4/4 rc=2**（quarterly/market/product 视觉门 P4–P6 空页/留白失败；theme_card 静态门 P3 非雅黑/低字号失败；输出目录为空无交付产物）。**Golden A 尚未通过**，待 RF-027 合并后重跑、逐页回看与人工评分。

### B. Generate：3 份真实素材（md/docx/pdf）→ 摄取 → 出片

流程：3 份真实素材（覆盖 `md` / `docx` / `pdf`）→ 摄取 `DocumentContent` → 大纲/证据规划（`DeckBrief` + `ProvenanceMap`，离线 Replay/规则 fallback）→ 骨架引擎出片 → 静态/OOXML/视觉硬门 + 真实渲染逐页回看 + 人评。

验收定义：
- 3/3 份素材可复现解析（章节/段落/表格/图片/来源定位）；不可解析/加密/超大文件显式报错；外部文本先 sanitize。
- 关键主张可追溯到素材定位；数字/引用/专有名词受保护；素材未支持的主张标记 gap/降级，不编造；未知骨架/缺图/native 约束报错不静默降级。
- 产出原生可编辑 `deck.pptx` + 交付包（大纲/计划/证据/覆盖/门禁报告 + 可选预览）；静态门 critical=0、OOXML 包预检通过、真实渲染视觉门按页型通过、逐页回看无溢出/重叠/异常留白。
- 人工评分每份为“可直接交付”或“需小改”（出现“不可用”即不通过）；失败路径 rc 明确且无假产物。
- 前置/现状：GEN-001（done，PR #129 `bd153ac`）、GEN-002（done，PR #145 `662d08d`）、GEN-003（done，PR #148 `e9f2abf`）、GEN-004（done，PR #151 `18ff949`）均已合并；在 `3454acd` 干净 venv 对 4 份 `examples/product/source_docs/` 素材执行 `generate --from <doc> --out <dir> --preview`（rules fallback）实测 **4/4 rc=0**、静态/OOXML/真实渲染视觉门全 passed、Reviewer critical=0、源文件 sha256 不变，证据见 `golden-acceptance.md` §6.3；**技术门通过≠正式验收通过**：逐页回看发现 `data_governance` P4 标题/描述视觉重叠与多处省略号截断，人评签收表仍待人工填写。GEN-005 live 评测（`docs/reviews/live-eval-2026-12-25.md`）生产提示词 plan 4/4、generate 0/4（F1–F9 缺陷未修复），诊断约束骨架 2/4，规则 fallback 4/4；不能把 live 结果写成通过。

## 4. 验收/测试矩阵（每卡适用）

| 层级 | 检查 | 门禁 |
| --- | --- | --- |
| 单元/契约 | pytest 新增+回归；schema/错误路径/确定性 | 全绿 |
| 静态 | `ruff check src tests`、`mypy src` | 零错误 |
| 干净环境 | 独立 venv editable 安装后全套 pytest（见 `AGENTS.md` 3 依赖/解释器注意） | 零失败 |
| 静态质量门 | `run_gates`（ST* critical=0）、OOXML 包校验 | 通过 |
| 渲染视觉 | soffice→pdftoppm→`check-visual`（role 分档）+ 逐页回看；记录证据文档 | 通过或显式阻断（不假称通过） |
| 交付完整性 | 产物/报告/映射/预览齐全；失败无假产物；源文件只读 | 通过 |
| 评审 | change-harness 双评审 + base-ref trusted tests + verdict/merger | 无 critical |

## 5. 执行与治理

- 每 tick（全天候 30 分钟）从本表按优先级取一项，按 `docs/overnight/refine-loop.md` §2.6 闭环到合并/明确 blocked；卡片完成后更新进度列与本文件状态。下一步主线：**RF-027（in_progress，未合并）→ 4 份 SV 丑稿重跑 Golden A + 人评**；并行 **Golden B 人评签收**（技术门已过、人评未签）；C0-BATCH 仍 blocked_root（#149 draft 未合并、#1297 旧 inline workflows 临时生效）。
- 人工介入点仅：①目标/KPI 与范围取舍；②root/C0 与凭据授权；③视觉审美最终签收；④对外发布/社区动作。
- 本计划动态维护：每张新卡必须关联 `requirements.md` 的需求编号与验收要点，否则不进入队列。
