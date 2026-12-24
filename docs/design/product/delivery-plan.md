# PPTForge 交付计划与任务拆分（Backlog / 验收矩阵）

状态：v1.1（2026-12-24，DOC-001 状态同步：RF-019/020/021 done；RF-022 / GEN-001 / DOC-001 in_progress；新增 RF-023 与 Golden 验收 A/B）
规则：每个卡片 = 一个 change-harness PR（单一主题）；必须有自动化测试/真实渲染证据；范围不触 C0（root/**、.github/**、scripts/**、pyproject.toml 依赖）除非走 root 审批；默认不新增依赖。

## 1. 里程碑与退出标准

| 里程碑 | 目标 | 退出标准 |
| --- | --- | --- |
| **M0 止血（0–2 天）** | Refine 保真不丢装饰图；需求/方案/计划入库；文档不夸大；C0 batch 待审批 | RF-019 合并并重跑 `docs/design/render-verification.md` §2/§3 视觉门通过（done，PR #124）；本目录 4 份文档合并（done，PR #123）；`docs/status.md` 真实性收口（DOC-001 in_progress）；C0 字体/schema 待 root 授权核实 |
| **M1 双场景可用（≈1 周）** | 场景 A：保真 + 优化重设计 + 交付级验证；场景 B：文档摄取 + 离线生成全链路 | `sample.pptx`/手工坏稿 Refine 优化输出过全部硬门+回看；md/txt/docx/pdf 样例 → `generate` 产出交付包过门禁+回看；CLI 端到端测试全绿 |
| **M2 交付成熟（≈1 个月）** | 真实语料回归、live LLM 评测、模板/主题选择、示例画廊与 PyPI/文档 | 真实语料 ≥ 90% 一次过硬门；live 评测记录入 `docs/evals/`；examples/画廊/README/status 一致；外部 3–5 个样例验收 |
| **M3 差异化头部候选（≈3 个月）** | 图示语法扩展（流程/架构/矩阵/时间线/数据图）、模板资产、MCP/Agent 接入、benchmark 与社区闭环 | 可发布 v1 候选；跨渲染器/字体保真报告；社区反馈→卡片闭环 |

## 2. 卡片清单（按优先级；每 tick 取一项闭环）

### 场景 A：Refine 现有 PPT 优化

| 卡片 | 优先级 | 状态 | 依赖 | 范围（路径） | 内容与验收 |
| --- | --- | --- | --- | --- | --- |
| **RF-019** Refine 保留 AUTO_SHAPE/连接线 | P0 | done（PR #124） | 无 | `src/pptforge/refine/**` + `tests/**` | IR/extract/plan/transform 原生重建 autoshape（几何/填充/线条/旋转/名称/文本），纯装饰不丢；`sample.pptx` preserved ≥99%；真实渲染 `deliver_verbatim` 视觉门通过；重跑 `docs/design/render-verification.md` §2/§3 记录 |
| **RF-020** Refine 保真补全（主题/表格/图表/媒体/备注） | P0 | done（PR #125） | RF-019 | `src/pptforge/refine/**` + `tests/**` | 表格/图表样式与数据、母版/主题继承、图片裁切、组合/嵌套、备注迁移回归；真实稿保真报告；unsupported 显式 |
| **RF-021** Refine 优化策略（redesign/optimize） | P0 | done（PR #126） | RF-019,RF-020 | `src/pptforge/refine/**` + `tests/**` +（如需 CLI 选项）`src/pptforge/cli.py` | `plan --strategy optimize|preserve`：对丑页按确定性规则选骨架/模板重排、统一主题字体色板间距；数字/引用/术语保护；复杂页显式 needs_user；report 记录理由与变更；渲染回看对比通过 |
| **RF-022** Refine 交付级验证与报告 | P0 | in_progress（并行 Agent worker） | RF-019 | `src/pptforge/refine/**` + `src/pptforge/cli.py` + `tests/**` | transform 交付前跑静态/OOXML/渲染/视觉门，结果入 `report.json.quality`；硬门失败阻断且不产出假成功；渲染不可用显式标注；CLI 退出码明确 |
| **RF-023** Refine optimize 扩展到表格/图表/图片/不规则文本页 + 默认策略迁移评估 | P0 | pending（待 RF-022 后） | RF-021,RF-022 | `src/pptforge/refine/**` + `src/pptforge/cli.py` + `tests/**` + `docs/**` | 关联 REQ-A3 / REQ-A4 / REQ-A5。验收要点：① optimize 策略按确定性规则覆盖表格/图表/图片与不规则文本页（骨架映射 table/chart/split/hero 等，统一主题/字体/间距，表格数据/图表数据/图片语义与受保护字段不丢，原生可编辑）；② 无法安全映射的复杂页显式 fallback/needs_user 并记录理由，不静默改写；③ 输出 `report.json`/`content-map.json` 记录前后变化、理由与保护证据；④ 默认策略从 `preserve` 迁移到 `optimize` 的兼容性评估与迁移方案（含旧断言/旧报告兼容、回滚开关与人工确认位），未获产品确认前不改变默认；⑤ 真实渲染前后对比、硬门通过、逐页回看与人工评分证据；单测 + 真实 fixture 回归 |

### 场景 B：文档素材生成 PPT

| 卡片 | 优先级 | 状态 | 依赖 | 范围（路径） | 内容与验收 |
| --- | --- | --- | --- | --- | --- |
| **GEN-001** 文档素材摄取 | P0 | in_progress（并行 Agent worker） | 无 | `src/pptforge/io/**` + `src/pptforge/connectors/**` + `tests/**` + `examples/product/` | `ingest_document(path)` → `DocumentContent`：md/txt/docx（zip+xml）/pdf（pdftotext）；章节/段落/表格/图片/来源定位；损坏/空/超大显式报错；sanitize；单元+fixture 测试 |
| **GEN-002** 素材大纲/证据规划（离线 Replay + 规则 fallback） | P0 | pending | GEN-001 | `src/pptforge/roles/**` + `tests/**` | `DeckBrief` 从 `DocumentContent` 生成（Director schema 扩展来源引用）；Researcher 产出 claim/evidence + `ProvenanceMap`；无 LLM 规则 fallback；数字/引用/术语保护与 gap 标记；Replay 回归 |
| **GEN-003** `plan`/`generate --from` CLI + 端到端出片 | P0 | pending | GEN-002 | `src/pptforge/cli.py` + `tests/**` +（如复用）`roles/**` | 主 CLI 新命令（或恢复 WIP 草稿后重做）：`--from <doc>`、`--out`、`--report`、`--preview-dir`、Replay 后端；生成交付包（pptx+brief+evidence+report）；门禁+渲染预览；错误路径 rc=2 无假产物；CLI 端到端测试 |
| **GEN-004** 模板/品牌与交付验证 | P1 | pending | GEN-003 | `src/pptforge/**` + `tests/**` | 用户模板/主题优先级、theme token、封面/章节/内容/结论结构；生成后 Reviewer+静态/OOXML/视觉门+回看；多画布尺寸；视觉一致性测试 |
| **GEN-005** live LLM 端点评测与真实语料 | P1 | pending（凭据阻塞） | GEN-003；**需 `PPTFORGE_LLM_*` 凭据** | `tests/**`、`docs/evals/**`、`examples/product/**` | 配置凭据后产出真实端点评测报告（schema 稳定性/重试/端到端/视觉门）；凭据缺失保持 blocked_external 不伪造 |

### 跨场景 / 工程

| 卡片 | 优先级 | 状态 | 依赖 | 范围（路径） | 内容与验收 |
| --- | --- | --- | --- | --- | --- |
| **DOC-001** docs/status + README 真实性收口（RF-016） | P0 | in_progress（本 PR） | 无 | `README.md` + `docs/**` + `tests/**` | 新建 `docs/status.md`（真实已验证/未验证/边界/下一步）；删除/修正 README 对 `plan/generate/inspect/mcp` 等未实现能力的超前声明；产品文档索引 |
| **WIP-001** 本地 stale main WIP 只读审计 | P1 | done（本 PR） | 无 | 只读；不修改本地 WIP | 审计 67 项 WIP（含 `cmd_plan/cmd_generate/cmd_inspect/cmd_mcp`、`io/inspect.py`、`connectors/mcp.py`、`io/edit.py`、roles/engine 改动），输出可移植清单与新卡；**不丢不改不 commit WIP** |
| **C0-BATCH** CI fonts-noto-cjk + OOXML schema + workflow 修复 | P0 | PR #121 已合并；fonts-noto-cjk / OOXML schema 仍待 root 授权核实后写实 | 用户 root approval | `.github/**` 等 C0 | CI `close-ticket` 按当前分支限定已由 PR #121 合并；CI 当前只装 `libreoffice-impress poppler-utils`、未安装 fonts-noto-cjk、未接线 Open XML SDK schema 校验步骤；字体与 schema 两项待 root 授权核实后写实并在 `docs/status.md` 同步。验收：CI 干净环境字体/schema 检查生效且不冒充通过 |
| **RF-018** 非 PPT 独立图片格式能力设计 | P2 | pending | 无 | `docs/design/image-formats.md` | 独立图片→页面/骨架、PPT→PNG/PDF 导出、图表截图反向重建、格式矩阵与依赖评估（设计卡） |

## 3. 目标场景 Golden 验收（A/B）

定义“可直接面向用户交付”的端到端验收；每个场景取 3 份真实输入，记录可复现命令、产物、门禁指标、逐页渲染回看与人工评分。任一份出现硬门失败、静默丢失或人工评分“不可用”即整体不通过并登记根因。当前两条 Golden 均尚未完成（见 `docs/status.md`）。

### A. Refine：3 份真实“丑”PPT → optimize

流程：3 份真实已有 `.pptx`（覆盖自产坏稿与手工丑稿）→ `refine diagnose` → `refine plan --strategy optimize` → `refine transform --strategy optimize` → 静态/OOXML/视觉硬门 + 真实渲染逐页回看 + 人评。

验收定义：
- 3/3 份产出完整交付包（`optimized.pptx`、`report.json`、`content-map.json`、before/after 预览），源文件只读不变，失败路径不产出假成功。
- 静态门 critical=0、OOXML 包预检通过；有校验器时 schema `passed`，不可用则显式标注；真实渲染视觉门按页型分档通过。
- 文本/数字/术语/表格/图表/图片/备注无静默丢失；无法处理项显式进入 `needs_user`/`unsupported`/回退报告；不达标样例被阻断并给出原因。
- 逐页多模态/人工回看无溢出、重叠、阴影残留与异常留白；人工评分每份为“可直接交付”或“需小改”（出现“不可用”即不通过）。
- 前置：RF-022（交付级验证）与 RF-023（表格/图表/图片/不规则文本页重设计 + 默认策略迁移评估）；当前仅有 RF-021 合成 fixture 的真实渲染证据（`docs/design/render-verification.md` §7）。

### B. Generate：3 份真实素材（md/docx/pdf）→ 摄取 → 出片

流程：3 份真实素材（覆盖 `md` / `docx` / `pdf`）→ 摄取 `DocumentContent` → 大纲/证据规划（`DeckBrief` + `ProvenanceMap`，离线 Replay/规则 fallback）→ 骨架引擎出片 → 静态/OOXML/视觉硬门 + 真实渲染逐页回看 + 人评。

验收定义：
- 3/3 份素材可复现解析（章节/段落/表格/图片/来源定位）；不可解析/加密/超大文件显式报错；外部文本先 sanitize。
- 关键主张可追溯到素材定位；数字/引用/专有名词受保护；素材未支持的主张标记 gap/降级，不编造；未知骨架/缺图/native 约束报错不静默降级。
- 产出原生可编辑 `deck.pptx` + 交付包（大纲/计划/证据/覆盖/门禁报告 + 可选预览）；静态门 critical=0、OOXML 包预检通过、真实渲染视觉门按页型通过、逐页回看无溢出/重叠/异常留白。
- 人工评分每份为“可直接交付”或“需小改”（出现“不可用”即不通过）；失败路径 rc 明确且无假产物。
- 前置：GEN-001（摄取，in_progress）→ GEN-002（大纲/证据）→ GEN-003（`plan/generate --from` CLI 与端到端出片），正式验收还需 GEN-004/005。

## 4. 验收/测试矩阵（每卡适用）

| 层级 | 检查 | 门禁 |
| --- | --- | --- |
| 单元/契约 | pytest 新增+回归；schema/错误路径/确定性 | 全绿 |
| 静态 | `ruff check src tests`、`mypy src` | 零错误 |
| 干净环境 | `/tmp/civenv`（DOC-001 用独立 `/tmp/civenv-docs`）editable 安装后全套 pytest | 零失败 |
| 静态质量门 | `run_gates`（ST* critical=0）、OOXML 包校验 | 通过 |
| 渲染视觉 | soffice→pdftoppm→`check-visual`（role 分档）+ 逐页回看；记录证据文档 | 通过或显式阻断（不假称通过） |
| 交付完整性 | 产物/报告/映射/预览齐全；失败无假产物；源文件只读 | 通过 |
| 评审 | change-harness 双评审 + base-ref trusted tests + verdict/merger | 无 critical |

## 5. 执行与治理

- 每 tick（全天候 30 分钟）从本表按优先级取一项，按 `docs/overnight/refine-loop.md` §2.6 闭环到合并/明确 blocked；卡片完成后更新进度列与本文件状态。下一步主线：**RF-022 → RF-023 → GEN-002 → GEN-003**；并行在途：RF-022、GEN-001、DOC-001（GEN-001 已提前启动，不等待 RF-023）。
- 人工介入点仅：①目标/KPI 与范围取舍；②root/C0 与凭据授权；③视觉审美最终签收；④对外发布/社区动作。
- 本计划动态维护：每张新卡必须关联 `requirements.md` 的需求编号与验收要点，否则不进入队列。
