# PPTForge 交付计划与任务拆分（Backlog / 验收矩阵）

状态：v1 草案（2026-12-24）
规则：每个卡片 = 一个 change-harness PR（单一主题）；必须有自动化测试/真实渲染证据；范围不触 C0（root/**、.github/**、scripts/**、pyproject.toml 依赖）除非走 root 审批；默认不新增依赖。

## 1. 里程碑与退出标准

| 里程碑 | 目标 | 退出标准 |
| --- | --- | --- |
| **M0 止血（0–2 天）** | Refine 保真不丢装饰图；需求/方案/计划入库；文档不夸大；C0 batch 待审批 | RF-019 合并并重跑 `docs/design/render-verification.md` §2/§3 视觉门通过；本目录 4 份文档合并；`docs/status.md` 真实性收口 |
| **M1 双场景可用（≈1 周）** | 场景 A：保真 + 优化重设计 + 交付级验证；场景 B：文档摄取 + 离线生成全链路 | `sample.pptx`/手工坏稿 Refine 优化输出过全部硬门+回看；md/txt/docx/pdf 样例 → `generate` 产出交付包过门禁+回看；CLI 端到端测试全绿 |
| **M2 交付成熟（≈1 个月）** | 真实语料回归、live LLM 评测、模板/主题选择、示例画廊与 PyPI/文档 | 真实语料 ≥ 90% 一次过硬门；live 评测记录入 `docs/evals/`；examples/画廊/README/status 一致；外部 3–5 个样例验收 |
| **M3 差异化头部候选（≈3 个月）** | 图示语法扩展（流程/架构/矩阵/时间线/数据图）、模板资产、MCP/Agent 接入、benchmark 与社区闭环 | 可发布 v1 候选；跨渲染器/字体保真报告；社区反馈→卡片闭环 |

## 2. 卡片清单（按优先级；每 tick 取一项闭环）

### 场景 A：Refine 现有 PPT 优化

| 卡片 | 优先级 | 依赖 | 范围（路径） | 内容与验收 |
| --- | --- | --- | --- | --- |
| **RF-019** Refine 保留 AUTO_SHAPE/连接线 | P0 | 无 | `src/pptforge/refine/**` + `tests/**` | IR/extract/plan/transform 原生重建 autoshape（几何/填充/线条/旋转/名称/文本），纯装饰不丢；`sample.pptx` preserved ≥99%；真实渲染 `deliver_verbatim` 视觉门通过；重跑 `docs/design/render-verification.md` §2/§3 记录 |
| **RF-020** Refine 保真补全（主题/表格/图表/媒体/备注） | P0 | RF-019 | `src/pptforge/refine/**` + `tests/**` | 表格/图表样式与数据、母版/主题继承、图片裁切、组合/嵌套、备注迁移回归；真实稿保真报告；unsupported 显式 |
| **RF-021** Refine 优化策略（redesign/optimize） | P0 | RF-019,RF-020 | `src/pptforge/refine/**` + `tests/**` +（如需 CLI 选项）`src/pptforge/cli.py` | `plan --strategy optimize|preserve`：对丑页按确定性规则选骨架/模板重排、统一主题字体色板间距；数字/引用/术语保护；复杂页显式 needs_user；report 记录理由与变更；渲染回看对比通过 |
| **RF-022** Refine 交付级验证与报告 | P0 | RF-019 | `src/pptforge/refine/**` + `src/pptforge/cli.py` + `tests/**` | transform 交付前跑静态/OOXML/渲染/视觉门，结果入 `report.json.quality`；硬门失败阻断且不产出假成功；渲染不可用显式标注；CLI 退出码明确 |

### 场景 B：文档素材生成 PPT

| 卡片 | 优先级 | 依赖 | 范围（路径） | 内容与验收 |
| --- | --- | --- | --- | --- |
| **GEN-001** 文档素材摄取 | P0 | 无 | `src/pptforge/io/**` + `src/pptforge/connectors/**` + `tests/**` + `examples/product/` | `ingest_document(path)` → `DocumentContent`：md/txt/docx（zip+xml）/pdf（pdftotext）；章节/段落/表格/图片/来源定位；损坏/空/超大显式报错；sanitize；单元+fixture 测试 |
| **GEN-002** 素材大纲/证据规划（离线 Replay + 规则 fallback） | P0 | GEN-001 | `src/pptforge/roles/**` + `tests/**` | `DeckBrief` 从 `DocumentContent` 生成（Director schema 扩展来源引用）；Researcher 产出 claim/evidence + `ProvenanceMap`；无 LLM 规则 fallback；数字/引用/术语保护与 gap 标记；Replay 回归 |
| **GEN-003** `plan`/`generate --from` CLI + 端到端出片 | P0 | GEN-002 | `src/pptforge/cli.py` + `tests/**` +（如复用）`roles/**` | 主 CLI 新命令（或恢复 WIP 草稿后重做）：`--from <doc>`、`--out`、`--report`、`--preview-dir`、Replay 后端；生成交付包（pptx+brief+evidence+report）；门禁+渲染预览；错误路径 rc=2 无假产物；CLI 端到端测试 |
| **GEN-004** 模板/品牌与交付验证 | P1 | GEN-003 | `src/pptforge/**` + `tests/**` | 用户模板/主题优先级、theme token、封面/章节/内容/结论结构；生成后 Reviewer+静态/OOXML/视觉门+回看；多画布尺寸；视觉一致性测试 |
| **GEN-005** live LLM 端点评测与真实语料 | P1 | GEN-003；**需 `PPTFORGE_LLM_*` 凭据** | `tests/**`、`docs/evals/**`、`examples/product/**` | 配置凭据后产出真实端点评测报告（schema 稳定性/重试/端到端/视觉门）；凭据缺失保持 blocked_external 不伪造 |

### 跨场景 / 工程

| 卡片 | 优先级 | 依赖 | 范围（路径） | 内容与验收 |
| --- | --- | --- | --- | --- |
| **DOC-001** docs/status + README 真实性收口（RF-016） | P0 | 无 | `README.md` + `docs/**` + `tests/**` | 新建 `docs/status.md`（真实已验证/未验证/边界/下一步）；删除/修正 README 对 `plan/generate/inspect/mcp` 等未实现能力的超前声明；产品文档索引 |
| **WIP-001** 本地 stale main WIP 只读审计 | P1 | 无 | 只读；不修改本地 WIP | 审计 67 项 WIP（含 `cmd_plan/cmd_generate/cmd_inspect/cmd_mcp`、`io/inspect.py`、`connectors/mcp.py`、`io/edit.py`、roles/engine 改动），输出可移植清单与新卡；**不丢不改不 commit WIP** |
| **C0-BATCH** CI fonts-noto-cjk + OOXML schema + workflow 修复 | P0 | 用户 root approval | `.github/**` 等 C0 | 单批审批（含并行 PR #121）；授权后验证 CI 干净环境字体/schema 检查生效 |
| **RF-018** 非 PPT 独立图片格式能力设计 | P2 | 无 | `docs/design/image-formats.md` | 独立图片→页面/骨架、PPT→PNG/PDF 导出、图表截图反向重建、格式矩阵与依赖评估（设计卡） |

## 3. 验收/测试矩阵（每卡适用）

| 层级 | 检查 | 门禁 |
| --- | --- | --- |
| 单元/契约 | pytest 新增+回归；schema/错误路径/确定性 | 全绿 |
| 静态 | `ruff check src tests`、`mypy src` | 零错误 |
| 干净环境 | `/tmp/civenv` editable 安装后全套 pytest | 零失败 |
| 静态质量门 | `run_gates`（ST* critical=0）、OOXML 包校验 | 通过 |
| 渲染视觉 | soffice→pdftoppm→`check-visual`（role 分档）+ 逐页回看；记录证据文档 | 通过或显式阻断（不假称通过） |
| 交付完整性 | 产物/报告/映射/预览齐全；失败无假产物；源文件只读 | 通过 |
| 评审 | change-harness 双评审 + base-ref trusted tests + verdict/merger | 无 critical |

## 4. 执行与治理

- 每 tick（全天候 30 分钟）从本表按优先级取一项，按 `docs/overnight/refine-loop.md` §2.6 闭环到合并/明确 blocked；卡片完成后更新进度列与本文件状态。
- 人工介入点仅：①目标/KPI 与范围取舍；②root/C0 与凭据授权；③视觉审美最终签收；④对外发布/社区动作。
- 本计划动态维护：每张新卡必须关联 `requirements.md` 的需求编号与验收要点，否则不进入队列。
