# PPTForge 能力状态（单一事实来源）

更新：2026-12-24（DOC-001 / RF-016 收口；基线 `origin/main` `12fee16`，含 PR #124/#125/#126）
口径：只记录已在 `origin/main` 实现并有可复现证据或明确验证边界的能力；未实现、未验证与已知缺口单列。产品目标与验收定义见 [`docs/design/product/README.md`](design/product/README.md)、[`requirements.md`](design/product/requirements.md)、[`solution-design.md`](design/product/solution-design.md)、[`delivery-plan.md`](design/product/delivery-plan.md)。

## 1. 当前已实现且已验证

| 能力 | 现状 | 证据 |
| --- | --- | --- |
| YAML→PPTX 生成 | `pptforge doctor` / `validate` / `build` / `verify` / `review` / `check-visual` 可用；`build` 确定性渲染，未知骨架/非法 spec 报错，不静默降级 | `src/pptforge/cli.py`、`examples/sample_spec.yaml`、`tests/test_smoke.py`、`tests/test_deck_brief.py` |
| 七骨架 | `track` / `stat` / `topology` / `hero` / `split` / `table` / `chart`；含原生可编辑表格（≤8 行、≤6 列）与原生图表（柱状/条形/折线/饼图）、图片骨架（hero/split） | `src/pptforge/models.py:20`、`src/pptforge/engine/skeletons.py`、`tests/test_skeletons.py`、`tests/test_native_objects.py`、`tests/test_picture_skeletons.py` |
| 静态质量门（ST001–ST006） | 字体名、投影级字号（下限 13pt）、元素越界、WCAG 对比度、文本溢出估算、文本框重叠 | `src/pptforge/gates/checks.py`、`tests/test_gates.py`、`tests/test_layout_fixes.py` |
| OOXML 包预检与轴 ID 修复 | OOXML001–004 / OOXML006–009（ZIP 完整性、必需部件、关系、映射、大小/路径安全；当前无 OOXML005 规则）；渲染时修复图表轴 ID；`verify` 集成预检 | `src/pptforge/gates/ooxml.py`、`src/pptforge/engine/ooxml_fix.py`、`tests/test_ooxml.py` |
| 视觉门（VS001/VS002）与真实渲染 | 按页型分档阈值：内容页墨迹 ≥15% / 最大空白块 ≤28%，封面 2%/72%、分隔页 2%/70%、结论页 2%/60%；深底满版页豁免留白判定；`verify` 串起静态/OOXML 预检 → soffice→PDF→pdftoppm→视觉门 + 可选 SDK schema | `src/pptforge/gates/visual.py`、`src/pptforge/engine/verify.py`、`tests/test_visual.py`、`tests/test_verify.py`、`docs/verification.md`、`docs/design/render-verification.md` §1/§2/§3/§6/§7 |
| 真实渲染验证证据 | `examples/sample_spec.yaml` 6 页生成路径真实渲染视觉门通过；逐页回看无溢出/重叠/异常留白（记录含环境 `soffice` 7.3.3.2 与本机微软雅黑） | `docs/design/render-verification.md` §1、`docs/design/refine-e2e-verification.md` |
| Refine v1 主链路 | `pptforge refine diagnose / plan / transform / normalize / rewrite`；源文件只读、模板优先于源稿/默认主题、模板/母版/版式继承、交付包（`optimized.pptx` + `report.json` + `content-map.json`，`--preview` 出 before/after）、失败路径不产出假成功 | `src/pptforge/cli.py`、`src/pptforge/refine/**`、`tests/test_refine_*.py`、`docs/design/refine-v1-architecture.md` |
| Refine 内容模式 | `verbatim` 保真重建（默认）；`normalize` 确定性规范化（确认报告 + sha/before/受保护项校验后才可应用）；`rewrite` 结构化改写建议报告（`--replay` 离线或 `PPTFORGE_LLM_BASE_URL/API_KEY/MODEL`，默认不落地、暂未接入 `transform` 自动应用）；opt-in `--split-overflow-text` 段/句拆页（不安全情况回退 `needs_user`） | `src/pptforge/refine/{normalize,rewrite,text_split,cli}.py`、`tests/test_refine_normalize*.py`、`tests/test_refine_rewrite.py`、`tests/test_refine_text_split.py`、`docs/design/render-verification.md` §4 |
| RF-019 AUTO_SHAPE 保真 | 显式纯色填充/无填充、实线/无线条、旋转、调整值、名称与文本的 AUTO_SHAPE 原生重建；`sample.pptx` 复验 `preserved 51/51`、`unsupported 0`，真实渲染视觉门通过；复杂样式引用/渐变/特效/翻转/虚线/箭头显式 `RD002`，不冒充 preserved | PR #124、`tests/test_refine_autoshape.py`、`docs/design/render-verification.md` §2.2 |
| RF-020 表格/图片保真 | 表格合并单元格、列宽/行高比例、`tableStyleId` 与样式标志、表样式部件继承；图片裁切（`ST_Percentage`）、旋转、alt/名称；真实渲染前后像素差 2.269 / 1.33%，逐页回看一致；单元格字体/填充与图表详细样式仍为近似重建并在报告标注 | PR #125、`tests/test_refine_fidelity.py`、`docs/design/render-verification.md` §6 |
| RF-021 Refine optimize（opt-in） | `--strategy optimize`（默认仍 `preserve`）：仅对 `content` 且全部为纯文本框、标题字号 ≥ 正文 1.2 倍、正文 4–5 条（末条位于底部作结论带）的页面重排为 `track` 骨架；保留原文/数字/术语，统一微软雅黑/主题配色；content 页不满足条件时记录非阻塞 `OPT-001` 回退 preserve，cover/section/summary 与含表格/图表/图片/不规则文本的页面保持原保真路径；仅支持 `verbatim`。真实渲染内容页墨迹 0.8%/空白 53.7%（失败）→ 26.1%/24.3%（通过），逐页回看通过 | PR #126、`src/pptforge/refine/optimize.py`、`tests/test_refine_optimize.py`、`docs/design/render-verification.md` §7 |
| 角色库与 Replay 闭环 | Director / Researcher / Designer / Reviewer / Pipeline 与 ReplayBackend 离线测试；Deck 级大纲冻结闭环脚本（Python API） | `src/pptforge/roles/**`、`scripts/e2e_pipeline.py`、`scripts/e2e_deck_pipeline.py`、`scripts/e2e_deck_brief.py`、`tests/test_roles.py`、`tests/test_pipeline_loop.py`、`tests/test_deck_brief.py` |

补充验证边界：

- ST001 将微软雅黑合法别名（`Microsoft YaHei UI`、`微软雅黑`，忽略大小写并折叠空白）视为合规；`Arial`/`Consolas` 等非雅黑字体仍报 ST001，Refine diagnose 共用同一判定（RF-025）。
- `pptforge build` 只负责渲染（含轴 ID 修复）；静态门与 OOXML 包预检在 `pptforge verify` / `bridge` 闭环中执行，或按 `docs/verification.md` 单独调用；完整交付仍以 `verify` + 真实渲染逐个 PNG 回看为准。
- `pptforge verify <spec> -o <out.pptx> [--report <json>]`：`--report` 写出含 `ok/static_issues/visual_issues/pages[]/schema_status/schema_issues/notes` 的 JSON 验证报告（见 `src/pptforge/cli.py` 的 `--report` 选项与 `engine/verify.py` 的 `VerifyResult.summary`）；`--schema` 在校验器可用时运行 Open XML SDK，`--require-schema` 不可用时返回 2。
- Open XML SDK schema 校验需要外部校验器（`ooxml-validate` / `OOXMLValidatorCLI` / `PPTFORGE_OOXML_VALIDATOR`）；不可用时 `verify --schema` 显式记 `unavailable`，`--require-schema` 退出码 2，不冒充通过。

## 2. 未实现 / 未验证 / 已知缺口

| 项 | 事实 | 影响 / 关联 |
| --- | --- | --- |
| 主 CLI `plan` / `generate` / `inspect` / `mcp` | `src/pptforge/cli.py` 实际只有 `doctor`、`build`、`verify`、`validate`、`review`、`check-visual`、`refine`；上述四个命令**不存在**，也没有 stdio MCP 工具集 | 场景 B 尚无主 CLI 入口；GEN-001..003；README 旧声明已删除 |
| 文档素材摄取 | 未实现 md/txt/docx/pdf 解析、章节/段落/表格/图片/来源定位、`DocumentContent`、sanitize | GEN-001（并行 Agent worker 进行中） |
| 素材大纲与证据溯源 | 未实现从素材生成 `DeckBrief`、claim/evidence、`ProvenanceMap`、数字/引用/术语保护与 gap 标记 | GEN-002/GEN-003 |
| 生成交付包与生成后验证 | 未实现 `plan/generate --from`、大纲/证据/覆盖报告、预览与门禁串联 | GEN-003/GEN-004 |
| Refine 交付级验证（RF-022） | `refine transform` 当前未自动跑静态/OOXML/渲染/视觉门，也没有 `report.json.quality`；需另行 `pptforge verify` 或渲染 + `check-visual` | RF-022（并行 Agent worker 进行中）；硬门失败阻断与退出码契约待落地 |
| Refine optimize 边界与默认策略 | 默认策略仍 `preserve`；仅覆盖 `content` 纯文本页 4–5 条正文 → `track` 骨架；表格/图表/图片/不规则文本页、cover/section/summary 不参与重排；拆页后的版面均衡仍未解决；仅支持 `verbatim` | RF-023（扩展到表格/图表/图片/不规则文本页 + 默认策略迁移评估） |
| live LLM 评测 | `OpenAICompatibleBackend` 已实现，离线测试/现有验证走 `ReplayBackend`；真实端点需 `PPTFORGE_LLM_BASE_URL` / `PPTFORGE_LLM_API_KEY` / `PPTFORGE_LLM_MODEL` 凭据，尚无 live 端点评测记录 | GEN-005 / live eval；凭据缺失时保持 blocked_external 不伪造 |
| `rewrite` 落地 | `refine rewrite` 仅产出建议报告；未接入 `transform` 自动应用/审批应用 | 后续卡片；当前用 normalize 已确认报告应用 |
| CI 字体与 OOXML schema（C0） | CI 当前 `render-preview` 只安装 `libreoffice-impress poppler-utils`，**未安装 fonts-noto-cjk**；CI 未接线 Open XML SDK schema 校验步骤（仅 Python OOXML 包预检）。PR #121（`close-ticket` 按分支限定）已合并；字体/schema 仍待 root 授权核实后写实 | C0-BATCH；render-preview 为 `continue-on-error` 非阻断 job；不得把 CI 渲染当作字体一致性的充分证据 |
| 真实语料与 Golden 验收 | 仓库内仅有 `examples/sample_spec.yaml` 与角色 demo；尚无 3 份真实丑 PPT 的 optimize 验收，也没有 3 份真实 md/docx/pdf 素材的生成验收 | 见 §3 Golden 验收 A/B；场景 A/B 尚未达到“可直接面向用户交付”的外部验收 |
| 其他明确缺口 | 场景 A 的 optimize 真实渲染目前仅 1 个合成 3 页 fixture；复杂对象目标页保持 preserve；`refine diagnose` 的 ST004/VS001/VS002/RD001/RD006/RD007 按只读 IR 边界标记 `not_evaluated`（模板/渲染由 plan/transform/verify 环节评估） | 如实记录，不当作已覆盖 |

## 3. 两条目标场景 Golden 验收定义

“可直接面向用户交付”的硬定义见 [`docs/design/product/README.md`](design/product/README.md)：内容保真、原生可编辑、结构硬门 critical=0、真实渲染视觉门通过并逐页回看、交付包完整且失败路径不产假成功、可复现；视觉审美最终保留人工确认。以下 Golden 验收均需记录命令、产物、门禁指标、逐页回看与人工评分。

### 场景 A：优化已有 PPT

流程：3 份真实“丑” PPT（`.pptx`，含手工坏稿/自产稿）→ `refine diagnose` → `refine plan --strategy optimize` → `refine transform --strategy optimize` → 静态/OOXML/视觉硬门 + 真实渲染逐页回看 + 人评。

验收定义：
- 3/3 份产出完整交付包（`optimized.pptx`、`report.json`、`content-map.json`、before/after 预览），源文件只读不变。
- 每份输出静态门 critical=0、OOXML 包预检通过；可用环境中 `verify --schema` 的 schema 状态为 `passed`，不可用则如实标注；真实渲染视觉门按页型分档通过。
- 内容/数字/术语/表格/图表/图片/备注无静默丢失；无法处理项显式进入 `needs_user`/`unsupported`/回退报告；不达标样例被阻断并给出原因。
- 逐页多模态/人工回看无溢出、重叠、阴影残留与异常留白；人工评分每份为“可直接交付”或“需小改”（出现“不可用”即不通过，记录根因并回归修复）。

当前状态：未完成。仅有 RF-021 合成 fixture 的真实渲染前后对比（`docs/design/render-verification.md` §7）；RF-022（交付级验证）与 RF-023（表格/图表/图片/不规则文本页重设计 + 默认策略迁移评估）是前置。

### 场景 B：文档素材生成新 PPT

流程：3 份真实素材（覆盖 `md` / `docx` / `pdf`）→ 摄取 `DocumentContent` → 大纲/证据规划（`DeckBrief` + `ProvenanceMap`，离线 Replay/规则 fallback）→ 骨架引擎出片 → 静态/OOXML/视觉硬门 + 真实渲染逐页回看 + 人评。

验收定义：
- 3 份素材均可复现解析（章节/段落/表格/图片/来源定位），不可解析/加密/超大文件显式报错；外部文本先 sanitize。
- 大纲与证据：关键主张可追溯到素材定位；数字/引用/专有名词受保护；素材未支持的主张标记 gap/降级，不编造；未知骨架报错不静默降级。
- 产出原生可编辑 `deck.pptx` + 交付包（大纲/证据/覆盖/门禁报告 + 可选预览）；静态门 critical=0、OOXML 包预检通过、真实渲染视觉门按页型通过、逐页回看无溢出/重叠/异常留白；失败路径无假产物。
- 人工评分每份为“可直接交付”或“需小改”（出现“不可用”即不通过）。

当前状态：未开始出片验收。依赖 GEN-001（摄取，并行 Agent worker 进行中）→ GEN-002（大纲/证据）→ GEN-003（`plan/generate --from` CLI 与端到端出片）；正式验收还需 GEN-004/005。

## 4. 下一步队列

主线：**RF-022 → RF-023 → GEN-002 → GEN-003**；并行在途：**RF-022、GEN-001、DOC-001**（GEN-001 已提前启动，不等待 RF-023；GEN-002/003 依赖 GEN-001）。RF-023 待 RF-022 完成后启动；GEN-001 结果接入 GEN-002/003。

- **RF-022**：`transform` 交付前自动跑静态/OOXML/渲染/视觉门，结果入 `report.json.quality`，硬门失败阻断且不产出假成功，渲染不可用显式标注，CLI 退出码明确。
- **RF-023**：Refine optimize 扩展到表格/图表/图片/不规则文本页，并评估默认策略从 `preserve` 迁移到 `optimize` 的兼容性与回滚方案。
- **GEN-001**：`ingest_document` 支持 md/txt/docx/pdf，输出结构化 `DocumentContent`，错误路径与 sanitize 测试。
- **GEN-002**：素材 → `DeckBrief` / claim-evidence / `ProvenanceMap`，离线 Replay + 规则 fallback，受保护字段与 gap 标记。
- **GEN-003**：主 CLI `plan --from` / `generate --from` 与端到端交付包，门禁与渲染预览串联，错误路径 rc=2 无假产物。
- 之后：GEN-004（模板/品牌与生成后验证）、GEN-005（live LLM 评测）、场景 A/B Golden 验收与人工签收；C0（fonts-noto-cjk / OOXML schema 接线）待 root 授权核实后写实并同步更新本文。

## 5. 相关文档

- 验证方案：[`docs/verification.md`](verification.md)
- OOXML schema 校验：[`docs/ooxml-schema-validation.md`](ooxml-schema-validation.md)
- 真实渲染验证记录：[`docs/design/render-verification.md`](design/render-verification.md)
- Refine E2E 验收：[`docs/design/refine-e2e-verification.md`](design/refine-e2e-verification.md)
- 产品需求 / 方案 / 交付计划：[`docs/design/product/README.md`](design/product/README.md)
