# PPTForge 能力状态（单一事实来源）

更新：2026-12-25（DOC-003 状态同步与 Golden B 技术验收证据；基线 `origin/main` `3454acd`，已合并 GEN-001 #129 `bd153ac`、GEN-002 #145 `662d08d`、GEN-003 #148 `e9f2abf`、GEN-004 #151 `18ff949`、GEN-005 #150 `3454acd`、RF-018 #146 `11bb1b9`、RF-023 #134 `bf8111c`、RF-024 #138 `bd9c1a1`、RF-026 #147 `6b32e62`、RF-019/020/021/022/025、DOC-001 #128 `0228741`、DOC-002 #144 `bb5fb31`、WIP-001 #133 `902297b`、SV-001 #131 `fed75d5`、SV-002 #143 `1b46bb5`、CI #140/#142；在途 RF-027 未合并；PR #149 为 draft C0 未合并；C0 fonts/schema 待 root 授权；#1297 旧 inline workflows 仍临时生效）
口径：只记录已在 `origin/main` 实现并有可复现证据或明确验证边界的能力；未实现、未验证与已知缺口单列。产品目标与验收定义见 [`docs/design/product/README.md`](design/product/README.md)、[`requirements.md`](design/product/requirements.md)、[`solution-design.md`](design/product/solution-design.md)、[`delivery-plan.md`](design/product/delivery-plan.md)、[`golden-acceptance.md`](design/product/golden-acceptance.md)。

## 1. 当前已实现且已验证

| 能力 | 现状 | 证据 |
| --- | --- | --- |
| YAML→PPTX 生成 | `pptforge doctor` / `validate` / `build` / `verify` / `review` / `check-visual` / `plan` / `generate` / `refine` 可用；`build` 确定性渲染，未知骨架/非法 spec 报错，不静默降级 | `src/pptforge/cli.py`、`examples/sample_spec.yaml`、`tests/test_smoke.py`、`tests/test_deck_brief.py` |
| 骨架库（11 个已注册） | `track` / `stat` / `topology` / `hero` / `split` / `table` / `chart` / `flow` / `matrix` / `cover` / `summary`；含原生可编辑表格（≤8 行、≤6 列）与原生图表、图片骨架；`flow` 3–5 步、`matrix` 4–6 条 2 列（越界/未知骨架显式报错）；`cover`/`summary` 为稀疏页优化用确定性骨架 | `src/pptforge/models.py:20`、`src/pptforge/engine/skeletons.py`、`tests/test_skeletons.py`、`tests/test_native_objects.py`、`tests/test_picture_skeletons.py`、`docs/design/skeleton-grammar-rf024.md`（RF-024 #138 `bd9c1a1`） |
| 静态质量门（ST001–ST006） | 字体名、投影级字号（下限 13pt）、元素越界、WCAG 对比度、文本溢出估算、文本框重叠 | `src/pptforge/gates/checks.py`、`tests/test_gates.py`、`tests/test_layout_fixes.py` |
| RF-025 字体别名合规 | ST001 将微软雅黑合法别名（`Microsoft YaHei UI`、`微软雅黑`，忽略大小写并折叠空白）视为合规；`Arial`/`Consolas` 等非雅黑字体仍报 ST001，Refine diagnose 共用同一判定 | PR #132（`418e962`）、`src/pptforge/gates/checks.py`、`tests/test_gates.py` |
| OOXML 包预检与轴 ID 修复 | OOXML001–004 / OOXML006–009（ZIP 完整性、必需部件、关系、映射、大小/路径安全；当前无 OOXML005 规则）；渲染时修复图表轴 ID；`verify` 集成预检 | `src/pptforge/gates/ooxml.py`、`src/pptforge/engine/ooxml_fix.py`、`tests/test_ooxml.py` |
| 视觉门（VS001/VS002）与真实渲染 | 按页型分档阈值：内容页墨迹 ≥15% / 最大空白块 ≤28%，封面 2%/72%、分隔页 2%/70%、结论页 2%/60%；深底满版页豁免留白判定；`verify` 串起静态/OOXML 预检 → soffice→PDF→pdftoppm→视觉门 + 可选 SDK schema | `src/pptforge/gates/visual.py`、`src/pptforge/engine/verify.py`、`tests/test_visual.py`、`tests/test_verify.py`、`docs/verification.md`、`docs/design/render-verification.md` §1/§2/§3/§6/§7 |
| 真实渲染验证证据 | `examples/sample_spec.yaml` 6 页生成路径真实渲染视觉门通过；逐页回看无溢出/重叠/异常留白（记录含环境 `soffice` 7.3.3.2 与本机微软雅黑） | `docs/design/render-verification.md` §1、`docs/design/refine-e2e-verification.md` |
| Refine v1 主链路 | `pptforge refine diagnose / plan / transform / normalize / rewrite`；源文件只读、模板优先于源稿/默认主题、模板/母版/版式继承、交付包（`optimized.pptx` + `report.json` + `content-map.json`，`--preview` 出 before/after）、失败路径不产出假成功 | `src/pptforge/cli.py`、`src/pptforge/refine/**`、`tests/test_refine_*.py`、`docs/design/refine-v1-architecture.md` |
| Refine 内容模式 | `verbatim` 保真重建（默认）；`normalize` 确定性规范化（确认报告 + sha/before/受保护项校验后才可应用）；`rewrite` 结构化改写建议报告（`--replay` 离线或 `PPTFORGE_LLM_BASE_URL/API_KEY/MODEL`，默认不落地、暂未接入 `transform` 自动应用）；opt-in `--split-overflow-text` 段/句拆页（不安全情况回退 `needs_user`） | `src/pptforge/refine/{normalize,rewrite,text_split,cli}.py`、`tests/test_refine_normalize*.py`、`tests/test_refine_rewrite.py`、`tests/test_refine_text_split.py`、`docs/design/render-verification.md` §4 |
| RF-019 AUTO_SHAPE 保真 | 显式纯色填充/无填充、实线/无线条、旋转、调整值、名称与文本的 AUTO_SHAPE 原生重建；`sample.pptx` 复验 `preserved 51/51`、`unsupported 0`，真实渲染视觉门通过；复杂样式引用/渐变/特效/翻转/虚线/箭头显式 `RD002`，不冒充 preserved | PR #124、`tests/test_refine_autoshape.py`、`docs/design/render-verification.md` §2.2 |
| RF-020 表格/图片保真 | 表格合并单元格、列宽/行高比例、`tableStyleId` 与样式标志、表样式部件继承；图片裁切（`ST_Percentage`）、旋转、alt/名称；真实渲染前后像素差 2.269 / 1.33%，逐页回看一致；单元格字体/填充与图表详细样式仍为近似重建并在报告标注 | PR #125、`tests/test_refine_fidelity.py`、`docs/design/render-verification.md` §6 |
| RF-021 Refine optimize（opt-in） | `--strategy optimize`（默认仍 `preserve`）：初始范围仅 `content` 纯文本 4–5 条 → `track` 骨架；保留原文/数字/术语，统一微软雅黑/主题配色；不满足条件记 `OPT-001` 回退；仅支持 `verbatim`。真实渲染内容页墨迹 0.8%/空白 53.7% → 26.1%/24.3% | PR #126、`src/pptforge/refine/optimize.py`、`tests/test_refine_optimize.py`、`docs/design/render-verification.md` §7 |
| RF-023 p:style 保真 + 卡片/多栏 optimize（opt-in） | `--preserve-theme-shapes` 原生重建 `p:style` 主题引用 AUTO_SHAPE（lnRef/fillRef/effectRef/fontRef 与显式填充/线条/文本格式；不支持项显式标注）；`--strategy optimize --preserve-theme-shapes` 走 `preserve-layout` 覆盖卡片/多栏/封面/结论页（字体/字号/间距/对比度规范化、嵌套文本拆分、无法安全容纳回退 `OPT-001`）；默认 `strategy=preserve`、`preserve_theme_shapes=False` 与旧断言不变；私有 14 页稿本地验证视觉门 14/14，不入库 | PR #134（`bf8111c`）、`src/pptforge/refine/**`、`tests/test_refine_theme_shapes.py`、`tests/test_refine_layout_optimize.py`、`docs/design/render-verification.md` §9 |
| RF-026 稀疏 cover/summary optimize（opt-in） | 在 `--strategy optimize --preserve-theme-shapes` 下新增确定性稀疏 `cover`/`summary` 骨架与背景三态判定（纯色/复杂/未知），仅文本页可重排，无法安全处理显式 `OPT-001` 回退；不改视觉门阈值；`theme_card_audit_ugly.pptx` 4/4 视觉门通过但整稿仍含非文本页质量门问题 | PR #147（`6b32e62`）、`src/pptforge/engine/skeletons.py`、`src/pptforge/gates/background.py`、`tests/test_refine_sparse_pages_optimize.py`、`docs/design/rf-026-sparse-pages.md` |
| RF-022 Refine 交付级质量验证（opt-in） | `refine transform --verify-quality` 在 staging 跑静态门/OOXML/真实渲染视觉门，结果写入 `report.json.quality`；硬门失败抛错且 CLI rc=2、不产出交付产物（实测输出目录为空，无 `optimized.pptx`/`report.json`/暂存残留）；渲染工具缺失显式 `quality.render=unavailable` 且不阻断静态/OOXML；默认不启用 | PR #130（`7a9589e`）、`src/pptforge/refine/quality.py`、`tests/test_refine_quality.py`、`docs/design/render-verification.md` §8、`docs/design/product/golden-acceptance.md` §3.2/§6 |
| GEN-001 文档素材摄取 | `ingest_document(path)` → `DocumentContent`：md/txt/docx（zip+XML）/pdf（`pdftotext`）；章节/段落/表格/图片/来源定位、sanitize；损坏/空/超大显式报错；源文件只读 | PR #129（`bd153ac`）、`src/pptforge/io/**`、`tests/test_document_ingest.py`（含 `examples/product/source_docs/` 4 份素材） |
| GEN-002 规划与证据 | `plan_document` / `build_deck_brief` / `research_document`：`DeckBrief` + `ClaimCard` + `ProvenanceMap` + 受保护字段（数字/引用/术语/引文）+ gap；无 LLM 规则 fallback 与 `ReplayBackend` 离线确定性路径，损坏/篡改/引用错误显式失败 | PR #145（`662d08d`）、`src/pptforge/roles/planning.py`、`tests/test_gen002_planning.py`、`docs/design/gen-002-planning-provenance.md` |
| GEN-003 `plan`/`generate --from` 交付链路 | 主 CLI `pptforge plan --from` / `generate --from`；`generate` 交付包固定 `deck.pptx` + `brief.json` + `evidence.json` + `report.json`（`--preview` 增加 `preview/`，`--preview-dir` 独立目录）；静态/OOXML/真实渲染视觉门串联、Reviewer 确定性规则、原子提交/回滚、错误 rc=2 且不产假交付；默认规则 fallback（离线），`--replay` 走 Replay | PR #148（`e9f2abf`）、`src/pptforge/cli.py`、`src/pptforge/generate/**`、`tests/test_gen003_cli.py`、`docs/design/gen-003-cli-delivery.md` |
| GEN-004 模板/品牌与多画布 | `generate --template <pptx>`：模板主题色/字体策略/画布/母版版式优先级最高，安全继承或显式回退（`report.json.template` 记录来源/sha256/画布/版式/回退原因）；4:3、16:10、16:9、自定义 12×7 均验证；模板不安全/损坏/超大/只读冲突 rc=2；模板本身只读 | PR #151（`18ff949`）、`src/pptforge/generate/template.py`、`tests/test_gen004_template_delivery.py`、`docs/design/gen-004-template-delivery.md` |
| GEN-005 live LLM 端点评测 | 评测脚本与报告入库；实际 live 结果（诚实失败）：生产提示词 plan **4/4** schema 合法、generate **0/4（rc=2）**（Director 选到文档通路不支持的 `split`/`hero` 等骨架、table 无表格数据等，未到门禁/出片）；诊断约束骨架 prompt generate **2/4 rc=0** 全门禁通过，1 份视觉门边界失败（28.3% > 28%），1 份静态标题溢出；离线规则 fallback 对照 **4/4 rc=0**；生产+诊断共 50 次 live 调用 0 transport/0 JSON 解析失败，重试均来自严格受保护字段校验；凭据仅运行时读取，缺失时 `blocked_external` rc=3 不伪造；F1–F9 缺陷/边界只记录未修复 | PR #150（`3454acd`）、`examples/product/live_eval/run_live_eval.py`、`docs/reviews/live-eval-2026-12-25.md`、`docs/reviews/live-eval-README.md`、`tests/test_gen005_live_eval.py` |
| RF-018 非 PPT 独立图片格式能力评估 | 设计评估文档入库（独立图片→页面/骨架、PPT→PNG/PDF 导出、图表截图反向重建、格式矩阵与依赖评估）；**仅设计评估，未实现生产能力** | PR #146（`11bb1b9`）、`docs/design/image-formats.md` |
| Golden A/B 语料与验收证据 | SV-001/SV-002 已入库 4 份合成丑稿（3 通用 + `theme_card_audit_ugly.pptx` 脱敏等价合成）与 4 份素材（md/txt/docx/pdf），提供确定性生成脚本、验收定义与语料回归测试。**Golden A 尚未通过**：RF-023/RF-026 已合并，但 4 份丑稿在 RF-027 前仍被质量门阻断（实测 rc=2、输出目录为空无交付产物），待 RF-027 + 人评。**Golden B 技术门已通过**（4 份素材 rules fallback `generate --from --out --preview` 全部 rc=0、静态/OOXML/真实渲染视觉门全 passed、Reviewer critical=0、源 sha256 不变；详见 `golden-acceptance.md` §6.3/§7），但**技术门通过≠正式验收通过，人评签收表仍待人工填写**；逐页回看发现 `data_governance` P4 文本重叠与多处省略号截断，未作“可直接交付”结论 | PR #131（`fed75d5`）、PR #143（`1b46bb5`）、`examples/product/**`、`tests/test_golden_fixtures.py`、`docs/design/product/golden-acceptance.md` §6.2/§6.3/§7 |
| 文档事实来源与 WIP 审计 | DOC-001 建立 `docs/status.md` 单一事实来源并校正 README；DOC-002 同步到 `1b46bb5`；DOC-003 同步到 `3454acd` 并记录 Golden B 技术验收；WIP-001 只读审计本地 stale main WIP，未修改本地 WIP | PR #128（`0228741`）、PR #133（`902297b`）、PR #144（`bb5fb31`）、`docs/design/product/wip-audit.md`、`docs/design/product/delivery-plan.md` |
| 角色库与 Replay 闭环 | Director / Researcher / Designer / Reviewer / Pipeline 与 ReplayBackend 离线测试；Deck 级大纲冻结闭环脚本（Python API）；文档链路复用角色库 | `src/pptforge/roles/**`、`scripts/e2e_pipeline.py`、`scripts/e2e_deck_pipeline.py`、`scripts/e2e_deck_brief.py`、`tests/test_roles.py`、`tests/test_pipeline_loop.py`、`tests/test_deck_brief.py` |

补充验证边界：

- `pptforge build` 只负责渲染（含轴 ID 修复）；静态门与 OOXML 包预检在 `pptforge verify` / `bridge` 闭环或 `generate` 中执行，或按 `docs/verification.md` 单独调用；完整交付仍以 `verify` + 真实渲染逐个 PNG 回看为准。
- `pptforge verify <spec> -o <out.pptx> [--report <json>]`：`--report` 写出含 `ok/static_issues/visual_issues/pages[]/schema_status/schema_issues/notes` 的 JSON 验证报告（见 `src/pptforge/cli.py` 的 `--report` 选项与 `engine/verify.py` 的 `VerifyResult.summary`）；`--schema` 在校验器可用时运行 Open XML SDK，`--require-schema` 不可用时返回 2。
- Open XML SDK schema 校验需要外部校验器（`ooxml-validate` / `OOXMLValidatorCLI` / `PPTFORGE_OOXML_VALIDATOR`）；不可用时 `verify --schema` 显式记 `unavailable`，`--require-schema` 退出码 2，不冒充通过。
- 完整验证脚本入口为仓库已有 `scripts/verify.sh`（见 `docs/verification.md`）；live 评测记录与说明已统一落在 `docs/reviews/`（原 evals 目录停用）。

## 2. 未实现 / 未验证 / 已知缺口

| 项 | 事实 | 影响 / 关联 |
| --- | --- | --- |
| 主 CLI `inspect` / `mcp` | `src/pptforge/cli.py` 现有子命令为 `doctor / build / verify / validate / review / check-visual / plan / generate / refine`；`inspect`、`mcp` **不存在**，也没有 stdio MCP 工具集 | 不属于当前双场景闭环；README 旧声明已删除；后续卡再评估 |
| 在途项与 C0 开放 PR（未合并不计入 main 能力） | **RF-027**（表格/图表/图片原生内容页 optimize）在途未合并；PR #149 为 draft C0（CI workflow 迁移）未合并；C0 fonts-noto-cjk / Open XML SDK schema 仍待 root 授权；上游 collector 401（issue #1297）未修复前旧 inline workflows（#142）仍临时生效 | 见 §4 与 `delivery-plan.md`；本表不把在途/草稿 PR 计作已实现，也不把 #149 当作已合并 |
| Golden A 验收 | **尚未通过**：RF-023（`bf8111c`）与 RF-026（`6b32e62`）已合并，但在 `3454acd` 上对 4 份 SV 丑稿执行 `refine transform --strategy optimize --preserve-theme-shapes --verify-quality` 实测 **4/4 rc=2**（quarterly/market/product 视觉门 P4–P6 空页/留白失败；`theme_card_audit_ugly.pptx` 静态门 P3 非雅黑/低字号失败；均无交付产物、输出目录为空）；表格/图表/图片原生内容页重排待 RF-027；人评未签 | RF-027（in_progress）+ 合并后重跑 4 份丑稿、逐页回看与人工评分；不宣称通过 |
| Golden B 正式验收 | **技术门通过、正式验收未通过**：4 份 `source_docs` 在 `3454acd` 干净 venv 用 rules fallback `generate --from --out --preview` 全部 rc=0、静态/OOXML/真实渲染视觉门全 passed、Reviewer critical=0（`golden-acceptance.md` §6.3）；但人评签收表未填写，逐页回看发现 `data_governance_policy_note.pdf` P4 文本视觉重叠（静态/视觉门未捕获）与多处省略号截断；GEN-005 live 生产提示词 generate 0/4（骨架契约不一致等 F1–F9，记录于 `docs/reviews/live-eval-2026-12-25.md`） | 需人工签收；RF-027 不阻塞 Golden B 技术证据，但视觉重叠/截断与 live 缺陷应开后续卡；不把技术门通过写成正式验收通过 |
| Refine optimize 边界与默认策略 | 默认仍 `strategy=preserve`、`preserve_theme_shapes=False`；opt-in `--preserve-theme-shapes` 覆盖 p:style 保真与卡片/多栏/稀疏 cover/summary 重排；表格/图表/图片等非文本内容页的原生 optimize、默认策略迁移评估仍待 RF-027/后续确认；`section` 页重排未覆盖；仅支持 `verbatim` 内容模式 | RF-027 在途；默认迁移未获产品确认前不改默认 |
| live LLM 生成能力边界 | GEN-005 已实际跑 live 并诚实记录失败：生产提示词 Director 暴露全部骨架而文档通路只支持 `table/track/stat/topology`，导致 generate 0/4 rc=2；诊断约束 skeleton 后 2/4 通过，但仍有视觉门边界（28.3%）、长标题静态溢出、principles 被渲染为元指令、table 缺表数据、非确定性/attempts 可观测性等 F1–F9 问题；规则 fallback 对照 4/4 通过 | 缺陷/边界已记录未修复；后续卡收敛文档通路可选骨架、规划阶段校验 table 数据、前置内容密度/标题长度约束等；不把诊断实验当作生产提示词结果 |
| `rewrite` 落地 | `refine rewrite` 仅产出建议报告；未接入 `transform` 自动应用/审批应用 | 后续卡片；当前用 normalize 已确认报告应用 |
| CI 工作流与 C0（fonts-noto-cjk / OOXML schema） | PR #127 曾迁移 thin-caller；PR #140（`4020a89`）固定 change-harness ref 修复 415 artifact download 并分类 examples 为 R1；PR #142（`9851dcc`）因上游 collector 401 重定向 bug（issue #1297）临时恢复旧 inline workflows（当前 main 状态）；PR #149（draft）迁移到最新 change-harness templates，尚未合并、不当作已合并；CI 当前 `render-preview` 只安装 `libreoffice-impress poppler-utils`、`continue-on-error` 非阻断，**未安装 fonts-noto-cjk**；CI 未接线 Open XML SDK schema 校验（仅 Python OOXML 包预检）；PR #121（`close-ticket` 按分支限定）已合并；字体/schema 仍待 root 授权核实后写实 | C0-BATCH（blocked_root）；不得把 CI 渲染当作字体一致性的充分证据；待 #1297 修复后再评估 thin-caller/#149 合并 |
| 其他明确缺口 | 场景 A 的 optimize 真实渲染目前仅有 RF-021 合成 3 页 fixture、RF-022 `sample.pptx` 与 RF-023 私有 14 页本地验证（不入库）；SV 丑稿在 RF-027 前被质量门阻断；`refine diagnose` 的 ST004/VS001/VS002/RD001/RD006/RD007 按只读 IR 边界标记 `not_evaluated`（模板/渲染由 plan/transform/verify 环节评估）；`data_governance` P4 视觉重叠未被现有静态/视觉门捕获；模板不绑定占位符几何、不自动生成 section、文档规则规划仍不产 chart 页 | 如实记录，不当作已覆盖；见 `golden-acceptance.md` §6.3/§6.4/§7 与 `gen-004-template-delivery.md` §11 |

## 3. 两条目标场景 Golden 验收定义

“可直接面向用户交付”的硬定义见 [`docs/design/product/README.md`](design/product/README.md)：内容保真、原生可编辑、结构硬门 critical=0、真实渲染视觉门通过并逐页回看、交付包完整且失败路径不产假成功、可复现；视觉审美最终保留人工确认。以下 Golden 验收均需记录命令、产物、门禁指标、逐页回看与人工评分。

### 场景 A：优化已有 PPT

流程：3 份真实“丑” PPT（`.pptx`，含手工坏稿/自产稿）→ `refine diagnose` → `refine plan --strategy optimize` → `refine transform --strategy optimize` → 静态/OOXML/视觉硬门 + 真实渲染逐页回看 + 人评。

验收定义：
- 3/3 份产出完整交付包（`optimized.pptx`、`report.json`、`content-map.json`、before/after 预览），源文件只读不变。
- 每份输出静态门 critical=0、OOXML 包预检通过；可用环境中 `verify --schema` 的 schema 状态为 `passed`，不可用则如实标注；真实渲染视觉门按页型分档通过。
- 内容/数字/术语/表格/图表/图片/备注无静默丢失；无法处理项显式进入 `needs_user`/`unsupported`/回退报告；不达标样例被阻断并给出原因。
- 逐页多模态/人工回看无溢出、重叠、阴影残留与异常留白；人工评分每份为“可直接交付”或“需小改”（出现“不可用”即不通过，记录根因并回归修复）。

当前状态：**尚未通过**。语料：SV-001（PR #131 `fed75d5`）与 SV-002（PR #143 `1b46bb5`）提供 4 份合成丑稿；RF-022（`7a9589e`）提供 `--verify-quality` 阻断；RF-023（`bf8111c`）与 RF-026（`6b32e62`）已合并，新增 `--preserve-theme-shapes` 与 `preserve-layout`/稀疏 cover/summary optimize（默认仍 preserve）。实测 `3454acd` 上 4 份丑稿在 `--strategy optimize --preserve-theme-shapes --verify-quality` 下仍 **4/4 rc=2 阻断**（视觉门/静态门失败，无交付产物），因为表格/图表/图片等原生内容页重排尚未实现（RF-027 在途）；RF-027 合并后再重跑 4 份丑稿、逐页回看与人工评分。

### 场景 B：文档素材生成新 PPT

流程：3 份真实素材（覆盖 `md` / `docx` / `pdf`）→ 摄取 `DocumentContent` → 大纲/证据规划（`DeckBrief` + `ProvenanceMap`，离线 Replay/规则 fallback）→ 骨架引擎出片 → 静态/OOXML/视觉硬门 + 真实渲染逐页回看 + 人评。

验收定义：
- 3 份素材均可复现解析（章节/段落/表格/图片/来源定位），不可解析/加密/超大文件显式报错；外部文本先 sanitize。
- 大纲与证据：关键主张可追溯到素材定位；数字/引用/专有名词受保护；素材未支持的主张标记 gap/降级，不编造；未知骨架报错不静默降级。
- 产出原生可编辑 `deck.pptx` + 交付包（大纲/证据/覆盖/门禁报告 + 可选预览）；静态门 critical=0、OOXML 包预检通过、真实渲染视觉门按页型通过、逐页回看无溢出/重叠/异常留白；失败路径无假产物。
- 人工评分每份为“可直接交付”或“需小改”（出现“不可用”即不通过）。

当前状态：**技术门已通过，正式验收尚未通过（人评未签）**。GEN-001（`bd153ac`）、GEN-002（`662d08d`）、GEN-003（`e9f2abf`）、GEN-004（`18ff949`）已合并，`pptforge plan --from` / `generate --from`（含 `--template` 多画布，规则 fallback 离线）可用。在 `3454acd` 干净 venv 对 `examples/product/source_docs/` 4 份素材复跑 `generate --from <doc> --out <dir> --preview`：**4/4 rc=0**，静态/OOXML/真实渲染视觉门全 passed，Reviewer critical=0，源文件 sha256 不变（见 `golden-acceptance.md` §6.3）；但**技术门通过≠正式验收通过**：逐页回看发现 `data_governance` P4 标题/描述视觉重叠与多处省略号截断，人评签收表仍为空。GEN-005 live 评测报告见 `docs/reviews/live-eval-2026-12-25.md`：生产提示词 plan 4/4 合法但 generate 0/4（骨架契约问题），诊断约束骨架 2/4 通过，规则 fallback 4/4 通过；不把 live 结果说成通过。

## 4. 下一步队列

主线：**RF-027（in_progress，未合并）→ 4 份 SV 丑稿重跑 Golden A + 人评**；并行推进 **Golden B 人评签收**（技术证据已就绪，人评未签）。C0（fonts-noto-cjk / Open XML SDK schema）仍 `blocked_root`；PR #149 为 draft C0 未合并；CI thin-caller 待上游 collector 401（issue #1297）修复后再评估，当前保留临时旧 inline workflows。

- **RF-027**（in_progress，未合并）：优化原生表格/图表/图片等非文本内容页（Golden A 当前阻断项）；合并后按 `golden-acceptance.md` §3 重跑 4 份丑稿、静态/OOXML/视觉门、逐页回看并提交人评。
- **Golden B 人评**：按 `golden-acceptance.md` §5 签收表人工填写 4 份 rules fallback 产物；处理/登记 `data_governance` P4 视觉重叠与省略号截断，决定是否“需小改”；不得以技术门绿替代签收。
- **live 评测后续缺陷卡**：GEN-005 报告 F1（Director prompt 骨架与交付通路不一致）、F2（table 缺表数据晚失败）、F3（稀疏页视觉门边界）、F4（长标题 cover 溢出）、F5（principles 被渲染为元指令）、F7（attempts 只记 Researcher）与 F9（非确定性）按后续卡评估修复。
- **C0-BATCH**（blocked_root）：fonts-noto-cjk、Open XML SDK schema 接线、workflow 修复；#149 draft 未合并前不计入能力，待 root 授权后写实并同步本文。
- **其他**：`rewrite` 接入审批应用；`inspect`/`mcp` 未实现；RF-018 仅设计评估，后续实现卡按 `docs/design/image-formats.md` 评估。

## 5. 相关文档

- 验证方案：[`docs/verification.md`](verification.md)（含 `scripts/verify.sh`）
- OOXML schema 校验：[`docs/ooxml-schema-validation.md`](ooxml-schema-validation.md)
- 真实渲染验证记录：[`docs/design/render-verification.md`](design/render-verification.md)（含 RF-023 §9）
- Refine E2E 验收：[`docs/design/refine-e2e-verification.md`](design/refine-e2e-verification.md)
- GEN-002 规划/证据设计：[`docs/design/gen-002-planning-provenance.md`](design/gen-002-planning-provenance.md)
- GEN-003 CLI/交付包设计：[`docs/design/gen-003-cli-delivery.md`](design/gen-003-cli-delivery.md)
- GEN-004 模板/多画布设计：[`docs/design/gen-004-template-delivery.md`](design/gen-004-template-delivery.md)
- RF-024 骨架语法：[`docs/design/skeleton-grammar-rf024.md`](design/skeleton-grammar-rf024.md)
- RF-026 稀疏页优化：[`docs/design/rf-026-sparse-pages.md`](design/rf-026-sparse-pages.md)
- RF-018 图片格式评估：[`docs/design/image-formats.md`](design/image-formats.md)
- GEN-005 live 评测报告：[`docs/reviews/live-eval-2026-12-25.md`](reviews/live-eval-2026-12-25.md)／说明：[`docs/reviews/live-eval-README.md`](reviews/live-eval-README.md)
- Golden 验收证据与基线：[`docs/design/product/golden-acceptance.md`](design/product/golden-acceptance.md)
- 本地 stale main WIP 审计：[`docs/design/product/wip-audit.md`](design/product/wip-audit.md)
- 产品需求 / 方案 / 交付计划：[`docs/design/product/README.md`](design/product/README.md)
