# WIP-001：本地 stale main WIP 只读审计

状态：done（2026-12-24，WIP-001）
审计基线：`origin/main` `7a9589e`（含 RF-019/020/021/022、DOC-001；审计时 GEN-001 尚未合入，`src/pptforge/io/` 仍只有空 `__init__.py`）
基线说明：本 PR 验证/合并期间 `origin/main` 前进到 `418e962`（RF-025，门禁/theme 改动），不改变本审计对象与结论；文中“与 origin 一致/取代”均指 `7a9589e` 基线，移植前需对最新 main 复核。
被审对象：主工作目录本地 stale `main`（HEAD `23be8d2`，停在 PR #65 附近）；`git status --porcelain` 共 **67 项**（25 项已跟踪修改 + 42 项未跟踪）

> **只读声明**：本审计仅执行只读命令（`git status --porcelain`、`git diff`、直接读取文件、只读对比 origin/main），未修改、删除、commit、stash 本地 WIP；审计前后本地 `git status --porcelain` 均为 67 项且指纹一致；本 PR 仅改 `docs/design/product/wip-audit.md` 与 `docs/design/product/delivery-plan.md`（WIP-001 状态）。本文按模块归类并脱敏，不摘录可能的敏感/内部原文，也不把 WIP 草稿当作已批准实现。

## 1. 方法与判定口径

- 将 67 项按模块归并，逐项与 `origin/main` 同名文件/对应能力做只读比对（文件相同性、差异范围、接口与依赖冲突）。
- 运行证据：本地 WIP 未执行测试；WIP 的测试依赖 WIP 自身的接口、依赖与文档结构，不能把“WIP 测试通过”当作 `origin/main` 可移植证据。任何移植都必须在新分支重跑干净 venv 与针对性测试。
- 判定口径：
  - **已并入/无需移植**：`origin/main` 已有相同或更新实现（含同名文件完全一致）。
  - **可移植（小卡）**：思路独立、无新增依赖或仅用现有依赖，冲突可控，补测试后可单独 PR。
  - **需重做**：思路有价值但接口/依赖/产品契约与 origin/main 不同，必须按 origin 架构重写并补验收。
  - **仅作设计参考**：保留为后续卡片输入，不直接落代码。
  - **过时/废弃建议**：与 origin/main 冲突、被 origin 更新实现取代，或属于内部运营状态，不建议移植。

## 2. 分类清单（67 项归并）

数量构成：已跟踪修改 25 项；未跟踪 42 项 = 工具状态 3 个目录 + docs 8 项 + examples 2 项 + scripts 1 项 + src 13 项 + tests 15 项。

| 类别（代表路径） | WIP 内容摘要 | 对应需求 / 卡片 | 与 origin/main 差异与冲突风险 | 建议 |
| --- | --- | --- | --- | --- |
| **CLI 命令** `src/pptforge/cli.py` | 基于旧 #65 扩展：`build` 默认过静态/OOXML 门并加 `--allow-gate-failure`；`verify`；`review --with-llm`；`plan`/`generate`（仅 topic/LLM）；`inspect`；`mcp` | GEN-002/GEN-003、inspect/mcp、REQ-B5 | **高风险**：origin 现为 778 行并含 `refine` 子命令与 `verify --schema/--report`；WIP 仅 521 行且无 refine。`plan/generate` 只接 LLM+topic，无 `--from`、`DocumentContent`、`--replay`、证据/覆盖报告；`generate --visual` 失败会留下已写 PPTX/报告，未做原子 staging/回滚 | **需重做**：不整文件移植；`plan/generate` 仅作 GEN-003a 设计参考；`inspect`/`mcp` 走独立新卡；`build` 默认门禁与 `--allow-gate-failure` 属产品行为变更，另开决策 |
| **io** `src/pptforge/io/inspect.py`、`src/pptforge/io/edit.py`（origin 的 `io/` 为空实现） | `inspect.py`（96 行）只读抽取幻灯片/形状/文本/备注/表格/图表并跑静态+OOXML 诊断；`edit.py`（72 行）按页/形状做保留 run 格式的文本替换，同路径写 `.bak` | inspect/MCP、REQ-B5；`edit` 关联未来 normalize/rewrite 落地 | 无 origin 对应实现，但接口需适配：origin 的 `GateReport` 只有 `issues` 字符串，WIP `diagnose_pptx` 依赖 `Finding.phase` 字段；`inspect` 直接用 python-pptx 打开，未先做 OOXML 包/大小预检，未递归组合形状；`edit` 仅顶层形状/单 run，非原子写、失败可能损坏目标文件 | **需重做后移植**：`inspect.py` 先做包预检、适配 origin 门报告、支持组合与错误码，纳入 INSPECT-MCP-001；`edit.py` **仅作设计参考**（低优先级，若做需原子写+回滚+跨 run/组合测试） |
| **connectors** `src/pptforge/connectors/mcp.py` | 最小 stdio MCP（2024-11-05 风格 JSON-RPC）暴露 inspect/diagnose/build/verify 四个工具；stdlib 实现，异常返回 `isError` | MCP/inspect、REQ-B5 | 无 origin 对应实现；依赖 WIP 的 `io.inspect`/旧 `verify` 返回结构；**安全缺口**：接受任意本地路径读写、无路径 allowlist/租户隔离、无消息大小上限、无鉴权/工具权限边界、无真实 MCP 客户端集成测试 | **需安全加固后移植**：纳入 INSPECT-MCP-001（Stage 2）；先声明部署边界/受限根目录/大小上限/只读默认，补协议与真实客户端测试 |
| **roles** `roles/{__init__,designer,director,llm,pipeline,researcher,reviewer,schemas}.py` | Pydantic dataclass 契约 + `DesignerResponse`/`ResearcherResponse`；`complete_validated` 结构化校验/反馈重试、OpenAI 兼容 `json_schema` strict → JSON mode → 普通回退、429/5xx/网络退避；Director/Researcher/Designer/Reviewer prompt `sanitize_text`；LLM Designer；warning 可修复项触发 repair；截断含省略号修正；content 页码修正；Deck 级 RV008；`SEM-*` 语义命名空间；RV009/RV010；最多 5 张主张卡；RV003 用 `validate_image` | GEN-002/GEN-003/GEN-005、REQ-B2/B3/B8、REQ-C3 | **中高风险**：origin 仍是手写 dataclass、基础 LLM 适配器、`Reviewer(None)`、content 页码恒 P1（`_run_content_plan`）、语义 finding 可原样透传任意 code（含确定性码）；WIP 修复了这些但新增 `pydantic`/`tenacity` 依赖（C0 审批）并改公共契约（models/schemas/REVIEW 规则表），会与 origin 测试（如 content 无骨架仍回退基础版式）冲突 | **拆分移植/需重做**：sanitize、repair/页码/SEM 命名空间/RV009-10/主张卡上限/图片校验等无新依赖修复可拆小卡；结构化 LLM 与 Pydantic 契约先走 C0-DEP-001；GEN-002 只复用其结构化校验/证据卡/保护字段思路，必须补 `DocumentContent` 来源与 `ProvenanceMap` |
| **models / theme** `models.py`、`theme.py` | WIP models：Pydantic dataclass、content 必须骨架、容量/空条目校验、图片可解码校验、spec 相对图片路径解析、table/chart 基础校验；theme 改动 | REQ-B2/B4、GEN-002/GEN-004 | 审计基线 `7a9589e` 下 `theme.py` 与 origin **逐字节一致**（无需移植；origin 后续 RF-025 继续演进 theme，仍不移植 WIP theme）。origin models 是 dataclass 且已有更严格的 table/chart 上限（列/单元格/图表类别等）与 RF-021 相关约束；WIP 版本在这些上限上更弱，整文件替换会回归；content 无骨架在 origin 有显式回退测试 | **主题无需移植；models 仅选择性重做**：保留 origin 现有 table/chart 上限，再把容量/图片校验/相对路径/content 契约作为独立卡片合入；content 必须骨架与 origin 回退测试冲突，需产品/契约决策 |
| **engine** `engine/{preview,shapes,text_metrics,theme_xml,verify,bridge,renderer,skeletons}.py` | `preview/shapes/text_metrics/theme_xml` 为 WIP 未跟踪新文件；`verify/bridge/renderer/skeletons` 修改 | REQ-B4/C2、RF-019..022 | `preview.py`、`shapes.py`、`text_metrics.py`、`theme_xml.py` 与 origin **逐字节一致**（已并入）。origin 的 `verify` 更新（schema/status/summary/report）、`bridge` 合并静态+OOXML、`renderer` 含 `append_page` 与 summary 布局、`skeletons` 含 RF-021 `TRACK_LAYOUT`/容量与适配；WIP 对应文件是较早版本 | **已并入/过时**：不移植 WIP `verify/bridge/renderer/skeletons` 整文件；仅 `bridge` 的“结构化 findings 合并”思路并入 FINDINGS-001 评估 |
| **gates** `gates/checks.py`、`gates/visual.py`、`gates/ooxml.py` | checks：表格单元格字体/字号、无背景矩形时按白底做对比度、字体名检查严格要求全部字体槽一致、文本测量、结构化 Finding；visual：显式 `min_ink/max_empty` 优先于 role 分档、VS001/VS002 Finding；ooxml：结构化 Finding | REQ-C2、REQ-B6、REVIEW 硬门码表 | origin gates 已更新 OOXML 安全校验（百分号解码与 `#` 片段、重复成员、大小/路径边界）但 `GateReport` 仅 `issues` 字符串、无表格单元格检查/白底兜底/显式阈值覆盖；WIP ooxml 反而缺少 origin 的 `unquote`/重复成员检查。**WIP 整文件替换 origin 会回归安全校验** | **部分可移植**：把 checks/visual 的 WIP-only 硬化点拆 GATE-001 小卡（配测试）；`gates/ooxml.py` 整文件**过时**，只把结构化 Finding 需求交 FINDINGS-001，保留 origin 现有 ooxml 校验 |
| **新增基础模块** `security.py`、`assets.py`、`findings.py`、`contracts.py` | `security.py`：`sanitize_text`、`ensure_within`；`assets.py`：`validate_image`、`LocalAssetProvider`；`findings.py`：统一 Finding（code/severity/target/message/fix/repairable/evidence/phase/meta）；`contracts.py`：Pydantic JSON Schema 导出与 strict 规整 | REQ-C3、REQ-B4、REQ-C2、GEN-002 | 均无 origin 对应实现。`security.py`/`assets.py` 仅用标准库 + 已声明 Pillow，低风险；`findings.py` 触及 `GateReport`/`VisualReport`/`verify`/`bridge`/reviewer 公共接口，与 origin RF-022 质量报告及 REVIEW.md 规则表冲突面大；`contracts.py` 依赖 `pydantic`（C0） | **security/assets 优先可移植**（SEC-001）；**findings 需重做/单卡设计**（FINDINGS-001，先设计后增量落）；**contracts 并入 C0-DEP-001 决策** |
| **tests（修改 2 + 未跟踪 15）** | 修改：`test_gates.py`（表格单元格/白底对比度/结构化 Finding）、`test_skeletons.py`（全骨架跨画布压力、content 必须骨架、容量/RV010）；未跟踪：`test_cli`、`test_closed_loop`、`test_contracts`、`test_dependency_declarations`、`test_designer_llm`、`test_docs_contract`、`test_examples`、`test_inspect_mcp`、`test_layout_fixes`、`test_llm_structured`、`test_ooxml`、`test_overnight_tick`、`test_preview`、`test_security`、`test_visual_constants` | 各卡验收、REQ-C2/C4 | `test_preview.py` 与 origin **完全一致**（已并入）；`test_layout_fixes.py`/`test_ooxml.py` 在 origin 已有更新版本，WIP 版本断言的是 WIP findings/旧行为，直接替换会冲突；`test_skeletons.py` 的“content 无骨架必须报错”与 origin 回退测试相反；`test_docs_contract.py` 依赖 origin 不存在的 `docs/adr/`、`docs/architecture.md`；`test_llm_structured`/`test_designer_llm` 依赖 Pydantic/tenacity/WIP CLI；`test_overnight_tick.py` 属内部运维工具 | **选择性移植**：随对应代码卡迁移 `test_security`、`test_closed_loop`（子集）、`test_gates` 追加、`test_inspect_mcp`（加固后）、`test_dependency_declarations`（裁剪映射为现有依赖）、`test_visual_constants`（origin 扫描 0 处硬编码 hex/Pt/min_size，需实跑确认）；`test_cli`/`test_contracts`/`test_designer_llm`/`test_llm_structured` 仅作 GEN-003a/002/005 设计参考；`test_docs_contract`/`test_overnight_tick` 不移植 |
| **docs** `README.md`、`DESIGN.md`、`REVIEW.md`、`WORKFLOW.md`、`docs/{adr,agent-collaboration,architecture,evals,overnight,roadmap,security,status}` | 修改 4 份根文档；未跟踪 ADR 0001–0005、协同协议、架构、路线图、安全基线、eval 说明、旧状态页；`docs/overnight/` 含 backlog/journal/state/handoff/refine-loop 等运营记录 | REQ-C1、GEN 卡片设计输入 | WIP README/REVIEW/WORKFLOW/DESIGN 声称 `plan/generate/inspect/mcp` 已实现、测试数等与 origin DOC-001 真实性收口冲突；WIP `docs/status.md` 是旧版（55 行），已被 origin `docs/status.md`（单一事实来源，基线 `12fee16`）取代；ADR 标记“已接受”仅是 WIP 自述，无 origin/人工批准；`docs/overnight` 是内部运行态，且 origin `delivery-plan.md` 仍引用其 `refine-loop.md`（origin 无此文件） | **WIP 文档整体废弃/不移植**；ADR/architecture/security/evals 仅作设计参考（若采用必须另走 ADR/治理审批，不得把“已接受”当授权）；`docs/overnight` 属内部运营数据，**禁止提交**；`delivery-plan` 的失效引用另开 docs 清理卡 |
| **examples / scripts / 配置** `examples/all_skeletons.yaml`、`examples/assets/`、`scripts/overnight_tick.py`、`scripts/verify.sh`、`pyproject.toml`、`.gitignore` | `all_skeletons.yaml` 覆盖 cover+七骨架+summary，`assets/demo.png` 为占位图；`overnight_tick.py`（1341 行）为夜间状态机；`verify.sh` 增加解释器探测与 `--skip-visual` 下仍跑 e2e 静态出片；pyproject 新增 `pydantic>=2.7,<3`、`tenacity>=8.2`；`.gitignore` 加 `.overnight/` | REQ-B4/REQ-C4、C0、GEN-003a | `all_skeletons.yaml` 依赖 WIP 的图片相对路径解析才能测试通过；`demo.png` **来源/许可不明**，不得未核验入库；`verify.sh` 的 `has_dev_tools` 检查含 `pydantic`，无法直接用于 origin，且脚本改动需按治理路径审查；`pyproject.toml` 属 C0 依赖变更，WIP 未经 root 审批，WIP 文档自述也未做 CVE 审计；`overnight_tick.py` 是内部运维，不是产品能力 | 示例可作**候选回归 fixture**（替换/核验图片许可并适配 origin 相对路径后再移植）；`verify.sh` 仅参考离线自检思路（不本卡改脚本）；**pyproject 改动不得直接应用**，走 C0-DEP-001；`overnight_tick.py`/`.overnight` **废弃建议**（不移植） |
| **工具/状态目录** `.kilo/`、`.comind/`、`.change-harness/state/` | 本地 agent 配置/计划/worktree 元数据、定时任务租约、reviewer 测试状态等（合计约 42MB/16KB/8KB） | 无（内部工具链状态） | 非产品资产；可能含内部路径/配置/运行态；WIP `.gitignore` 未覆盖它们 | **禁止移植/提交**；保持本地只读，任何卡都不得 `git add` 这些目录 |

## 3. 可移植清单与建议新卡

> 以下为新卡建议，供后续排期；本 PR 不改 `delivery-plan.md` 的其他卡片。每张卡仍需独立 PR、干净 venv 验证与评审闭环。

### 3.1 可直接拆小卡移植（低/中风险，无需新增依赖）

| 建议卡 | 来源 WIP 资产 | 内容与验收要点 | 风险/前置 |
| --- | --- | --- | --- |
| **SEC-001** 输入 sanitize 与本地资产安全 | `security.py`、`assets.py`、`tests/test_security.py` | 移植 `sanitize_text`、`ensure_within`、`validate_image`、`LocalAssetProvider` 与越界/非法图片/控制字符/截断测试；接入后续 GEN-001/GEN-002 的 prompt 与配图链路前先独立落库 | 无新依赖（stdlib+Pillow）；补 decompression-bomb/symlink 测试；`sanitize_text` 只是输入卫生，不能宣称完整防提示注入 |
| **GATE-001** 静态/视觉门硬化 | `gates/checks.py` 的 WIP-only 差异、`gates/visual.py` 阈值覆盖、`tests/test_gates.py` 追加、`test_layout_fixes.py` 的显式阈值用例 | 表格单元格字体/字号纳入门禁；无背景矩形时按白底做对比度兜底；字体名严格要求所有字体槽一致；文本溢出用现有 `engine/text_metrics.py` 度量；`analyze` 显式阈值优先于 role 分档；保持 origin `GateReport` 现有 `issues` 接口（除非 FINDINGS-001 已批准） | 不改 `gates/ooxml.py`（保留 origin 的安全检查）；补回归避免对现有样例误报 |
| **ROLES-FIX-001** 闭环/评审契约修复 | `roles/{designer,pipeline,reviewer,schemas}.py` 的无依赖修复 + `test_closed_loop.py` 子集、`test_contracts.py` 子集 | 修复截断含省略号导致仍超限；可确定性修复 warning 触发 repair 并复验；content 页码使用真实页号；语义 finding 强制 `SEM-*` 命名空间且最高 warning；RV003 图片可解码校验；RV009/RV010 未知骨架/容量；主张卡上限 5；移除 Pipeline 实例状态 | 需决策 `content` 是否必须骨架（与 origin `test_no_skeleton_falls_back_to_content` 冲突，建议单独 ADR/契约确认）；REVIEW.md 规则表同步；无 Pydantic 依赖的子集先落 |
| **TEST-GOV-001** 依赖声明/视觉常量治理测试 | `tests/test_dependency_declarations.py`、`tests/test_visual_constants.py` | 依赖声明 AST 审计（映射裁剪为 origin 当前 `python-pptx`/`PyYAML`/`Pillow`）；视觉常量扫描（色值仅在 theme、骨架字号走 theme token）；作为治理回归 | 只改 tests；需在 origin 实跑确认 `test_visual_constants` 通过（只读扫描显示当前 0 处硬编码 hex/Pt/min_size 字面量） |

### 3.2 需重做/先决策（GEN-002 / GEN-003 相关）

| 建议卡 | 来源 WIP 资产 | 内容与验收要点 | 风险/前置 |
| --- | --- | --- | --- |
| **GEN-003a** Generate CLI 交付包契约与原子写/Replay 骨架（建议新增） | `cli.py` 的 `cmd_plan`/`_report_payload`/`cmd_generate` 概念、`tests/test_designer_llm.py` 的 Replay 注入方式 | 在 GEN-003 内先落可独立验收的 CLI 契约层：`--from`/`--out`/`--report`/`--preview-dir`/`--replay`；复用 origin `refine` 的 staging+原子提交/回滚模式；交付包（pptx+brief/evidence/report+可选预览）；硬门失败阻断且 **rc=2 无假产物**；统一错误语义与 Replay 离线测试 | 依赖 GEN-001/002 的 `DocumentContent`/`DeckBrief`/证据接口；**不要复制** WIP topic-only、LLM-only 的 `cmd_plan/cmd_generate`；WIP `generate --visual` 失败留产物是反例 |
| **GEN-002（现有卡吸收）** 素材大纲/证据规划 | roles 结构化思路：`DeckBrief` 冻结、`ResearcherResponse` 校验、最多主张卡、schema 重试/sanitize | 必须新增 `DocumentContent` → `DeckBrief` 来源引用、claim→来源定位 `ProvenanceMap`、数字/引用/专有名词保护、gap 标记、无 LLM 规则 fallback 与 Replay 回归；不要把 WIP 的 topic-only Director/Pipeline 直接当文档规划 | 结构化 LLM 的 `complete_validated`/`contracts` 依赖 pydantic+tenacity，需先过 C0-DEP-001；规则 fallback 应可纯标准库离线测试 |
| **C0-DEP-001** 结构化 LLM 契约依赖决策（建议） | `pyproject.toml`、`contracts.py`、`roles/llm.py`、`tests/test_llm_structured.py`、`docs/adr/0002` | 二选一并留证：① 走 C0 引入 `pydantic>=2.7,<3`（MIT）+ `tenacity>=8.2`（Apache-2.0），补 license/CVE/冷却期/锁策略与 ADR；② 用标准库实现校验反馈重试与 JSON 约束。若选 ①，再移植 `complete_validated`/strict schema/重试与 fallback | WIP ADR-0002 “已接受”不是授权；WIP 自述未做 CVE 审计；`pyproject.toml` 属 C0；本卡未批准前不得添加依赖 |
| **FINDINGS-001** 统一 Finding/规则码（建议，先设计） | `findings.py`、`checks/visual/ooxml/bridge/verify` 的结构化 Finding 差异、`test_ooxml.py`/`test_layout_fixes.py` 相关断言 | 让静态/OOXML/视觉门输出带 `code/severity/target/message/fix/phase/meta` 的 Finding，同时保留 `issues` 兼容；同步 REVIEW.md 规则码表与 RF-022 `report.json.quality`；补每条规则正反例 | 与 origin RF-022/现有 `GateReport`/测试冲突面大；不要整文件替换 `gates/ooxml.py`（会丢 origin 的 unquote/重复成员安全检查）；建议先出设计 ADR/契约再增量实现 |
| **INSPECT-MCP-001** 只读 inspect 与 MCP 接入（建议，分阶段） | `io/inspect.py`、`connectors/mcp.py`、`tests/test_inspect_mcp.py`；`io/edit.py` 仅参考 | Stage 1：`pptforge inspect`（只读；先 OOXML 包/大小预检再 python-pptx；输出结构/备注/表格/图表 JSON；`--diagnose` 适配 origin 门报告；损坏文件 rc=2）；Stage 2：`pptforge mcp`（协议版本协商、工具 schema、真实 MCP 客户端契约测试；受限根目录/路径 allowlist、消息大小上限、默认只读、写工具显式 opt-in；同步安全文档）。`io/edit.py` 不随本卡强行落地 | 安全评审前置；不要直接暴露任意路径读写；`io/inspect.py` 需处理组合形状并避免绕过 RenderBackend 边界的架构争议（说明例外或复用 refine/extract 只读层） |

### 3.3 仅作设计参考 / 不移植

- **plan/generate 草稿**：`cmd_plan` 的 `DeckBrief` 冻结输出、`--structure`、`--deterministic-designer`、`--visual`、`--report` 与 `_report_payload` 结构可作 GEN-003a/GEN-002 参考；但缺 `--from`/文档摄取/证据溯源/规则 fallback/Replay CLI/原子交付，且依赖 Pydantic+tenacity，**不能直接移植**。
- **`io/edit.py`**：保留为未来“安全编辑/改写应用”的设计参考；需补原子写、回滚、跨 run/组合/图表处理与失败测试后再立项。
- **ADR/architecture/security/roadmap/evals/agent-collaboration 文档**：仅作设计输入；ADR 的“已接受”未经 origin 治理流程与人工确认；任何公共契约/依赖/治理变更必须按 AGENTS 重走 ADR 与审批。
- **`scripts/overnight_tick.py` 与 `tests/test_overnight_tick.py`、`docs/overnight/`**：内部夜间循环运维脚本/运行记录，不是产品能力；WIP 禁止提交这类运行态，且可能含内部路径/队列信息。**不移植**。
- **WIP 根文档/状态页**：README/DESIGN/REVIEW/WORKFLOW 的 WIP 版本与 `docs/status.md` 已被 origin DOC-001 真实性收口取代，不移植；其中暴露的 `plan/generate/inspect/mcp` 超前声明正是 origin 已修正的问题。

## 4. 许可、安全与测试缺口（重点）

### 4.1 许可/依赖

- WIP 新增 `pydantic>=2.7,<3`（WIP 自述 MIT）与 `tenacity>=8.2`（WIP 自述 Apache-2.0）未在 origin 声明、未经 root/C0 审批；WIP 安全文档明确“离线环境未执行 CVE 审计”。按 AGENTS：新增第三方依赖必须同步 `pyproject.toml`、走 C0 审批、CVE/license 核查与冷却期；不能因为本地预装而直接移植。
- `examples/assets/demo.png` 为未说明来源的二进制占位图，**许可/来源不明**；移植示例前必须替换为自有/明确许可资产或记录授权证据。
- `.kilo/`、`.comind/`、`.change-harness/state/`、`docs/overnight/` 属内部运行态，不得进入仓库，也不应作为审计证据原文粘贴到 PR。

### 4.2 安全

- `sanitize_text` 只做控制字符/空白/截断的输入卫生与字段限长，**不是**完整提示注入防护；仍需结构化 schema 校验、数据/指令分隔、语义 finding 不构成硬门与最小权限。
- `io/inspect.py`、`io/edit.py`、`connectors/mcp.py` 都接受任意本地路径：MCP 尤其缺路径 allowlist、租户/部署隔离、消息大小上限、鉴权与审计；`io/edit.py` 同路径写非原子、失败可能损坏目标；`io/inspect.py` 未在 python-pptx 打开前做 OOXML 包大小/zip 炸弹预检。
- `assets.validate_image` 需补超大图片/解压炸弹与符号链接边界测试；`ensure_within` 虽做 resolve 边界，仍要明确部署侧根目录。
- LLM 适配器重试/回退（WIP）需补响应大小上限、错误信息脱敏与端点不可用时的显式降级；WIP `cmd_generate` 的失败路径会残留已生成产物，GEN-003a 必须用 origin 的 staging/回滚模式修复。

### 4.3 测试缺口

- WIP 未提供文档摄取（md/txt/docx/pdf）测试；GEN-001 仍需独立实现；WIP `plan/generate` 没有 `--from`/证据溯源/规则 fallback 测试，GEN-002/003 需补齐。
- WIP 测试缺少：失败路径无残留产物/原子回滚断言、真实 MCP 客户端与安全边界测试、symlink/超大图片测试、GEN-002 provenance 与受保护字段测试、跨渲染器/视觉回看证据。
- WIP 测试绑定 WIP 专属接口与文档（`docs/adr`、`architecture.md`、`GateReport.findings`、Pydantic CLI），不能直接拷到 origin；本次只读审计未运行 WIP 测试，所有移植项必须在新分支干净 venv + 相关门禁/测试重新验证。

## 5. 风险与下一步

1. **禁止整文件拷贝 WIP**：WIP 基线落后 origin 数十个 PR；替换 origin 的 `models.py`/`gates/ooxml.py`/`engine/*`/`cli.py` 会回归 origin 已含的 RF-019/020/021/022、table/chart 上限、OOXML 安全校验与 `verify --schema/--report` 等能力。
2. **保持本地 WIP 只读**：本次审计前后本地 67 项 WIP 未变；后续任何卡都不得在 stale main 上操作，也不得修改/提交/清理这些 WIP。
3. **依赖与治理先行**：结构化 LLM 的 `pydantic`/`tenacity` 若无 C0 决策，应使用标准库方案或暂缓移植；WIP ADR 不可替代审批。
4. **建议推进顺序**：
   1. SEC-001（sanitize/资产安全，小卡、无新依赖，可先服务于 GEN-001/GEN-002）；
   2. GATE-001 + ROLES-FIX-001（无 Pydantic 子集，先修门禁/闭环正确性缺陷，注意 content 骨架契约决策）；
   3. GEN-003a（CLI 交付包原子写/Replay/错误路径契约）→ GEN-002（`DocumentContent` 来源/证据/保护字段/规则 fallback）→ GEN-003；
   4. C0-DEP-001（若保留结构化 LLM 路线）与 FINDINGS-001（先设计后增量）；
   5. INSPECT-MCP-001（inspect 只读先行，MCP 安全加固与真实客户端测试后再启用）；
   6. TEST-GOV-001（依赖声明/视觉常量治理测试）及 docs 清理卡（修复 `delivery-plan` 对不存在的 `docs/overnight/refine-loop.md` 的引用或补最小公开 playbook；不提交内部运行态）。
5. **文档真实性边界**：本审计只给出可移植建议与新卡输入，不把 WIP 中的 `plan/generate/inspect/mcp` 视为已实现；`docs/status.md` 仍以 origin DOC-001 事实为准，后续实现合并后再同步状态与 delivery-plan。
