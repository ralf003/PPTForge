# Refine v1 实施任务队列与验证方案（R3 产出）

> RIPER-5：**R3 Plan**。基于 R2 选定方案 A，冻结可执行 PR 队列、路径分类、依赖、验收标准与回滚；R4 才允许写生产代码。  
> 代码路径均在 `src/pptforge/**`（R2）与 `tests/**`（R1）；文档/示例优先放 `docs/design/**`（R0）。任何 C0 路径（`.github/**`、`root/**`、`scripts/**`、`pyproject.toml` 依赖）单独排期与 root approval，不混入 R2 PR。

## 1. 目标与交付定义

**Refine v1 核心闭环**：`source.pptx`（+ 可选模板） → `diagnose`（只读报告）→ `plan`（可审阅改造计划）→ `transform`（提取内容后重建原生可编辑优化稿，继承模板/源主题+母版+版式，三档内容策略）→ `verify`（L0–L4 + 内容覆盖/差异/模板合规报告）→ 输出目录（PPTX + 预览 + JSON/MD 报告 + content-map + 回滚指引）。源文件永久只读。

**v1 非目标（明确不做）**：多文件合并、截图/图片图表逆向识别重建、原位页/元素级编辑、讲稿/时长优化、REST/Web UI、独立对话式 Agent；这些保留接口扩展点，后续里程碑。

## 2. PR 任务队列（依赖有序，每项独立可验收）

| ID | 任务 | 主要路径 | 依赖 | 验收/门禁 | 风险/回滚 |
| --- | --- | --- | --- | --- | --- |
| **RF-001** | OOXML 模板基底适配层：基于模板/源 `Presentation` 保留 theme/master/layout；清空旧页（关系/内容类型/孤立部件清理）；枚举 layout/placeholder；输出包完整性校验 | `src/pptforge/refine/ooxml.py`、`tests/test_refine_ooxml.py` | 无 | L0 + 夹具：源/模板基底重建后 theme/master/layout/页面关系保留；Open XML SDK 0 errors；源文件只读校验和；fake/真实渲染可用 | 若删页/关系逻辑损坏，回退到不删页新建最小演示并在报告标注；每次操作前备份源 |
| **RF-002** | Content IR 与抽取：文本/段落/run 基本属性、形状/组合递归、表格、图表数据、图片媒体、notes、页面/版式线索、unsupported 清单；`content-map` 源元素唯一 ID | `src/pptforge/refine/ir.py`、`extract.py`、`tests/test_refine_extract.py` | 无 | 合成夹具覆盖 text/run/table/chart/picture/group/notes/unsupported；抽取幂等；每个源元素可追溯 ID；不修改文件；L0 全绿 | 不支持/不确定对象必须进入 unsupported，不丢；解析失败返回可读错误不崩溃 |
| **RF-003** | 只读诊断：基于 IR + 静态/视觉/结构规则输出 `RefineFinding`（模板继承状态、字体/字号/对比度/溢出/重叠/空白、重复内容/页数目标偏差、不支持对象、内容超容量线索）；CLI `refine diagnose` + JSON/MD | `src/pptforge/refine/diagnose.py`、`report.py`、`cli.py`、`tests/test_refine_diagnose.py` | RF-001/002 | 正反例夹具；报告可复现、含页号/目标/证据；源 checksum 不变；L0 + 静态门 | 诊断只读；规则误报可降级/白名单但仍记录；无渲染环境时如实标记未执行 |
| **RF-004** | 模板/主题/profile：提取 theme 配色/字体/master/layout/placeholder 能力，用户模板优先、源稿次之、默认兜底；layout 匹配策略 + 回退/报告 | `src/pptforge/refine/template.py`、`tests/test_refine_template.py` | RF-001 | 源/模板/无主题夹具；theme 颜色字体/master/layout 保留断言；不匹配回退报告；SDK 校验；4:3/16:9 样本 | 匹配失败回退 PPTForge 骨架+同 token 并报告；不静默换主题 |
| **RF-005** | `refine plan`：生成可审阅计划（页级动作、拆页/合并、模板版式/骨架选择、内容模式操作、需确认项、unsupported 影响） | `src/pptforge/refine/plan.py`、`cli.py`、`tests/test_refine_plan.py` | RF-002/003/004 | 计划 schema 稳定、可 JSON 序列化；verbatim 不允许 drop；计划与执行一致；确定性（同输入同计划） | 计划可 diff/保存；失败可重新生成，不改源 |
| **RF-006** | `refine transform`（verbatim 核心）：按 plan 基于模板基底重建新 PPTX；内容映射/覆盖报告；notes/media/table/chart 重建；未匹配/不支持项报告；源只读 | `src/pptforge/refine/transform.py`、`tests/test_refine_transform.py` | RF-001/002/004/005（+ 若 table/chart 依赖 PR #79，先完成/规避） | 合成源+模板端到端：输出原生对象、theme/master/layout 继承、内容覆盖 100%（或显式 needs_user/unsupported）、SDK 0 errors、LibreOffice 渲染前后对比、静态/视觉门 | 输出独立文件；失败保留源与日志；不可迁移项不静默；可回滚/重跑 |
| **RF-007** | `refine` CLI 与交付包：`refine diagnose/plan/transform`、JSON/MD 报告、preview before/after、content-map、退出码与错误路径 | `src/pptforge/cli.py`、`src/pptforge/refine/report.py`、`tests/test_refine_cli.py` | RF-003/005/006 | CLI 成功/缺文件/缺模板/缺渲染/坏源 PPTX 返回码正确；报告字段齐全；不改源；无假绿 | CLI 仅薄包装；失败不覆盖输出；报告写失败不影响源 |
| **RF-008** | `normalize` 模式：确定性规范化规则（断行/空白/标点/重复空项/标题句式） + diff/确认/受保护项检查；默认不改原文，变化逐项可审 | `src/pptforge/refine/normalize.py`、`tests/test_refine_normalize.py` | RF-006 | 正反例规则；数字/术语/引用保护；diff 精确 before/after；未确认不得标完成；L0–L2 | 可退回 verbatim；每个改动可回滚 |
| **RF-009** | `rewrite` 模式（可配置）：接入 LLMBackend/Replay；结构化改写结果受保护字段与引用约束；逐项 diff/审批；事实/来源映射记录；不静默默认开启 | `src/pptforge/refine/rewrite.py`、`src/pptforge/roles/llm.py` 适配、`tests/test_refine_rewrite.py` | RF-006/008 + LLM 适配（Pydantic/Instructor 若引入需 C0/root ADR） | Replay 回归覆盖合法/非法输出/保护字段/未确认；有界重试；失败不产出假成功；离线可复现；live eval 记录作为外部证据 | 默认关闭；失败回退 verbatim；LLM 不可用标 blocked_external |
| **RF-010** | 交付验证整合：RF 端到端基准语料（无模板/模板/rich 表格图表/notes/长文本/4:3/中文）、before/after 渲染与 SDK、模板合规、内容覆盖/保真/差异指标、文档与状态 | `tests/test_refine_e2e.py`、`docs/design/**`、`examples/`（C0 若需） | RF-006/007/008/009 | 黄金场景通过预注册阈值；文档说明真实验证边界；`ruff/mypy/pytest` 全绿；CI/本地工具缺失显式标记 | 未达标不发布；缺陷进回归/风险登记册 |

**依赖顺序**：RF-001 + RF-002 可并行 → RF-003/004 → RF-005 → RF-006 → RF-007 → RF-008 → RF-009 → RF-010。每项单独 PR（可合并极小相关项但不得跨核心契约/风险面过大），合并前跑全量 L0–L4 及 change-harness 双评审。

## 3. 核心接口/数据契约草案（R3 冻结基础）

### 3.1 `RefineRequest` / CLI（草案）

```text
pptforge refine diagnose <source.pptx> [--template template.pptx] [--report report.json] [--markdown report.md]
pptforge refine plan     <source.pptx> [--template template.pptx] [--content-mode verbatim|normalize|rewrite] --out plan.json
pptforge refine transform <source.pptx> [--template template.pptx] --content-mode ... --plan plan.json --out-dir out/ [--confirm-diff]
```

- `RefineRequest`: `source`（必填）、`template`（可选）、`content_mode`（默认 `verbatim`）、`goals`（audience/page_limit/preserve/locked_pages）、`output_dir`、`preview`（dpi/render）、`report_formats`。
- 退出码：`0` 成功；`1` 生成/门禁/未确认失败；`2` 输入或环境不可用（坏 PPTX/缺模板/缺渲染/SDK 校验器缺失等），并明确原因。
- 所有路径校验防穿越；源文件只读；输出目录/报告原子写入。

### 3.2 报告最小字段

- `request`: 输入路径/checksum、模板路径/checksum、mode、时间、工具版本；
- `template`: base 来源（template/source/default）、theme 色/字体、master/layout 列表、匹配成功/回退页；
- `diagnose`: findings[]（code/severity/page/element/message/fix/evidence）；
- `coverage`: 每源元素 ID → `{status: preserved|normalized|rewritten|split|merged|unsupported|needs_user, target_page, diff}`；verbatim 下无静默 dropped；
- `pages`: 源页→新页映射、内容/版式动作、unsupported 项；
- `verification`: L0/L1/L2/L3/L4 状态、测试/静态/OOXML/SDK/视觉指标、before/after PNG 路径；
- `rollback`: 源校验和、输出路径、备份/回滚说明。

### 3.3 诊断/规则码（草案，PR 实现时登记到 REVIEW/developer docs；不改 change-harness 规则）

建议前缀 `RD`（Refine Diagnose）+ 现有 ST/VS/OOXML 复用：
- `RD001` 模板/主题继承失败或回退；`RD002` 不支持的源对象（动画/切换/SmartArt/OLE/图片型图表等）；`RD003` 内容超容量/拆页需求；`RD004` 重复/冗余内容；`RD005` 页数/时长目标偏差；`RD006` 模板/版式匹配失败；`RD007` 内容保真风险（rewrite/受保护字段）；其余版式/字体/对比度/溢出/重叠/空白复用 ST/VS 规则码。

## 4. 验证与门禁矩阵（每 PR 必须满足）

| 检查 | 方法 | 通过标准 |
| --- | --- | --- |
| L0 | `ruff check src tests`、`mypy src`、`pytest` | 全绿；新增/修改规则有正反例；依赖声明一致 |
| L1 | `run_gates` + `gates/ooxml.py`（静态/安全检查） | 静态门/OOXML 预检零问题；源文件只读不变 |
| L2 | `validate_pptx_schema --require-schema`（ooxml-validate/SDK） | 0 errors；工具缺失=失败闭合（本地/CI 标记） |
| L3 | `preview_pptx` LibreOffice + `run_visual_gates`；before/after 对比 | 视觉门通过；无空页/异常留白/豆腐块；变化页有 before/after 证据 |
| L4 | 多模态/人工逐页回看 + 模板合规/属性检查 | 设计/可读性/模板继承符合评分卡；人工确认项明确 |
| 内容保真 | 覆盖映射/逐项 diff/受保护字段测试 | verbatim 无静默丢失；normalize/rewrite 变更逐项可审/可确认 |
| 变更治理 | change-harness 双评审→verdict→merger；上游 #1200/#1201 仅记录/规避 | 正常 PR 自动归档合并；异常按流程记录，不改 change-harness |

## 5. 阶段退出与下一步

- R1 文档已合并（PR #95，`docs/design/research/**`）；R2 方案与 ADR 见 [refine-v1-architecture.md](refine-v1-architecture.md)。
- R3 本队列冻结后，R4 从 **RF-001 + RF-002** 两个小 PR 开始（可并行/先 RF-001）；每次 PR 只实现单卡、附夹具/证据/测试，经 change-harness 合并。
- 依赖/阻塞：PR #79 table/chart 前置待收敛（表/图重建可先抽取为 IR，重渲染在 RF-006 与 #79 协调）；CI CJK 字体、`ooxml-validate`、依赖 C0/root 审批单列；change-harness #1200/#1201 只跟踪不改上游。
