# PPTForge 可执行验证方案

本文件定义 PPTForge 交付物的验证标准、方法、检查节点与未达标修正机制。原则：**任何一层没跑或失败都不能当作通过**；外部工具缺失必须显式报错或标记 `unavailable`，不能假绿。

## 1. 验证分层与标准

| 层级 | 检查对象 | 验证标准 | 方法/命令 |
| --- | --- | --- | --- |
| L0 代码静态 | 源码/测试 | `ruff check`、`mypy src` 零错误；第三方 import 已声明在 `pyproject.toml` | `ruff check src tests`、`mypy src` |
| L1 单元/契约 | 解析、骨架、门禁、角色闭环 | 全量 pytest 通过；每条规则/契约有正反例 | `pytest` |
| L2 产物静态门 | 生成的 PPTX 结构 | ST001–ST006 零问题（字体/字号/越界/对比度/溢出/重叠） | `pptforge build ...`（默认过门）或 `run_gates` |
| L2b OOXML 预检 | 包结构/安全 | OOXML 预检零问题（必需部件/XML/关系/映射/大小/路径安全） | `gates/ooxml.py`（`build` 已内置） |
| L3 权威 Schema | OOXML Schema/语义 | Microsoft Open XML SDK 零诊断（`ooxml-validate` / `OOXMLValidatorCLI`） | `validate_pptx_schema`；CLI `verify --require-schema` |
| L4 渲染视觉门 | 真实渲染 PNG | 按页型分档：内容页墨迹 ≥15%、最大空白块 ≤28%；封面/分隔/结论页按 ROLE_LIMITS；无空页/大面积缺陷性留白 | `pptforge verify`（LibreOffice→PDF→PNG→视觉门） |
| L5 人工/多模态回看 | 最终可上台效果 | 逐页无溢出、无重叠、无溢出字、留白/对齐/审慎可读；人工确认位签署 | 看完渲染 PNG 并保留记录 |

补充硬约束：
- 生成物所有形状不得残留 `<p:style>` 引起的阴影；
- `content` 页必须指定骨架；未知骨架不得静默降级；
- 备注 `note` 必填（证据/缺口/口径留档）；
- 交付门必须使用真实渲染 PNG，视觉阈值来自 `gates/visual.py` 而非估算。

## 2. 关键检查节点

| 节点 | 触发时机 | 必跑项 | 失败处理 |
| --- | --- | --- | --- |
| N0 本地/提交前 | 每次编码完成 | L0 + 受影响 L1；改渲染/骨架追加 L2/L4 | 修复后再进入 PR |
| N1 PR 门禁 | PR 打开/更新 | CI quality（3.11/3.12/3.13）、base-ref、change-harness preflight/verify、reviewer-evidence 双席位、verdict | 任一项失败不得合并；自动合并仅由 merger App 在 verdict 通过后执行 |
| N2 交付验收 | 准备交付样例/发布 | `pptforge verify --schema --require-schema`（实际渲染 + SDK schema）；L5 人工回看 | 未通过不得宣称交付完成 |
| N3 周期回归 | 夜间/定期 | 全骨架/跨画布/恶意包回归 + 全量 pytest | 建失败工单并回归修复 |

## 3. 验证方法细则

```bash
# 1) 代码与单元
ruff check src tests
mypy src
pytest -q

# 2) 产物构建（静态 + OOXML 预检）
python -m pptforge.cli build examples/sample_spec.yaml -o /tmp/check.pptx

# 3) 完整交付验证（真实渲染；需要 soffice + pdftoppm）
python -m pptforge.cli verify examples/sample_spec.yaml -o /tmp/check.pptx \
  --report /tmp/verify-report.json
#    需要权威 Schema 校验时（需要 ooxml-validate / OOXMLValidatorCLI 或 PPTFORGE_OOXML_VALIDATOR）：
python -m pptforge.cli verify examples/sample_spec.yaml -o /tmp/check.pptx \
  --require-schema --report /tmp/verify-report.json

# 4) 本地全套脚本（与 CI 同款）
bash scripts/verify.sh           # 全量含视觉
bash scripts/verify.sh --skip-visual  # 无渲染环境：仍跑静态与 e2e 静态出片
```

验证状态口径：
- `pptforge verify` 的 JSON 报告包含 `ok`、`static_issues`、`visual_issues`、`pages[]`、`schema_status`、`schema_issues`、`notes`；
- `schema_status` ∈ `not_checked / unavailable / passed / failed / error`；其中 `failed/error` 使 `ok=false`；`unavailable` 仅在未使用 `--require-schema` 时不算失败但必须出现在报告中；
- 缺 `soffice`/`pdftoppm` 返回退出码 2，不生成“通过”；缺 schema 校验器且使用 `--require-schema` 返回退出码 2。

## 4. 未达标时的修正机制

| 失败阶段 | 判定 | 修正动作 | 退出条件 |
| --- | --- | --- | --- |
| L0/L1 静态或单元失败 | 命令非零 | 定位到文件/规则码；修复实现或补齐测试；禁止跳过/删除反例 | 对应命令全绿，且改动可回滚 |
| L2 静态门失败 | ST001–ST006 | 按 finding 修复：字体/字号/对比度改主题 token；越界/溢出改骨架或字号自适应；重叠重排 | 重跑 `run_gates` 零问题 |
| L2b OOXML 预检失败 | OOXML001–009 | 修生成逻辑/包写入；安全边界不可临时放宽绕过 | 预检零问题 |
| L3 SDK schema 失败 | `schema_status=failed/error` | 按诊断 `id/partUri/xpath` 修复 OOXML 输出；校验器异常退出按环境问题修复工具后重跑 | `passed` 且非 `unavailable` |
| L4 视觉门失败 | 空页/大留白 | 先查配图/文字层是否丢失；再调整骨架内容量/结论带/字号；**禁止用空底板撑面积消红** | 逐页阈值通过，且人工抽查不劣化 |
| L5 人工回看不达标 | 溢出/重叠/审美缺陷 | 建缺陷记录（页号/元素/期望）；转 L2/L4 加回归后修复 | 人工复核签署 |

**迭代上限与升级**：同一问题最多 3 轮“修复→复验”；超过或遇到环境/授权阻塞（无 LibreOffice、无 LLM 凭据、治理待确认）时停止修改并记录 `blocked` + 最小复现与解除条件，不伪造通过。任何已修复缺陷必须留下回归测试或门禁规则，防止复发。

## 5. 发布/交付准入清单

- [ ] `ruff`、`mypy`、全量 `pytest` 通过
- [ ] `build` 静态 + OOXML 预检通过
- [ ] `verify` 真实渲染视觉门通过，报告归档
- [ ] `ooxml-validate`/Open XML SDK Schema 校验 `passed`（发布门强制）
- [ ] 逐页渲染 PNG 已人工/多模态回看，无溢出/重叠/异常留白
- [ ] 验证报告（含环境信息、工具版本、失败与修复记录）归档
