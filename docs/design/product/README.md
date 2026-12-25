# PPTForge 产品定义：交付级 PPT 双场景（优化已有 · 生成新稿）

> 本目录是 PPTForge 的产品需求、解决方案与交付计划的单一入口。工程实现与验收以这里定义的“可直接面向用户交付”为准。

## 用户诉求（原始）

1. **优化已有 PPT**：已有 PPT 的图和格式都不好看，需要优化；普通 AI 智能体优化效果差，**不能直接面向用户交付**。
2. **根据文档素材生成新 PPT**：从素材生成新 PPT，达到**可直接面向用户交付**的效果。

一句话产品目标：**把“内容想清楚”与“版式画出来”分开，用确定性引擎 + 硬质量门，把已有 PPT 或文档素材变成可直接上台、原生可编辑、可审计的 PPTX。**

## 两个核心场景

| 场景 | 输入 | 输出 | 当前入口 | 核心能力目标 |
| --- | --- | --- | --- | --- |
| **A. Refine（优化已有 PPT）** | `.pptx`（可选模板/品牌、优化强度、页面限制） | 优化后的 `optimized.pptx` + 报告 + 前后预览 | `pptforge refine ...` | 保真（内容/样式/结构不丢）+ 重设计（骨架/主题/版式优化）+ 渲染验收 |
| **B. Generate（文档素材生成）** | 文档素材（md/txt/docx/pdf）+ 可选目标/受众/页数/模板 | 新 `deck.pptx` + 大纲/证据映射/报告/预览 | `pptforge plan --from` / `pptforge generate --from`（GEN-003/004 已合并） | 从素材提取主张/证据/数字/表格/图片 → 冻结大纲 → 骨架渲染 → 门禁/视觉验收 |

## “可直接面向用户交付”的硬定义

一张/一份 PPT 只有在同时满足以下条件时，才允许被标记为可直接交付：

1. **内容保真**：文本、数字、专有名词、引用、表格、图表、图片、备注不静默丢失/篡改；无法无损处理的元素显式进入 `needs_user`/unsupported 报告。
2. **原生可编辑**：形状、文字、表格、图表均为 PowerPoint 原生对象，不是整页截图；主题/母版/版式可继承。
3. **结构硬门**：静态门（字体/字号/越界/对比度/溢出/重叠）critical=0；OOXML 包校验通过。
4. **视觉硬门**：真实渲染（LibreOffice→PDF→PNG）后按页型分档通过视觉门（空页/大片留白），并完成逐页回看；已知字体回退/渲染差异如实记录。
5. **交付包完整**：产物 PPTX + 覆盖/映射报告 + 前后预览（或生成过程证据）+ 可复现命令；失败路径不产出“假成功”交付物。
6. **可复现**：确定性引擎与离线 Replay 回归；live LLM 结果有评测记录（凭据存在时）。

## 质量指标（North Star 候选）

- **交付达标率**：真实语料中一次通过全部硬门并回看通过的 deck 占比（目标 ≥ 90%）。
- **保真率**：Refine 源元素保留率（目标：支持对象 ≥ 99%，unsupported 显式报告=0 静默丢失）。
- **生成闭环时长**：素材 → 交付包的中位耗时（目标 ≤ 10 分钟，含人工确认位）。
- **用户验收评分**：真实用户“可直接交付/需小改/不可用”评分（目标 1 个月内 ≥ 3 个外部样例达到“可直接交付或小改”）。
- **工程健康**：required checks 全绿率、评审 flake 重试次数、render visual 通过率。

## 现状与差距（origin/main 事实，2026-12-25，基线 `3454acd`）

- 已有：YAML→PPTX 11 个已注册骨架（含原生 table/chart、flow/matrix 与稀疏 cover/summary）、静态/OOXML/视觉门、真实渲染回看链路、Director/Researcher/Designer/Reviewer 角色库与 LLM 后端（Replay/OpenAI 兼容）；Refine v1（diagnose/plan/transform/normalize/rewrite、模板继承、拆页 opt-in、RF-019..026 的保真与 opt-in optimize）；文档链路 `ingest_document` → `plan_document` → `pptforge plan/generate --from` + `--template` 多画布（GEN-001..004）；GEN-005 live 评测报告（`docs/reviews/live-eval-2026-12-25.md`）。
- 已知差距（详见 `requirements.md`、`delivery-plan.md`、`docs/status.md`）：
  - Refine：默认仍为 `preserve`；RF-023/RF-026 的 `p:style` 保真、卡片/多栏与稀疏 cover/summary optimize 需 `--preserve-theme-shapes` opt-in；表格/图表/图片原生内容页 optimize（RF-027）在途未合并，4 份 SV 丑稿仍被质量门阻断（Golden A 尚未通过，待 RF-027 + 人评）。
  - Generate：规则 fallback 链路可用，4 份素材技术门通过但**人评未签**（正式验收尚未通过）；逐页回看发现 `data_governance` P4 视觉重叠与截断；GEN-005 生产提示词 live generate 0/4（骨架契约等 F1–F9 未修复）；`inspect`/`mcp` 不存在，`chart` 页规划与 section 自动插入仍为边界。
  - 工程：C0（CI 字体/schema）仍待 root 授权；上游 collector 401（#1297）期间旧 inline workflows 临时生效；PR #149 为 draft C0 未合并。

## 文档索引

- [`requirements.md`](requirements.md)：产品需求（PRD）、验收标准、非目标、测试验证策略。
- [`solution-design.md`](solution-design.md)：双场景技术方案与模块设计。
- [`delivery-plan.md`](delivery-plan.md)：任务拆分（卡片）、里程碑、依赖与验收矩阵。
