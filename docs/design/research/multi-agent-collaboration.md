# 多智能体协作与 RIPER-5 分工（R1）

## 角色（在 `.kilo/agent/` 角色配置基础上新增 RESEARCH、REFINE）

| 角色 | R1/R2 职责 | 决策权限 | 输入 → 输出 |
| --- | --- | --- | --- |
| ARCH | 架构边界、IR/公共契约、ADR、技术争议裁决 | 架构/契约否决；超范围升级人工 | 调研/方案 → ADR、接口契约、裁决 |
| RESEARCH | OSS/竞品/许可/证据调研、隔离 spike、对标矩阵 | 调研结论与证据质量；不替代专业裁决 | 问题/源码/资料 → 证据矩阵、调研报告 |
| PROD | 用户痛点、Refine 输入/输出契约、黄金场景、验收口径 | 验收场景定义；价值取舍交人工 | 用户需求 → 契约 v0、验收卡、语料 |
| DESIGN | 模板/主题/版式继承、视觉规范、Refine 前后评审标准 | 视觉规范否决；最终审美人工确认 | 源/模板渲染 → 评分卡、设计问题清单 |
| ENGINE | 渲染/OOXML/主题母版/预览/模板适配、技术 spike | 实现与兼容性权衡（遵 ADR） | 规格 → 引擎代码、spike 报告 |
| LLM | 结构化输出、三档内容策略、评测与安全上下文 | 模型/提示/重试策略（隐私安全约束内） | 内容 IR → schema/prompt、eval |
| REFINE | 现有 PPTX 解析、提取、保真边界、诊断/重构/报告/回滚 | Refine 技术可行性与保真边界裁决 | 源 PPTX → 解析/诊断/重构规格、保真测试 |
| QA | 规则/门禁/测试/黄金回归/评测执行 | **门禁阻断权** | 规格/产物 → 测试、报告、缺陷复现 |
| SEC | 许可/CVE/供应链、注入、隐私、治理一致性 | **安全/许可一票否决** | 依赖/方案 → 审计报告、阻断项 |
| DOC | 文档/示例/CLI UX/状态与能力声明 | 文档一致性阻塞（发布前） | 实现/评估 → 文档与迁移说明 |
| INTEG | 任务板、WIP、阶段 Gate、冲突升级、集成验收 | 合并顺序；里程碑放行需 QA/SEC/DOC 签署 | 任务卡 → 集成/验收记录、状态 |

## RIPER-5 协同节奏

1. **R1 Research**：Discovery Panel（RESEARCH+PROD+DESIGN+ARCH）负责痛点/契约/开源/设计基线；Feasibility Panel（ENGINE+REFINE+LLM+QA）做隔离 spike；SEC 前置许可/CVE/治理整理。INTEG 汇总证据，未决项进入 R2。
2. **R2 Innovate**：ARCH 组织候选方案；各专业产出选项与代价；Red Team（SEC+QA+DESIGN+PROD）反证；ARCH 主持 ADR 决策（记录拒绝方案与回滚）；INTEG 发布 R2 结论。
3. **R3 Plan**：ARCH 冻结 IR/接口/数据边界；PROD/QA/DESIGN/REFINE 产出验收/验证矩阵；INTEG 排 PR 队列、依赖与 C0 流程；所有任务卡含 owner/reviewer/验收命令/证据/回滚。
4. **R4 Execute**：按任务卡实现，PR 由 change-harness 双评审/verdict/merger 自动入库；实现者不自审；QA 门禁/SEC/DESIGN 按职责评审；上游 change-harness 问题只报 issue（#1200/#1201）不改其代码。
5. **R5 Review**：按 10.6 指标与盲评做效果/先进性评审；未达标问题归档、补回归、重跑；≥3 轮未收敛或外部阻塞升级人工；更新文档/状态/下一里程碑。

## 协作纪律

- 任务卡与证据落盘（docs/design/research、ADR、PR 描述、渲染 PNG、命令输出）；不依赖聊天上下文。
- R1/R2/R3 不改生产代码；隔离 spike 在临时 worktree/脚本并记录命令与结果；不混入主干。
- 契约变更/新增依赖/治理路径按 `owner/reviewer` 与 R2/C0 分类走 ADR/PR；C0 变更（`.github/**`、`root/**`、`scripts/**`、依赖变更）单独排期与 root approval。
- 任何“更好/已验证”的声明必须附可复现证据；缺工具/凭据/审批时标 `blocked`/`unavailable`，不得假绿。
