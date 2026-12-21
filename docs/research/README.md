# R1 Research 索引 — PPTForge Refine v1

> RIPER-5 阶段：**R1 Research**。本阶段只做调研、方案证据、隔离 spike 与风险登记；不修改生产代码。  
> 当前目标：先打通 **Refine（现有 PPTX 完善）核心闭环**，Generate 复用同一 IR/骨架/门禁底座。

## 已确认的用户决策

| 决策 | 结论 |
| --- | --- |
| 首期场景顺序 | **Refine 先行**（现有 PPTX 完善） |
| Refine v1 模式 | **提取现有 PPTX 内容后重新生成优化稿**（原文件不变，输出新稿 + 报告） |
| 内容处理 | **可配置三档**：`verbatim`（默认，原文/原数据保真重排）、`normalize`（轻度规范化 + diff/确认）、`rewrite`（LLM 精简/重写 + 事实核验/引用/逐项确认） |
| 视觉基座/模板 | 用户传入模板 → 使用用户模板；未传入 → 基于源 PPTX 主题/模板完善；继承粒度：**主题 + 母版 + 版式整体继承**；不可用/不匹配时回退 PPTForge 骨架 + 同 token 并报告 |
| Refine v1 首期痛点范围 | **核心闭环优先**：模板/母版/版式继承 + 只读诊断 + 版式/可读性修复 + 内容保真/覆盖/diff 报告 + 三档内容策略；多文件合并、截图/图片图表逆向提取、局部页/元素级编辑、讲稿/时长优化后置 |
| 交付入口（默认，待 R3 确认） | Python 库 API + CLI，同一 schema 可提供 MCP 工具适配层；不做独立对话式 PPT Agent/Web UI |

## R1 文档

- [Refine 用户痛点与输入/输出契约 v0](refine-pain-points-and-contract.md)
- [开源项目与组件调研矩阵](oss-landscape.md)
- [Refine 可行性隔离 Spike](refine-feasibility-spike.md)
- [风险登记册](risk-register.md)
- [多智能体协作与阶段分工](multi-agent-collaboration.md)

## 当前基线与关键约束

- `main`（调研时 `44c4cbd`）已有：YAML→原生 PPTX 确定性渲染、5 个基础骨架、主题/画布映射、静态/OOXML 预检、Open XML SDK 校验适配、`preview/verify` 交付门、CLI `doctor/build/validate/review/check-visual/verify`；**尚无**现有 PPTX 反向提取/诊断/重构/回写能力。
- PR #79（native table/chart skeletons）仍处于外部评审/流程收敛中；不阻塞 R1 调研，但实现表/图表保真重建时需继承其模型/校验设计。
- 本地已准备：LibreOffice 7.3、本地 Microsoft YaHei/Noto CJK 字体、`pdftoppm`/`pdftotext`、ImageMagick、Pillow、`ooxml-validate@0.0.6`（SDK 3.5.1），并已实测 `verify --require-schema`。
- 已知环境缺口：CI `render-preview` 缺 CJK 字体时中文渲染成方框（已见渲染 artifact）；`.github`/依赖修改走 C0/root 审批。
- 上游 change-harness 问题（只反馈不改其仓库）：#1200 rejection verdict 绑定发布失败；#1201 reviewer 重跑不自动重算 verdict。
- 本地工作区存在历史未提交实验性草稿（与 `main` 不同）；按 R1 第 0 项用独立 worktree/分支清点后再决定移植/放弃，不混入 R1 调研 PR。

## R1 退出条件

- 每个关键结论有可追溯证据（仓库文件/commit、实测命令/输出、开源链接/许可登记）；
- 输入/输出契约、黄金场景与验收口径、开源/许可矩阵、Refine spike 结论、风险登记册齐全；
- 未决项与阻塞显式列出，供 R2（Innovate）多方案论证与红队评审。
