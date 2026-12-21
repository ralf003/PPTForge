# 风险登记册（R1）

| ID | 风险 | 可能性/影响 | 触发信号 | 缓解/隔离 | 回滚 | Owner |
| --- | --- | --- | --- | --- | --- | --- |
| R-01 | Refine 提取后重建丢失源内容/数据/notes | 中/高 | 源-输出覆盖映射缺项；人工发现内容缺失 | `verbatim` 默认；覆盖映射/源页元素清单；不可迁移项报告；保护数字/术语；黄金语料回归 | 不改源文件；输出独立文件；报告/备份可回退 | REFINE/QA |
| R-02 | 模板/母版/版式继承不完整或错位 | 中/高 | 输出 theme/master/layout 缺失；匹配失败页；渲染位置错位 | 主题+母版+版式整体继承 spike；匹配/回退规则；模板合规检查；真实渲染前后对比 | 回退 PPTForge 骨架+同 token 并报告；用户可换模板重跑 | ENGINE/REFINE |
| R-03 | python-pptx 删页/克隆页/未知部件处理导致 PPTX 损坏 | 中/高 | `ooxml-validate` 报错；PowerPoint 打开提示修复 | 薄 OOXML 层契约测试；SDK+LibreOffice/SDK 双重验证；包完整性检查 | 保留源文件；生成失败不覆盖输出；使用稳定版模板基底重建 | ENGINE/QA |
| R-04 | `rewrite` 模式产生事实错误/幻觉/擅自改数字 | 中/高 | diff 无来源；受保护项变化；引用缺失 | 默认 `verbatim`；rewrite 需事实核验/引用追踪/逐项 diff/人工审批；受保护字段锁定；eval 基准 | 拒绝交付/回退 verbatim 版本；保留原稿 | LLM/PROD/SEC |
| R-05 | CI/本地字体、LibreOffice/PowerPoint 渲染差异导致假绿 | 高/中 | 截图豆腐块、缺字体、视觉指标与人工观感不符 | 固定验证环境+CJK 字体；L4 人工/多模态回看；缺失工具=unavailable；渲染基线回归 | 标记 blocked_external/不宣称通过；换环境复验 | QA/ENGINE |
| R-06 | 许可证/CVE/供应链风险（模板库/CLI 工具/依赖） | 中/高 | 引入 GPL/AGPL 源码或未核验二进制；CVE 未知 | 只复用 MIT/Apache 兼容组件或外部 CLI 边界；SEC 许可/CVE/冷却期审计；记录版本/digest | 移除/替换组件；退回 python-pptx 原生实现 | SEC/ARCH |
| R-07 | C0/root 治理阻塞 | 高/中 | 改 `.github`/`root`/`scripts`/`pyproject` 依赖导致无法自动合并 | R3 标注路径分类；依赖/CI 变更单独准备 root approval；不混入 R2 PR | 拆分或暂缓 C0 PR；保留本地可验证实现 | INTEG/SEC |
| R-08 | change-harness 上游缺陷影响 PR 流程 | 中/中 | rejection verdict 不发 check（#1200）；reviewer 重跑不重算（#1201）；provider 超时/JSON 异常 | 已提交 issue #1200/#1201；PR 保留证据/重推触发；记录影响，不改 change-harness | 人工补偿/等待上游修复；不绕过门禁 | INTEG/QA |
| R-09 | 默认 UI/API 契约与用户期望不符 | 中/中 | 用户在 R3 前未确认入口/报告格式 | R1/R2 形成 v0 契约并在 R3 冻结；保持 CLI/API/MCP 同 schema | 早期调整契约（R3 前） | PROD/ARCH |
| R-10 | 现有本地未提交 WIP 与 main 分叉，误合并/丢工作 | 中/高 | 本地 `git status` 大量改动；PR 基线落后 | R1 第 0 项在独立 worktree 清点并登记移植/放弃；禁止直接混入；PR 前 rebase 最新 main | 保留本地草稿分支/备份；按切片移植 | INTEG/ARCH |
| R-11 | 范围膨胀（多文件合并/截图转图表/局部编辑等） | 高/中 | R4 出现未见 R3 任务卡的改动 | 10.0b 明确 v1 核心闭环与后置项；R3 任务卡冻结；INTEG WIP 限制 | 移出当前里程碑并登记 | INTEG/PROD |

## 当前已确认的上游/环境问题（只反馈不自行修复 change-harness）

- change-harness issue #1200：rejection 路径未能发布 `change-harness/verdict`（`report is not bound to the configured adjudicator App installation`）；
- change-harness issue #1201：reviewer-evidence 重跑不触发 enforce/verdict 重算；reviewer 超时/非法 JSON 需人工 push；
- PPTForge 本地 `root/ruleset.json` 与实际 GitHub ruleset `change-harness-gate` 存在漂移（本地消费者配置问题，走 PPTForge 治理流程处理）；
- CI `render-preview` 缺 CJK 字体导致渲染 artifact 中文豆腐块（需 `.github` C0/root 流程安装字体/固定环境）。
