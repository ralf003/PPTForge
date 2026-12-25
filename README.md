# PPTForge

> 让 AI 产出的 PPT 不再是“卡片格阵 + 满屏小字”，而是一份能直接上台、且每一页都可编辑的 PPTX。

[![CI](https://github.com/ralf003/PPTForge/actions/workflows/ci.yml/badge.svg)](https://github.com/ralf003/PPTForge/actions)
[![License: MIT](https://img.shields.io/badge/License-MIT-blue.svg)](LICENSE)
[![Python 3.11+](https://img.shields.io/badge/python-3.11+-blue.svg)](#30-秒跑通)

## 为什么做这个

做 PPT 最难的不是排版，而是它把两种完全不同的认知活压在一起：**想清楚内容**，和**设计好视觉**。

AI 没把这件事变简单，它只是把痛苦换了个形式：

- 在线 slides 工具给你一个黑盒，导出 PPTX 时图表变图片、字体和位置漂移，文件甚至可能打不开；
- 用 python-pptx 手写，你要自己算每一个元素的坐标，做得好不好全靠肉眼和自觉；
- 最常见的“AI 生成”：一页塞 5–9 个矩形卡片，字小、留白大、配图是占位图。

这不是主观吐槽。我们把“空”和“挤”做成了可计算指标，对自己的基础版式实测：内容页非背景像素只有 **2.4%–7.3%**，最大一块空白占掉画面 **45.9%–62.5%**。肉眼觉得“空”，数据上它确实是空的。

## PPTForge 的答案

把“想清楚”和“画出来”拆成两条流水线：

1. 你只声明**每页的主张和用哪个骨架**，不写坐标；
2. 引擎确定性地渲染，布局不依赖模型临场发挥；
3. 质量门把小字、空页、留白、对比度、OOXML 损坏全部拦下来，过不了门就不交付。

产物是 100% 原生、可编辑的 PPTX：形状、文字、图片都是 PowerPoint 对象，不是截图，也不是黑盒。

## 和现有方案的差异

| | 在线 slides | 手写 python-pptx | PPTForge |
| --- | --- | --- | --- |
| 产物 | 在线黑盒，导出会漂移 | 原生 PPTX | 原生 PPTX |
| 谁来定布局 | 平台固定模板 | 你自己算坐标 | 选骨架，引擎算坐标 |
| 质量保证 | 平台说了算 | 全靠自觉 | 硬门拦截，不达标不交付 |
| 配图/空页可量化 | 否 | 否 | 是 |
| 可编辑、可审计 | 弱 | 是 | 是 |

## 30 秒跑通

```bash
pip install -e .
pptforge doctor
pptforge validate examples/sample_spec.yaml
pptforge build examples/sample_spec.yaml -o out.pptx
```

完整交付验证（静态/OOXML 预检 → 渲染 → 视觉门；需要 LibreOffice 与 poppler）：

```bash
pptforge verify examples/sample_spec.yaml -o out.pptx --report verify-report.json
```

也可以分步渲染回看：

```bash
soffice --headless --convert-to pdf --outdir /tmp out.pptx
pdftoppm -png -r 110 /tmp/out.pdf /tmp/slide
pptforge check-visual /tmp/slide-*.png --roles cover,section,content,summary
```

## 评审委员会（review）

不渲染也能先跑评审委员会（结构/契约规则检查），逐条列出 findings：

```bash
pptforge review examples/sample_spec.yaml          # 文本 findings
pptforge review examples/sample_spec.yaml --json   # JSON 输出
```

## 现有 PPT 优化（Refine v1）

除了从 YAML 生成，PPTForge 也能只读地分析并重建**已有的** `.pptx`：

```bash
pip install -e .
pptforge refine diagnose deck.pptx --report diagnose.json --markdown diagnose.md
pptforge refine plan deck.pptx --template template.pptx --out plan.json
pptforge refine transform deck.pptx --template template.pptx --out-dir out/

# 规范化：先生成 before/after 建议；--confirm 才标记确认（不改源文件）
pptforge refine normalize deck.pptx --protected-term "AI Agent" --out normalize.json
pptforge refine normalize deck.pptx --protected-term "AI Agent" --confirm --out normalize.json
# 应用已确认报告（必须显式传入并绑定受保护术语）
pptforge refine transform deck.pptx --content-mode normalize \
  --normalize-report normalize.json --protected-term "AI Agent" --out-dir out/

# 优化重设计（opt-in；默认 preserve 保真重建）
pptforge refine plan deck.pptx --strategy optimize --out plan.json
pptforge refine transform deck.pptx --strategy optimize --out-dir out/ --preview

# p:style 主题形状保真 + 卡片/多栏/稀疏 cover/summary 重排（RF-023/RF-026，opt-in）
pptforge refine transform deck.pptx --strategy optimize --preserve-theme-shapes --out-dir out/ --preview

# 交付级质量验证（opt-in；默认不启用）
pptforge refine transform deck.pptx --strategy optimize --verify-quality --out-dir out/ --preview

# 单元素超容量文本按段/句自动拆页（opt-in；默认仍 needs_user 人工确认）
pptforge refine plan deck.pptx --split-overflow-text --out plan.json
pptforge refine transform deck.pptx --split-overflow-text --out-dir out/

# 结构化改写建议：离线 Replay 或环境变量 LLM（默认不自动应用）
pptforge refine rewrite deck.pptx --replay replay.json --out rewrite.json
```

- `transform` 的交付包 `out/` 包含 `optimized.pptx`、`report.json`（逐元素映射/覆盖/回退；`--verify-quality` 时含 `quality` 门禁结果）、`content-map.json`；加 `--preview` 会输出 `preview-before/` 与 `preview-after/` 渲染图。
- 主题/母版/版式优先级：用户模板 > 源稿 > PPTForge 默认主题；不支持的对象、`needs_user` 项在报告里显式列出，不静默丢弃；源文件只读。
- 内容模式：`verbatim`（保真重建，默认）；`normalize`（确定性规范化 + 数字/引号/受保护术语保护；报告未确认不落地，`transform` 需 `--normalize-report` 显式应用，逐项校验 before/sha/受保护项，多 run 异构格式无法无损时拒绝）；`rewrite`（LLM 结构化改写报告，支持 `ReplayBackend` 离线回放与 OpenAI 兼容后端 `PPTFORGE_LLM_BASE_URL/API_KEY/MODEL`；数字/引用/术语保留，未确认不落地；暂未接入 `transform` 自动应用）。
- 优化策略：默认 `--strategy preserve`（保真重建）；`--strategy optimize` 对纯文本 `content` 页（4–5 条正文）重排为 `track` 骨架，不满足条件记录非阻塞 `OPT-001` 回退，不静默改写；显式叠加 `--preserve-theme-shapes` 后启用 RF-023/RF-026：原生保留 `p:style` 主题形状引用、卡片/多栏/封面/结论页走 `preserve-layout` 规范化、稀疏 cover/summary 走确定性骨架（无法安全容纳显式 `OPT-001` 回退），默认 `preserve`/`preserve_theme_shapes=False` 与旧断言不变；仅支持 `verbatim` 内容模式。表格/图表/图片等原生内容页的 optimize 与默认策略迁移仍待 RF-027（未合并），当前不宣称 Golden A 通过。
- 交付验证边界：`refine transform --verify-quality`（opt-in，默认不启用）在 staging 执行静态门/OOXML/真实渲染视觉门并写入 `report.json.quality`；硬门失败阻断（CLI rc=2）且不产出交付产物（输出目录为空，无假成功），渲染工具缺失显式 `quality.render=unavailable`。默认行为不跑交付级质量门，交付前需显式加 `--verify-quality`，或另行 `pptforge verify` / 渲染 + `check-visual` 验收。
- 超容量页：多元素溢出做元素级拆页；单元素超容量默认 `needs_user`，opt-in `--split-overflow-text` 按段/句拆分（单句超容量、多 run 异构、无句级边界等不安全情况仍回退 `needs_user`）。
- 设计文档：`docs/design/refine-v1-architecture.md`、`docs/design/refine-r3-plan.md`、`docs/design/refine-e2e-verification.md`。

## 文档素材生成（plan / generate）

从 md / txt / docx / pdf 素材离线生成可审阅大纲与交付包（默认规则 fallback，不访问网络；`--replay` 走离线确定性 Replay 后端）：

```bash
# 摄取 + 规划 + 证据（省略 --out/--report 时向 stdout 输出完整规划报告）
pptforge plan --from examples/product/source_docs/ai_ops_market_report.md \
  --out brief.json --report plan-report.json

# 端到端生成原生可编辑 PPTX 交付包 + 真实渲染预览 PNG
pptforge generate --from examples/product/source_docs/ai_ops_market_report.md \
  --out delivery/ --preview-dir previews/

# 离线 Replay 回归（格式 {"responses": {"Director（导演）": "...", "Researcher（研究专家）": "..."}, "default": ""}）
pptforge generate --from examples/product/source_docs/ai_ops_market_report.md \
  --out delivery/ --replay replay.json

# 在交付包内包含 preview/ 逐页渲染 PNG
pptforge generate --from examples/product/source_docs/ai_ops_market_report.md \
  --out delivery/ --preview

# 指定用户 PPTX 模板（只读）：主题色/字体策略/画布/母版版式优先，模板不安全或损坏 rc=2
pptforge generate --from examples/product/source_docs/ai_ops_market_report.md \
  --out delivery/ --template template.pptx --preview
```

- `plan` 支持 `--topic/--audience/--max-pages/--protected-term(可重复)/--replay/--max-attempts`，`--out` 写冻结 `DeckBrief`（`brief.json`），`--report` 写完整规划/证据/provenance 报告。
- `generate` 交付包固定包含 `deck.pptx`、`brief.json`、`evidence.json`、`report.json`（`--out <dir>`；`--report <file>` 可另写一份报告副本；`--preview` 或 `--preview-dir <dir>` 保留真实渲染 PNG）。
- `generate --template <template.pptx>`：模板优先级最高（其次安全默认主题），读取主题色/字体策略/画布尺寸（默认 16:9，支持 4:3/16:10/自定义）；安全继承母版/版式并在 `report.json.template` 记录来源/sha256/主题/画布/版式匹配与回退（调色板对比度不足或字体非微软雅黑体系时按安全规则回退并显式记录 RD001；无模板时 report 结构不变）。模板缺失/损坏/超大/非 PPTX/不安全输入及位于输出树内均 rc=2，原模板只读。版式边界与多画布证据见 `docs/design/gen-004-template-delivery.md`。
- 出片后在 staging 执行静态门、OOXML 预检与真实渲染视觉门（soffice→pdftoppm），结果写入 `report.json.quality`；任一硬门失败或渲染工具不可用均显式阻断（rc=2），原子提交失败回滚，不覆盖已有交付、不留残留产物；源文档只读。`--preview-dir` 须为独立目录。
- 错误统一输出到 stderr（`错误：...`）并返回 rc=2；成功交付包不含时间戳/随机量，重复运行字节一致。设计/字段 schema 与验证证据见 `docs/design/gen-003-cli-delivery.md`。

## 视觉语法：11 个已注册骨架

| 骨架 | 承载的语义 | 图面形态 |
| --- | --- | --- |
| `track` | 沿时间或因果推进的叙事 | 轨迹 + 递进节点，底部结论带 |
| `stat` | 并列的关键指标 | 大数字 + 短分隔线，底部结论带 |
| `topology` | 分层架构 | 层条自上而下，左侧层级标识，层间箭头 |
| `hero` | 封面或全幅概念页 | 图片铺满整页，底部实色带压标题 |
| `split` | 图文对照 | 左侧深色文字栏，右侧照片满高裁剪 |
| `table` | 原生表格对比 | 可编辑表格，表头加深、隔行浅色，总行数上限 8 行（含表头） |
| `chart` | 原生图表趋势 | 原生可编辑图表（柱状/条形/折线/饼图），系列配色取自 theme |
| `flow` | 3–5 步流程/递进 | 确定性流程节点与连接（越界/不足显式报错） |
| `matrix` | 4–6 条 2 列对照矩阵 | 确定性矩阵卡片（越界/不足显式报错） |
| `cover` / `summary` | 稀疏封面/结论页优化 | 确定性稀疏页骨架（RF-026，opt-in optimize 使用） |

页面只声明 `skeleton` 与语义字段，坐标由引擎推导：

```yaml
- role: content
  skeleton: track
  title: 规模化的瓶颈是长程轨迹与治理
  items:
    - name: 误差级联
      desc: 单步高成功率在长链上坍缩
      value: 90% → 12%
  claim: 治理必须内建在运行时
  note: 证据与缺口留档在这里，不占图面
```

未知骨架直接抛错，不静默降级。

## 质量门

静态门（看结构）六类：字体名、投影级字号、元素越界、WCAG 对比度、文本溢出、区域重叠，外加 OOXML 轴 ID 修复。

视觉门（看渲染图）两类，按页型分档：

| 指标 | 内容页阈值 | 说明 |
| --- | --- | --- |
| 墨迹覆盖率 | ≥ 15% | 低于即判空页，抓配图没加载 |
| 最大空白块 | ≤ 28% | 抓“上半屏空一片” |

封面、分隔页单独放宽——那里的留白是设计意图；深底满版页不参与留白判定——背景本身就是元素。

## 设计哲学

- 内容和视觉是两种认知任务，必须分成两条流水线。
- 视觉语法冻结成骨架，模型只选骨架、不写坐标。
- 质量门宁可严，不静默降级；但设计性留白和缺陷性留白分开判，不制造假红。
- 结论先行，证据进备注，图面只放结构化关键词与判断句。

## 状态与路线图

当前是 **P0**，接口在 0.x 不承诺稳定。完整、可核验的能力清单与 Golden 验收定义见 [`docs/status.md`](docs/status.md)。

- 已实现且已验证：
  - YAML→PPTX：实际 CLI 为 `doctor / validate / build / verify / review / check-visual / plan / generate / refine`；11 个已注册骨架（`track / stat / topology / hero / split / table / chart / flow / matrix / cover / summary`，含原生可编辑 table/chart 与图片骨架）；静态门 ST001–ST006、OOXML 包预检与轴 ID 修复、按页型分档的视觉门及真实渲染验证证据（见 `docs/design/render-verification.md`）；角色库（Director/Researcher/Designer/Reviewer/Pipeline）与离线 Replay 闭环。
  - 文档素材链路：GEN-001 摄取（PR #129）、GEN-002 规划/证据（PR #145）、GEN-003 `plan/generate --from` 交付包（PR #148）、GEN-004 `--template`/多画布（PR #151）均已合并；GEN-005 live 评测脚本与报告已入库（PR #150），实际结果诚实记录：生产提示词 plan 4/4 合法、generate 0/4（骨架契约等 F1–F9）、诊断约束骨架 2/4、规则 fallback 对照 4/4，详见 `docs/reviews/live-eval-2026-12-25.md`。
  - Refine v1：`diagnose / plan / transform / normalize / rewrite`；verbatim 保真重建、已确认 normalize 应用、opt-in 段/句级拆页、模板/母版/版式继承与交付包；RF-019 显式 AUTO_SHAPE 保真（PR #124）、RF-020 表格合并/几何与图片裁切/旋转保真（PR #125）、RF-021 opt-in optimize 文本页→`track` 骨架（PR #126）、RF-022 opt-in 交付级质量验证（PR #130）、RF-023 `p:style` 保真 + `preserve-layout` 卡片/多栏 optimize（PR #134）、RF-024 `flow`/`matrix` 骨架（PR #138）、RF-025 字体别名与诊断一致（PR #132）、RF-026 稀疏 cover/summary optimize（PR #147）；RF-018 非 PPT 图片格式仅设计评估（PR #146）。
- 未实现 / 未验证 / 已知缺口：
  - 主 CLI **没有** `inspect / mcp` 命令，也没有 stdio MCP 工具集；文档素材链路已合并，但 Golden B 技术门通过（4 份素材 rules fallback rc=0、静态/OOXML/真实渲染视觉门 passed、Reviewer critical=0）**不等于正式验收通过**：`data_governance` P4 存在逐页回看发现的文本视觉重叠与多处省略号截断，人评签收表仍待人工填写（见 `docs/design/product/golden-acceptance.md` §6.3/§7）。
  - `rewrite` 仅产出建议报告、暂未接入 `transform` 审批应用；live 评测已实际执行并记录失败与边界，生产提示词 live generate 0/4 的缺陷（F1–F9）尚未修复，不能当作 live 生成通过。
  - Refine optimize 默认仍为 `preserve`；RF-023/RF-026 的 `p:style` 保真、卡片/多栏与稀疏 cover/summary optimize 为 opt-in（`--preserve-theme-shapes`），表格/图表/图片等原生内容页 optimize（RF-027）在途未合并；Golden A 4 份 SV 丑稿仍被质量门阻断（rc=2），尚未通过（见 `docs/design/product/golden-acceptance.md` §6.4）；交付级硬门为 opt-in `--verify-quality`（默认不启用）。
  - CI 工作流因上游 collector 401（issue #1297）临时恢复旧 inline workflows（PR #142；此前 PR #140 固定 ref 修复 415，PR #149 draft C0 迁移未合并，不当作已合并）；`render-preview` 为非阻断 job，未安装 fonts-noto-cjk；CI 未接线 Open XML SDK schema 校验（PR #121 的 `close-ticket` 修复已合并，C0 字体/schema 仍待 root 授权核实后写实）。
  - 下一步主线 RF-027（in_progress）→ 重跑 Golden A 四份丑稿 + 人评；并行完成 Golden B 人评签收；C0-BATCH 仍 blocked_root；live 评测 F1–F9 后续卡评估（详见 `docs/status.md`）。

未实现的能力不会写进“已实现”清单。

## 许可证

[MIT](LICENSE)
