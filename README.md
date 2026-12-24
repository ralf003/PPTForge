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
pptforge build examples/sample_spec.yaml -o out.pptx
```

渲染回看并跑视觉门（需要 LibreOffice 与 poppler）：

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

# 单元素超容量文本按段/句自动拆页（opt-in；默认仍 needs_user 人工确认）
pptforge refine plan deck.pptx --split-overflow-text --out plan.json
pptforge refine transform deck.pptx --split-overflow-text --out-dir out/

# 结构化改写建议：离线 Replay 或环境变量 LLM（默认不自动应用）
pptforge refine rewrite deck.pptx --replay replay.json --out rewrite.json
```

- `transform` 的交付包 `out/` 包含 `optimized.pptx`、`report.json`（逐元素映射/覆盖/回退）、`content-map.json`；加 `--preview` 会输出 `preview-before/` 与 `preview-after/` 渲染图。
- 主题/母版/版式优先级：用户模板 > 源稿 > PPTForge 默认主题；不支持的对象、`needs_user` 项在报告里显式列出，不静默丢弃；源文件只读。
- 内容模式：`verbatim`（保真重建，默认）；`normalize`（确定性规范化 + 数字/引号/受保护术语保护；报告未确认不落地，`transform` 需 `--normalize-report` 显式应用，逐项校验 before/sha/受保护项，多 run 异构格式无法无损时拒绝）；`rewrite`（LLM 结构化改写报告，支持 `ReplayBackend` 离线回放与 OpenAI 兼容后端；数字/引用/术语保留，未确认不落地；暂未接入 `transform` 自动应用）。
- 超容量页：多元素溢出做元素级拆页；单元素超容量默认 `needs_user`，opt-in `--split-overflow-text` 按段/句拆分（单句超容量、多 run 异构、无句级边界等不安全情况仍回退 `needs_user`）。
- 设计文档：`docs/design/refine-v1-architecture.md`、`docs/design/refine-r3-plan.md`、`docs/design/refine-e2e-verification.md`。

## 视觉语法：七个骨架

| 骨架 | 承载的语义 | 图面形态 |
| --- | --- | --- |
| `track` | 沿时间或因果推进的叙事 | 轨迹 + 递进节点，底部结论带 |
| `stat` | 并列的关键指标 | 大数字 + 短分隔线，底部结论带 |
| `topology` | 分层架构 | 层条自上而下，左侧层级标识，层间箭头 |
| `hero` | 封面或全幅概念页 | 图片铺满整页，底部实色带压标题 |
| `split` | 图文对照 | 左侧深色文字栏，右侧照片满高裁剪 |
| `table` | 原生表格对比 | 可编辑表格，表头加深、隔行浅色，总行数上限 8 行（含表头） |
| `chart` | 原生图表趋势 | 原生可编辑图表（柱状/条形/折线/饼图），系列配色取自 theme |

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

当前是 **P0**，接口在 0.x 不承诺稳定。

- 已实现：七骨架（含原生 table/chart）、静态质量门（ST001–ST006）与 OOXML 包校验、视觉门算法与真实渲染编排、五角色端到端出 PPTX 与 Deck 级大纲冻结、CLI（build / validate / verify / review / plan / generate / inspect / check-visual / mcp / doctor / refine）、stdio MCP 最小工具集、现有 PPT 优化 Refine v1（diagnose / plan / transform / normalize / rewrite；verbatim 重建、已确认 normalize 应用、opt-in 段/句级拆页、模板/母版继承与交付包）。
- 待环境/后续：真实 LLM 端点 live 质量评测（需配置 `PPTFORGE_LLM_*` 凭据；Replay 离线回归已覆盖）、`rewrite` 建议接入 `transform` 审批应用、CI 字体（fonts-noto-cjk）与 Open XML SDK schema 接线（C0 待授权）、更多黄金样例与 live 渲染回归。

未实现的能力不会写进“已实现”清单。

## 许可证

[MIT](LICENSE)
