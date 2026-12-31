# PPTForge

> 让 AI 产出的 PPT 不再是“卡片格阵 + 满屏小字”，而是一份能直接上台、且每一页都可编辑的 PPTX。

[![CI](https://github.com/ralf003/PPTForge/actions/workflows/ci.yml/badge.svg)](https://github.com/ralf003/PPTForge/actions)
[![License: MIT](https://img.shields.io/badge/License-MIT-blue.svg)](LICENSE)
[![Python 3.11+](https://img.shields.io/badge/python-3.11+-blue.svg)](#30-秒跑通)

## 产品速览

PPTForge 是面向 AI Agent 与工程团队的本地 PPT 生产工具链：声明式语义 → 确定性布局 → 原生可编辑 PPTX → 可执行质量门，替代在线黑盒与截图式 AI PPT。

| 入口 | 用途 |
| --- | --- |
| `pptforge redesign` | PPT/md/txt/docx/pdf → 三风格 HTML + 原生 PPTX（主线）；`pptforge redesign source.md --style swiss --out out/r --preview` |
| `pptforge review` | PPTX 设计评审/可编辑语义门（默认真实渲染+离线 heuristic）；`pptforge review deck.pptx --profile consulting --report out/review.json` |
| `pptforge generate` / `build` | 文档→交付包（保留管线）与声明式 YAML→PPTX；`pptforge generate --from brief.md --out delivery/ --preview` · `pptforge build examples/sample_spec.yaml -o out.pptx` |

> 公开三风格画廊：[`examples/gallery/README.md`](examples/gallery/README.md)（合成公开源稿+可编辑 PPTX+contact sheet，全离线、无私有素材）。

## 安装

Python ≥ 3.11；当前源码安装（PyPI 未发布）：

```bash
python3 -m venv .venv && . .venv/bin/activate
pip install -e .            # 开发/CI：pip install -e ".[dev]"
pptforge --help && pptforge doctor
```

真实渲染/视觉门需本机 `soffice`（LibreOffice）与 `pdftoppm`（poppler），缺失时 `--preview`/默认渲染 `review` 显式失败；离线结构路径可用 `review --no-render`。

## 本地演示与画廊

- 画廊与复现命令：[`examples/gallery/README.md`](examples/gallery/README.md) · 源稿 [`demo_brief.md`](examples/gallery/demo_brief.md)
- 公开合成丑稿 `examples/product/ugly_decks/` · 角色 demo `examples/role_demo/` · 样例 `examples/sample_spec.yaml`

```bash
for style in editorial swiss technical; do
  pptforge redesign examples/gallery/demo_brief.md --style "$style" --out "out/gallery-$style" --preview
done
pptforge review out/gallery-swiss/deck.pptx --profile swiss --report out/review-swiss.json
```

## 限制与安全边界

- **离线与只读**：默认不联网/不调 LLM，仅 `review --critic vlm` 需显式 `PPTFORGE_VISION_*` 并可发起网络请求；输入只读、失败原子回滚不产假交付、报告递归脱敏。
- **模板/品牌**：按「用户模板 > 显式风格 > 源稿品牌 > 内置预设」注入主题色/字体策略/画布/Logo 元数据（AESTH-009）；不完整克隆母版/任意版式几何/图片资产，边界写入 `report.json.limitations`。
- **内容/视觉**：图片为占位框+相对路径（不内嵌源图）；图表按原生形状重绘；默认 `wide` 20×11.25in，标准 13.333×7.5in 密集页有限制；PowerPoint 桌面端未核验。
- **评审与发布**：Heuristic 评审通常 `needs_human`（advisory，不代表人工签收或 Golden 通过）；真实 VLM 未校准；PyPI 未发布；接口 0.x 不承诺稳定。不提交私有稿、素材、字体或密钥。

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

## 设计先行路线（当前主线）

用户否决旧规则化 `optimize`（RF-027 #153 CLOSED）后，当前主线切换为**设计先行/开源组合**（当前 main，已包含 AESTH-005b/007a/007b/008、STYLE-002、AESTH-009 模板/源品牌 tokens 注入与 AESTH-010 内容语义重建）：

- 设计侧：3 套自有风格模板包（editorial / swiss / technical，AESTH-004）+ 通用 HTML 风格模板引擎（STYLE-002：严格 `DeckOutline` → standalone 1920×1080 HTML / 离线 DOM snapshot）+ 内容抽取/大纲映射（AESTH-007a：旧 PPT/md/txt/docx/pdf → `DeckOutline`）。
- 原生侧：浏览器实时 HTML 提取（AESTH-005b）或 DOM snapshot / `NativeDeckBlueprint` → SlideForge 原生适配器（AESTH-003，受控 vendor MIT `pptx_kit.py`）→ 原生可编辑 PPTX（清除 `<p:style>`/阴影、字体/富文本/斜体/字距、notes、原生比例/可编辑语义门、静态/OOXML 校验与原子交付）。
- 评审侧：离线确定性设计评审内核（5 套中文 profile、红线/AI-slop、heuristic/replay/composite，AESTH-001）+ `pptforge review <deck.pptx>`（真实渲染 contact sheet、可编辑语义门、可选 VLM adapter，AESTH-002）。
- **当前 main 可用**：`pptforge redesign`（`--style`/`--template`/`--preview`）、`pptforge design html-to-pptx`、`pptforge review`；默认 `wide`，`--preview` 视觉门阻断（失败 rc=2），Heuristic 为 advisory；`--template`/源稿品牌已注入 tokens 与 Logo 元数据（AESTH-009，不继承母版几何）；旧命令保留。
- **验证边界**：本地 `redesign-v2` 7 稿（真实私有稿 × 三风格 + 4 份源文档 × swiss）全部 rc=0、visual 0 issues、native/edit=1.0、notes 全页、`design-review` verdict=`needs_human`（私有 100.0、文档 94.6–98.2）；**标准 13.333×7.5in 密集页仍有字号/溢出限制，`wide` 20×11.25in 是当前唯一合格主交付画布；PowerPoint 桌面端未核；模板/源品牌注入未完成；真实 VLM 视觉评审/校准仅本地 mock；人工盲评 0 份（目标 ≥4/5“可直接交付或小改”），新路线技术闭环通过但正式 Golden A/B 尚未通过。** 详见 [`docs/status.md`](docs/status.md)、[`docs/design/product/golden-acceptance.md`](docs/design/product/golden-acceptance.md)、[`docs/design/redesign-pipeline.md`](docs/design/redesign-pipeline.md)、[`docs/design/redesign-quality-calibration.md`](docs/design/redesign-quality-calibration.md)、[`docs/design/content-outline.md`](docs/design/content-outline.md)、[`docs/design/design-review-core.md`](docs/design/design-review-core.md)、[`docs/design/design-review-cli.md`](docs/design/design-review-cli.md)、[`docs/design/native-adapter.md`](docs/design/native-adapter.md)、[`docs/design/design-template-priority.md`](docs/design/design-template-priority.md)、[`docs/design/html-native-bridge.md`](docs/design/html-native-bridge.md)、[`docs/design/style-002-html-template-engine.md`](docs/design/style-002-html-template-engine.md)。

### 设计先行路线可用命令

```bash
# 一条命令端到端重设计（旧 PPT / md / txt / docx / pdf → 原生可编辑 PPTX + HTML/报告/预览交付包）
pptforge redesign deck.pptx --style swiss --out out/redesign --preview
pptforge redesign examples/product/source_docs/ai_ops_market_report.md \
  --style editorial --out out/doc-redesign --preview
# 输出：deck.pptx, deck.html, outline.json, design-review.json, editable-map.json,
#       conversion-report.json, report.json；--preview 另含 preview/ 与 contact-sheet.png
# 硬门：adapter static/OOXML/semantic/policy + editability；--preview 时渲染视觉门阻断（失败 rc=2）
# advisory：design-review（heuristic verdict=needs_human，不阻断，不伪报 pass）

# PPTX 设计评审（默认离线 heuristic + 真实渲染；也支持 --critic replay / vlm、--no-render）
pptforge review deck.pptx --profile consulting \
  --report design-review.json --markdown critique.md

# 可编辑语义门阻断（原生比例/逐页 notes；失败强制 verdict=fail、rc=2）
pptforge review deck.pptx --no-render --native-mode

# HTML 实时提取（需系统 Playwright+Chrome 或 --extractor）或离线 DOM snapshot / NativeDeckBlueprint → 原生 PPTX
pptforge design html-to-pptx deck.html --out out/native --canvas wide
pptforge design html-to-pptx deck.snapshot.json --out out/native --canvas wide
```

- `--critic vlm` 需 `PPTFORGE_VISION_BASE_URL/API_KEY/MODEL`，是唯一会发起网络请求的评审路径；当前仅本地 mock 测试，未做真实 VLM 校准。
- `redesign` 默认 `wide`；标准 13.333×7.5in 密集页有限制；`--template` 已注入主题色/字体/画布与 Logo 元数据（AESTH-009，母版几何不继承）。
- `design html-to-pptx` 的 `--canvas standard` 为 13.333×7.5in 默认、密集稿保真建议 `--canvas wide`；实时 `.html` 提取默认 Chromium 沙箱/网络阻断/栅格隔离，安全边界写入 `report.security`，工具缺失显式报 `html_extraction_not_available`。

## 评审委员会（YAML spec）

不渲染也能先跑评审委员会（结构/契约规则检查），逐条列出 findings（`review <deck.pptx>` 会进入上面的设计评审）：

```bash
pptforge review examples/sample_spec.yaml          # 文本 findings
pptforge review examples/sample_spec.yaml --json   # JSON 输出
```

## 现有 PPT 优化（Refine v1，旧管线保留）

除了从 YAML 生成，PPTForge 也能只读地分析并重建**已有的** `.pptx`。旧规则化 `--strategy optimize`（RF-021/023/026）已被用户否决并暂停（RF-027 #153 CLOSED），由设计先行新路线取代；以下 optimize 命令仅保留历史兼容，不构成当前交付主线或 Golden 通过依据。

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
- 优化策略：默认 `--strategy preserve`（保真重建）；旧规则化 `--strategy optimize`（RF-021/023/026，含 `p:style` 保真与稀疏 cover/summary 重排）代码已合并但路线被用户否决/暂停（RF-027 #153 CLOSED），仅保留历史兼容；旧 Golden A 冻结且尚未通过，当前主线改用设计先行新路线（见上文）。
- 交付验证边界：`refine transform --verify-quality`（opt-in，默认不启用）在 staging 执行静态门/OOXML/真实渲染视觉门并写入 `report.json.quality`；硬门失败阻断（CLI rc=2）且不产出交付目录，渲染工具缺失显式 `quality.render=unavailable`。默认行为不跑交付级质量门，交付前需显式加 `--verify-quality`，或另行 `pptforge verify` / 渲染 + `check-visual` 验收。
- 超容量页：多元素溢出做元素级拆页；单元素超容量默认 `needs_user`，opt-in `--split-overflow-text` 按段/句拆分（单句超容量、多 run 异构、无句级边界等不安全情况仍回退 `needs_user`）。
- 设计文档：`docs/design/refine-v1-architecture.md`、`docs/design/refine-r3-plan.md`、`docs/design/refine-e2e-verification.md`。

## 文档素材生成（plan / generate，旧生成管线保留）

GEN-001..005 已合并，`plan/generate` 命令可用；该链路保留为旧生成管线，非当前设计先行主线。GEN-005 live 评测已实际执行（`completed_with_failures`：生产提示词 generate 0/4 因不支持骨架阻断、诊断约束 2/4 全门禁通过、规则 fallback 4/4 通过；详见 [`docs/reviews/live-eval-2026-12-25.md`](docs/reviews/live-eval-2026-12-25.md)）；Golden B 尚未通过，待新路线复验。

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

## 视觉语法：11 个声明式骨架（旧 YAML 管线保留）

| 骨架 | 承载的语义 | 图面形态 |
| --- | --- | --- |
| `track` | 沿时间或因果推进的叙事 | 轨迹 + 递进节点，底部结论带 |
| `stat` | 并列的关键指标 | 大数字 + 短分隔线，底部结论带 |
| `topology` | 分层架构 | 层条自上而下，左侧层级标识，层间箭头 |
| `hero` | 封面或全幅概念页 | 图片铺满整页，底部实色带压标题 |
| `split` | 图文对照 | 左侧深色文字栏，右侧照片满高裁剪 |
| `table` | 原生表格对比 | 可编辑表格，表头加深、隔行浅色，总行数上限 8 行（含表头） |
| `chart` | 原生图表趋势 | 原生可编辑图表（柱状/条形/折线/饼图），系列配色取自 theme |
| `flow` | 3–5 步顺序流程 | 横向等宽步骤卡 + 编号徽标 + 箭头，可选底部结论带 |
| `matrix` | 4–6 条 2 列并列矩阵 | 2 列卡片矩阵，可选底部结论带 |
| `cover` | 稀疏封面重排 | 深底满版 + 强调竖条大标题/副标题/元信息行 |
| `summary` | 稀疏结论页重排 | 深底满版 + 强调竖条 + 逐行结论要点 |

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

设计先行新路线另有 `pptforge redesign` 的一条命令交付（adapter 静态/OOXML/语义/策略 + 可编辑语义门；`--preview` 时视觉门为阻断硬门；离线 `design-review` 为 advisory、verdict 通常 `needs_human`，不伪报 pass）、`pptforge review` 的设计评审（红线/AI-slop/7 维度评分/可审核结论）与可编辑语义门（原生比例、文本可编辑、notes、字体族/有效字号、SVG-only blip、外部关系）；详见 [`docs/design/design-review-cli.md`](docs/design/design-review-cli.md)、[`docs/design/redesign-pipeline.md`](docs/design/redesign-pipeline.md)。

## 设计哲学

- 内容和视觉是两种认知任务，必须分成两条流水线。
- 视觉语法冻结成骨架，模型只选骨架、不写坐标。
- 质量门宁可严，不静默降级；但设计性留白和缺陷性留白分开判，不制造假红。
- 结论先行，证据进备注，图面只放结构化关键词与判断句。

## 状态与路线图

当前是 **P0**，接口在 0.x 不承诺稳定。完整、可核验能力清单与 Golden 验收定义见 [`docs/status.md`](docs/status.md)、[`docs/design/product/delivery-plan.md`](docs/design/product/delivery-plan.md)、[`docs/design/product/golden-acceptance.md`](docs/design/product/golden-acceptance.md)。

- **当前主线（设计先行新路线，已合并到 `origin/main` `390cab3`）**：AESTH-001 设计评审内核、AESTH-002 `review` CLI/渲染/可编辑语义门/VLM adapter（仅 mock 测试）、AESTH-003 SlideForge 原生适配器、AESTH-004 模板优先级与 3 stylepacks、AESTH-006a/b 原生保真与门禁校准、AESTH-005a/b HTML→原生桥接（`design html-to-pptx`，含实时 `.html` 提取/安全隔离）、STYLE-002 通用 HTML 模板引擎、AESTH-007a 内容→outline 映射、AESTH-007b 端到端 `redesign` CLI、AESTH-008 分页/稀疏页布局与阻断式视觉门、DOC-004；C0 #156（`9919e88`）已完成 base-ref 修复、`fonts-noto-cjk` 与 Open XML SDK schema 门接入。
- **保留的旧管线（非主线）**：YAML→PPTX（实际 CLI 为 `doctor / validate / build / verify / review / check-visual / plan / generate / refine / design / redesign`；11 骨架含 flow/matrix/cover/summary；静态门 ST001–ST006、OOXML 预检、按页型分档视觉门及真实渲染证据）；Refine v1（`diagnose / plan / transform / normalize / rewrite` 保真/规范化/拆页/质量验证）；文档生成旧管线 GEN-001..005（`plan/generate --from`，含模板/多画布；GEN-005 live 端点评测已执行并如实留档 `completed_with_failures`）；SV-001/SV-002 Golden 语料仅语料与验收入口。
- **未实现 / 未验证 / 已知缺口**：
  - **AESTH-009 tokens 注入已实现**（主题色/字体/画布/Logo 元数据）；完整母版/版式几何与图片字体资产复制未实现。
  - **人工盲评 / Golden A/B 正式验收**：本地 `redesign-v2` 7 稿技术闭环通过（rc=0/visual 0 issues/native=1/edit=1/notes 全页/needs_human），但人工盲评 **0 份**（目标 ≥4/5“可直接交付或小改”），新路线正式 Golden A/B **尚未通过**；旧路线 Golden A 冻结；验收步骤见 `golden-acceptance.md` §3.5。
  - 标准 13.333×7.5in 密集页仍有字号/溢出问题，`wide` 20×11.25in 是当前唯一合格主交付画布（也是 redesign 默认）；默认 profile 未定稿；PowerPoint 桌面端未核验。
  - 真实 VLM 视觉评审/校准未完成（仅本地 mock，profile 阈值未统计校准）；Heuristic 不判断纯审美、redesign 中为 advisory；旧规则化 optimize 已暂停/被取代（RF-027 #153 CLOSED）。
  - 旧 Golden B 仅有老管线 GEN-001..005/GEN-005 证据（生产提示词 generate 0/4、诊断 2/4、规则 fallback 4/4），待新路线复验；`rewrite` 仅建议报告未自动应用；主 CLI **没有** `inspect / mcp` 命令，也没有 stdio MCP 工具集；外部用户验收/分发尚未完成。
  - 旧 inline workflows 仍因上游 collector 401（issue #1297）临时保留（PR #142）；#149 draft（迁移最新 change-harness templates）待推进；C0 #156 已完成字体/schema 接入。
  - 下一步：人工盲评/Golden A/B（0→≥4/5）→ 模板母版深度继承/AESTH-013 → 真实 VLM/PowerPoint/标准画布核验 → 对外分发。

未实现的能力不会写进“已实现”清单。

## 许可证

[MIT](LICENSE)
