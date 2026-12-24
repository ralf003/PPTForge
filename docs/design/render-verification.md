# 真实渲染验证记录（RF-015，2026-12-24）

用本机真实渲染链路（LibreOffice → PDF → PNG）对 PPTForge 的 **Generate** 与 **Refine** 输出做视觉门与逐页人工回看。
本记录只写实测结果；未在本轮验证的能力不写入结论。

## 环境

- `pptforge doctor`：Python 3.11.15、python-pptx 1.0.2、PyYAML 6.0.5、`soffice` `/usr/local/bin/soffice`（LibreOffice 7.3.3.2）、字体 Microsoft YaHei 本地可用（`fc-match "Microsoft YaHei"` → `msyh.ttc`）。
- 渲染命令：`soffice --headless --convert-to pdf --outdir <dir> deck.pptx` → `pdftoppm -png -r 110 deck.pdf slide`。
- 视觉门：`pptforge check-visual <pngs> --roles <逐页 role>`（按页型分档阈值）；逐页 PNG 已人工回看。
- 说明：LibreOffice 与 PowerPoint 的排版引擎不同，结果不等同于 Microsoft PowerPoint 逐像素一致；字体已使用本机微软雅黑。

## 1. Generate：`examples/sample_spec.yaml`

命令：`pptforge build examples/sample_spec.yaml -o /tmp/rf015/sample.pptx`（6 页）→ 渲染 → 视觉门
（roles: `cover,section,content,section,content,summary`）。

| 页 | 类型 | 墨迹 | 最大空白块 | 结果 |
| --- | --- | --- | --- | --- |
| P1 | cover | 8.0% | 45.9% | 通过（封面分档） |
| P2 | section | 3.7% | 45.6% | 通过（分隔页分档） |
| P3 | content | 30.5% | 17.1% | 通过 |
| P4 | section | 2.7% | 62.5% | 通过（分隔页分档） |
| P5 | content | 29.8% | 18.1% | 通过 |
| P6 | summary | 4.1% | 52.5% | 通过（结论页分档） |

逐页回看：P1 深底封面标题/副标题清晰；P2/P4 分隔页留白为设计意图；P3/P5 `track` 骨架三段挑战 + 轨迹线/节点 + 底部深色结论带，无文字溢出、无重叠；P6 结论页两条结论可读。
**结论：Generate 路径真实渲染与视觉门通过。**

## 2. Refine verbatim：`sample.pptx` → `pptforge refine transform`

命令：
`pptforge refine diagnose /tmp/rf015/sample.pptx --report ...` → 6 页，23 条发现（全部 `RD002` 不支持对象）
→ `pptforge refine plan ... --out ...` → 6 页均为 `layout`，`needs_user=[]`
→ `pptforge refine transform ... --out-dir deliver_verbatim --preview`。

实测结果：
- 交付 `optimized.pptx` 6 页；覆盖 `preserved 28/51`，`unsupported 23`（全部为 `shape_type=AUTO_SHAPE (1)`，即 PPTForge 自己生成的背景色块、标题竖条、轨迹线/节点、结论带等装饰形状）。
- `preview-after` 视觉门**未通过**：P1 墨迹 1.4%、P2 1.1%、P3 7.2%/最大空白 41.9%、P4 1.1%、P5 6.5%/41.9%、P6 2.1%/52.5%。
- 逐页回看：文字全部保留，但装饰形状全部消失——P3/P5 轨迹线、圆点、标题竖条、底部深色结论带丢失；P6 深色背景丢失后青色文字落在白底上（对比度风险）。

**缺陷定性：高优先级（阻断 Refine 对 PPTForge 自产稿及常见装饰形状稿的可用性）**。根因：`refine/extract.py` 将 `AUTO_SHAPE` 归为 `kind="other"`/`unsupported`，`plan/transform` 不重建。
已登记 **RF-019（P0）**：扩展 IR 与 extract→plan→transform 原生保留 AUTO_SHAPE（几何/填充/线条/旋转/名称，含纯装饰无文本形状；带复杂效果无法无损时显式 needs_user，不静默丢弃），并以本 fixture 真实渲染回归。

## 3. Refine normalize 应用（含噪声触发元素级拆页）

源：对 `sample.pptx` 第 3 页所有文本 run 追加首尾空格与重复逗号（`noisy.pptx`）。

命令：
`pptforge refine normalize noisy.pptx --confirm --out noisy_norm.json`（status=confirmed，17 changes）
→ `pptforge refine transform noisy.pptx --content-mode normalize --normalize-report noisy_norm.json --out-dir deliver_norm --preview`。

实测结果：
- 计划把第 3 页拆为 2 页（噪声文本使估算超容量）：`pages = [(1,layout), (2,layout), (3,split→3,4), (4,layout→5), (5,layout→6), (6,layout→7)]`，`needs_user=[]`。
- 输出 7 页；覆盖 `preserved 28/51`、`unsupported 23`（同 §2 的 AUTO_SHAPE 缺失，RF-019 覆盖）。
- 逐页回看：规范化变更已应用（重复逗号折叠、首尾空白移除），拆页后的两页文本无裁剪/溢出。
- **结论**：normalize 确认报告应用 + 拆页链路在真实渲染下工作正常；视觉门失败仍由同一 AUTO_SHAPE 缺失引起。

## 4. Refine split-overflow-text（RF-013 opt-in 拆页）

源：单页裸文本框（4.0in × 0.8in，20pt，12 句中文，`overflow.pptx`）。

命令：`pptforge refine plan overflow.pptx --split-overflow-text --out ...` → `action=split`, `target_pages=[1..6]`, 6 fragments, `needs_user=[]`；
`pptforge refine transform overflow.pptx --split-overflow-text --out-dir deliver_split --preview` → 6 页 `preserved 6/6`。

实测结果：
- 渲染 6 页，每页 2 句、文字在框内无裁剪/溢出，片段拼接还原原文（12 句）。
- 视觉门（按 content 阈值）失败（墨迹 0.8%、空白 81.1%）：源文件本身是裸文本框白底，无设计元素；
  该失败反映输入设计缺失，不是拆页结构缺陷。**拆页视觉效果本身通过人工回看。**

## 5. 结论与后续

- Generate 路径：真实渲染 6 页通过视觉门与逐页回看，可直接作为当前可用基线。
- Refine 路径：normalize 应用与 opt-in 拆页在真实渲染下可用（交付包生成与模板继承本轮未单独验证，不列入结论）；**存在阻断级缺陷：AUTO_SHAPE 装饰形状在重建中丢失**（对 PPTForge 自产稿 28/51 preserved，视觉门失败）。
- 下一步：优先实现并验证 **RF-019**；修复后重跑本记录 §2/§3 同一命令，要求 `optimized.pptx` 渲染视觉门通过（或仅剩与源稿一致的合理分档差异），并更新本文。
