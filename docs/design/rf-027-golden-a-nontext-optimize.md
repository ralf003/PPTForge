# RF-027：Golden A 原生对象内容页 opt-in optimize（表格/图表/图片）

状态：**技术验收通过（4 份 SV 丑稿全部静态门/OOXML/真实渲染视觉门通过）；人评尚未签收**。
分支：`agent/rf027-golden-a-nontext-20261225-1815`；开发基线：`6b32e62`
（RF-023/RF-026），并在交付前合并最新 `origin/main = 3454acd`
（GEN-005 #150，GEN-001..005 已合）后复验全部测试与 Golden A 技术验收。
日期：2026-12-25。

范围：仅关闭 opt-in `--strategy optimize --preserve-theme-shapes` 路径下含原生
table/chart/picture 的内容页技术缺口；不修改 `models.py` / `theme.py` 公共契约，
不新增骨架名称（因此无需改 `REGISTRY` / `models.SKELETONS`），不新增依赖，
不改旧测试与 `examples/**` 语料。

## 1. 实现摘要

### 1.1 保真提取（`refine/ir.py`、`refine/extract.py`）
- 表格：保留 `table_rows`（合并 origin 文本）、列宽/行高、合并区域、
  `table_style_id` / `table_style_flags`，新增每格 `TableCellStyle`
  （填充色、字体名/字号、粗斜体、文字颜色、对齐），仅作为附加可选字段，旧 IR 兼容。
- 图表：保留类型/标题/分类/系列/数据，新增源默认字体名/字号元数据
  （`chart_font_name` / `chart_font_size_pt`），用于投影级字号差异诚实记录与信号判断。
- 图片：沿用既有 `media_part/media_sha256`、四边 crop、旋转、alt、名称。

### 1.2 确定性优化路径（`refine/optimize.py`、`refine/transform.py`、`engine/skeletons.py`）
- **原生对象语义重排模式 `native-content-v1`**
  （`skeleton=preserve-layout`，复用 layout-optimize 渲染管线）：
  - 仅当 `preserve_theme_shapes=True`、`role_hint=content`、含原生 table/chart/picture，
    且页面存在风格/字号/溢出/重叠/原生字体等可优化信号时触发；
  - 标题、正文、要点、图注、注释分语义角色，布局坐标全部来自
    `engine/skeletons.py::NATIVE_LAYOUT` token（按画布比例换算），颜色全部来自
    `theme.palette`；
  - 文本文本重排为 Microsoft YaHei（latin/ea/cs）与投影级字号（>=13pt），
    保持全部段落/文本/数字/引用/术语不变；超容文本确定性重排到安全区，
    P5 溢出长文本在左图右文布局下 18pt 完整容纳，不再 split；
  - 表格按原列宽/行高比例、合并区域、style id/flags 重建，保留源单元格显式填充/文字颜色，
    统一单元格字体与字号（语义布局 18pt；主题卡片位置 18pt）；
  - 图表按原类型/标题/分类/系列/数据重建，系列/数据点使用主题色，图表 XML 中全部
    `a:defRPr`/`a:rPr` 统一 YaHei latin/ea/cs 且字号 >=13pt；保存前调用
    `fix_chart_axis_ids` 修正轴 ID；
  - 图片复用原媒体字节并恢复 crop/rotation/alt/名称，旋转外接范围做画布安全收缩检查；
  - 生成布局装饰（标题强调条、图表/图注底色面板）使用剥离 `p:style` 的确定性形状。
- **原地布局优化 `layout-optimize-v1` 扩展**：允许 `table/chart/picture` 作为原生对象
  参与卡片/多栏页（`theme_card_audit_ugly` P3），保持原几何与 `p:style` 自动形状，
  文本/表格/图表统一投影级字体字号，原生对象不被丢弃或降级。
- **旧行为边界**：未传 `--preserve-theme-shapes` 或默认 `preserve` 行为不变；
  干净的原生表格页（如旧测试 `_complex_table_source`）继续显式回退
  `OPT-001`（`含非文本对象（table）`），不改变 base-ref 契约；
  非纯色/渐变背景、缺标题、超容量、降级/不支持对象等显式返回原因并回退原版式，不静默丢对象。

### 1.3 静态门（`gates/checks.py`）
在原有文本检查外新增：
- 表格单元格显式字体名（latin/ea/cs）/字号下限 13pt、单元格文字与填充对比度；
- 图表 XML 全部 `a:defRPr`/`a:rPr` 的显式字号下限 13pt 与字体名合法性。
原有文本字体/字号/越界/对比度/溢出/重叠检查保持不变。

## 2. Golden A 技术验收实测

环境：干净 venv `/home/10053917/civenv-rf027`（Python 3.11.15、python-pptx 1.0.2、
Pillow 13.0.0）；`pptforge doctor` rc=0，soffice/pdftoppm 可用，本地 Microsoft YaHei 命中。
临时产物位于 `/home/10053917/tmp-rf027/golden-a-final/`（不入库）。

每份 fixture 执行：
```bash
pptforge refine diagnose examples/product/ugly_decks/<deck>.pptx \
  --preserve-theme-shapes --report <dir>/diagnose.json --markdown <dir>/diagnose.md
pptforge refine plan examples/product/ugly_decks/<deck>.pptx \
  --strategy optimize --preserve-theme-shapes --out <dir>/plan.json
pptforge refine transform examples/product/ugly_decks/<deck>.pptx \
  --strategy optimize --preserve-theme-shapes --verify-quality --preview \
  --out-dir <dir>/deliver
```
四份均 `diagnose_rc=0`、`plan_rc=0`、`transform_rc=0`，输出“交付质量门通过：
静态门/OOXML/视觉门”。交付目录均含 `optimized.pptx`、`report.json`、
`content-map.json`、`preview-before/`、`preview-after/`。

fixture SHA-256：
- `quarterly_review_ugly.pptx`: `154648451010fdd2d1bb0d8a7d081378fe058de58702451abd78002cd6939dd3`
- `market_insight_ugly.pptx`: `46c5715decda3623393599fd2e44b61b60e2cf0a6ac6db6e689aa0003b0c8942`
- `product_launch_ugly.pptx`: `6f403ee8adc80294c7e2c55d369bd52b0f0ae5b5ab9ca4e224990a47f8c9be6d`
- `theme_card_audit_ugly.pptx`: `4de9671759290c3acc684738f8e8975e25278f31be76e8a435a45627e5d81e21`

### 2.1 总表

| fixture | 页数/角色 | plan/transform fallback | coverage(unsupported/needs_user) | 静态 issues | OOXML | 视觉门逐页 ink/blank | `--verify-quality` | 逐页回看 |
| --- | --- | --- | --- | --- | --- | --- | --- | --- |
| `quarterly_review_ugly` | 6：cover,content×4,summary | 0 / 0 | 22/22 preserved；0/0 | 0 | ok=True, 0 issues | P1 8.19%/33.69%；P2 26.42%/22.36%；P3 31.50%/12.22%；P4 56.35%/13.47%；P5 44.58%/17.24%；P6 4.17%/41.85% | rc=0，quality.ok=true，render=passed，visual=passed | 6/6 无溢出/重叠/异常留白；表格/柱状图/图片完整清晰 |
| `market_insight_ugly` | 6：cover,content×4,summary | 0 / 0 | 22/22 preserved；0/0 | 0 | ok=True, 0 issues | P1 7.26%/32.67%；P2 26.90%/22.36%；P3 23.92%/12.69%；P4 55.92%/14.17%；P5 36.27%/18.89%；P6 3.25%/41.85% | rc=0，quality.ok=true，render=passed，visual=passed | 6/6 无溢出/重叠/异常留白；合并表格/折线图/图片完整清晰 |
| `product_launch_ugly` | 6：cover,content×4,summary | 0 / 0 | 22/22 preserved；0/0 | 0 | ok=True, 0 issues | P1 7.95%/32.67%；P2 27.39%/21.19%；P3 32.72%/14.31%；P4 55.46%/15.83%；P5 42.58%/18.89%；P6 3.72%/41.85% | rc=0，quality.ok=true，render=passed，visual=passed | 6/6 无溢出/重叠/异常留白；合并表格/饼图/图片完整清晰 |
| `theme_card_audit_ugly` | 4：cover,content×3 | 0 / 0 | 38/38 preserved；0/0 | 0 | ok=True, 0 issues | P1 37.53%/26.25%；P2 67.41%/7.78%；P3 43.21%/10.83%；P4 62.11%/10.56% | rc=0，quality.ok=true，render=passed，visual=passed | 4/4 无溢出/重叠/异常留白；p:style 卡片与表格/图表完整清晰 |

说明：
- 3 份通用丑稿 P3/P4/P5 的 `optimized_page.mode` 均为 `native-content-v1`，
  P1/P6 为 RF-026 的 `sparse-page-v1`，P2 为 `track`；`theme_card_audit_ugly`
  全部 4 页为 `layout-optimize-v1`（P3 含 native_table/native_chart 角色）。
- `diagnose`：3 份通用丑稿 35 findings（全部 critical）；`theme_card_audit_ugly`
  24 findings（21 critical + 3 warning），均被优化路径消除（产物静态 issues=0）。
- 视觉门阈值为按角色分档：cover 墨迹≥2%/空白≤72%、content ≥15%/≤28%、
  summary ≥2%/≤60%；`run_visual_gates` 逐页 issues 均为空。
- 渲染环境为 LibreOffice 7.3.3.2 → PDF → PNG（110dpi），不等同 Microsoft PowerPoint；
  本地逐页多模态回看 22 页均未发现溢出、重叠、异常留白，字体回退已由本地 YaHei 命中避免。

### 2.2 内容与对象保真抽查

四份产物（源文件只读，SHA-256 前后一致）：
- 文本/数字/备注：源文本 multiset 零丢失；数字 multiset 相等（通用稿 22 项/份，
  主题稿含 9/10/11/13/18 等占位数字、阶段/指标/日期）；notes 逐页完全一致
  （通用稿 6 页迁移 6，主题稿 4 页迁移 4）。
- 表格：网格文本、合并区域、列宽/行高比例、`tableStyleId`、语义 flags 全部一致；
  源单元格显式填充与文字颜色保留；输出单元格字体统一 Microsoft YaHei，
  投影字号 18pt（源 9–10pt）。源合并单元格示例：
  quarterly/product 行 4 跨 2 列、market 行 3–4 跨 2 行、theme P3 无合并；
  四份均一致。
- 图表：类型/标题/分类/系列名/数值逐项一致：
  `quarterly` COLUMN_CLUSTERED「收入 / 毛利（万元）」2 系列 4 分类；
  `market` LINE「月度线索 / 转化」2 系列 5 分类；
  `product` PIE「首发渠道占比」1 系列 4 分类；
  `theme P3` COLUMN_CLUSTERED「占位指标趋势（合成）」2 系列 3 分类。
  图表 XML 全部文字节点 latin/ea/cs = Microsoft YaHei，字号 13–16pt。
- 图片：3 份通用稿各 1 张，媒体字节 SHA-256 与源完全一致，`media_reused=1`；
  名称、四边 crop、旋转（12° / -8° 即 352° / 18°）、alt 文本逐项一致。
- 全局字体：产物所有可见文本（含表格）latin/ea/cs = Microsoft YaHei；
  字号范围：quarterly 13–45pt、market/product 13–54pt、theme 13–18pt。

### 2.3 P5 溢出/重叠文本处理

原 P5 长文本（约 190 字）位于 3.0×0.85in 小框且与“重点”文本框重叠，诊断 ST005/ST006。
优化路径采用确定性左图右文语义布局：标题区、旋转安全图片区、右侧 tint 面板
（要点 22pt + 正文 18pt）、图下注释区；长文本按段装箱自动缩小到可容纳的最大
合法字号仍为 18pt、无截断。页面不再触发 split，因此产物保持 6 页，角色为
`cover,content,content,content,content,summary`（theme 稿 4 页）。无文本丢失，
无溢出/重叠。

## 3. 测试与静态验证

干净 venv `/home/10053917/civenv-rf027`（`uv venv` + `uv pip install -e '.[dev]'`）：
- `pptforge doctor`：rc=0，环境就绪。
- `python3 -m ruff check src tests`：All checks passed。
- `python3 -m mypy src`：Success，no issues in 54 source files。
- `python3 -m pytest`：**715 passed**（含既有测试原样通过；无 skip/skipif；
  新文件 `tests/test_rf027_golden_nontext.py` 11 个用例通过；合并 `3454acd` 后复跑）。

新增 `tests/test_rf027_golden_nontext.py` 覆盖：
1. 表格单元格样式 / 图表默认字体提取与 IR 校验；
2. `native-content-v1` 规格确定性、角色、token 几何（`NATIVE_LAYOUT`）、尺寸记录；
3. 合成原生样张 optimize 全链路：coverage/静态门/OOXML/字体统一/内容与对象保真；
   `verify_quality` 有/无渲染工具双分支（本地 soffice 分支真实 `run_visual_gates` 全页通过；
   无工具分支显式 `render=unavailable` 且静态/OOXML 通过，不假通过）；
4. `theme_card_audit_ugly` P3 混合页 `layout-optimize-v1` 原生表格/图表保留、
   `p:style` 计数保留、字号 18/13pt；
5. 干净原生表格页旧行为兼容边界（OPT-001 + “非文本对象”）；
6. 默认 preserve / 未 opt-in optimize 旧行为保持（原生对象与文本全保留）；
7. 错误路径（超长文本/缺几何/非纯色背景/降级对象/缺标题显式回退，不丢字）；
8. 篡改优化规格被 transform 拒绝；
9. 静态门新增表格/图表字体字号检查；
10. 无渲染工具强制分支（monkeypatch `_missing_render_tools`）；
11. 4 份既有 `examples/product/ugly_decks/` 只读 fixture 回归（静态/OOXML/保真；
    本地有 soffice 时对一份 fixture 补充真实渲染视觉门；其余渲染验收见上文实测记录）。

## 4. 遗留与边界

- **人评尚未签收**：Golden A 验收 §3.2 第 7 项需人工确认“可直接交付/需小改”；
  本文件只记录技术门禁与多模态回看结论，不代替人评。
- 渲染为 LibreOffice 7.3.3.2 结果，PowerPoint 字体度量可能略有差异；
  本地 Microsoft YaHei 可用，未见回退。
- 干净（无低字号/非雅黑/溢出/重叠等信号）的原生表格页保持旧行为回退保留原版式，
  这是保留 base-ref 旧测试契约的显式边界；只有真实丑稿信号触发语义重排。
- 不可安全自动处理的页面（非纯色背景、缺标题、超过安全容量、降级/不支持对象等）
  显式 OPT-001/needs_user，由人工处理；不会静默降级或丢弃原生对象。
- 输出文本/数字/notes 与原生对象数据保真已自动核对；PNG 临时产物及报告位于
  `/home/10053917/tmp-rf027/golden-a-final/`，未入库。
