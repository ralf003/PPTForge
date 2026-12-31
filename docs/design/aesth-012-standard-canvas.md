# AESTH-012 标准画布（13.333×7.5in）MVP 审计与修复

## 范围与修复
- standard 画布下 `html_template`/`stylepacks` 新元素最小可用：正文 ≥18pt、全局下限 ≥13pt；不改 `content_semantics`/`content_outline`。
- 正文字号下限：diagram 节点标签、statement 台账值、timeline 正文、metric-band 标签/上下文、matrix 表头/行标签/单元格、pull-quote attribution、三风格 bullets 正文（含密集多栏选档）统一按 `body` 36px=18pt 兜底；caption/footnote/脚注保留 13pt 下限。
- 极小高度退化：statement 值框不足一正文行时回退 13pt；矩阵角头提升到 18pt；diagram 群组标签保持 13pt 注记档，避免 editorial 架构页退化 fallback。

## 验证（公开 demo，standard）
- 三风格 `verify_delivery_quality`：`ok=true`、0 visual issues；ink editorial 15.2–50.0%、swiss 16.8–49.1%、technical 14.6–43.5%；max empty 26.7/25.6/30.0%。
- 原生门全过：static/OOXML/semantic/editability；min_font 13pt；native/edit=1.0；13.333×7.5in。
- 回归：`tests/test_aesth012_standard_canvas.py`（公开 demo、密集元素 36px 下限、原生标准画布门）。
- 本地渲染：`/home/10053917/PPTForge_demo/aesth012-standard-canvas/`（三风格 PPTX/HTML/PNG/contact-sheet/report.json）。

## 后续项
- editorial 4 条长 bullets 仍单列；合成密集 8 页审计 P7 ink 11% <15%，需长条目两栏/垂直填充自适应。
- 12+ 条超长 bullets 仍保留既有 `>12` footnote 选档兜底（wide 19.5pt 达标，standard 会低于 18pt），需后续分页/流式排版解决。
- 极端长标签 diagram fallback/裁断策略与标准密集语料批量验收留待后续片。
