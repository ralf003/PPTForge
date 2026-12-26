# AESTH-009：模板 / 源稿品牌 token 注入

- 日期：2026-12-26
- 分支：`agent/aesth009-template-brand-injection-20261226-1650`
- 基线：`origin/main` `390cab3`（AESTH-007b/008 redesign 已合）
- 范围：`src/pptforge/design/html_template.py`、`src/pptforge/design/redesign.py`、`src/pptforge/cli.py`（帮助/默认画布）、`tests/test_aesth009_template_injection.py`、本文件与 `docs/design/redesign-pipeline.md`。
- 不变量：不新增依赖、不改 adapters 核心、不改旧 tests、模板/源文件只读、不联网/LLM/浏览器。

## 1. 目标与优先级

用户明确的优先级在 redesign 全链路生效：

```
用户提供的 PPTX 模板 > 显式 --style > 源 PPT 品牌/主题 > 内置预设（默认 swiss）
```

| 场景 | `design.origin` | `render_style` | 品牌 tokens 来源 |
| --- | --- | --- | --- |
| `--template T`（无论是否同时给 `--style`） | `user_template` | 显式 style，否则 `swiss` | 模板 `DesignSource.tokens`（最高优先级） |
| 无模板 + 显式 `--style S` | `user_style` | `S` | 不注入源品牌；使用内置 stylepack `S` |
| 无模板 + 无显式 style + 源 PPTX 检测到品牌主题 | `source_theme` | `swiss` | 源稿 `DesignSource.tokens` |
| 无模板 + 无显式 style + 无品牌（Office 默认主题/文档输入） | `preset_style` | `swiss` | 内置预设 `swiss` |

- 模板存在且显式 `--style` 存在时：`--style` 仅决定版式语法（排版/组件/网格），**色板、字体、安全画布来自模板**。
- 显式 `--style` 覆盖源稿品牌：源 PPTX 的品牌主题不会泄漏到显式风格渲染。
- 源稿品牌只在无模板且无显式 style 时注入（`outline_from_pptx` 提取的 `source_theme` tokens）。
- 无品牌来源时 `brand_injection.applied=false`，HTML/PPTX 与旧行为一致（默认 HTML 字节不变）。

## 2. token 映射

从 AESTH-004 `resolve_design_source` 产生的 `DesignSource.tokens`（`TemplateTokens`）提取：

| 维度 | 字段 | 注入方式 |
| --- | --- | --- |
| 色板 | `tokens.palette` 的 9 个语义 token：`background/surface/panel/ink/muted/accent/accent_alt/on_accent/rule` | 覆盖 `_Context.palette` 与 CSS `--color-*`；snapshot 页面背景/形状填充/线条/文本颜色；原生 PPTX 形状/文本显式 RGB |
| 字体 | `tokens.fonts.display/body/mono` + `allowed/fallbacks/strategy` | 覆盖 `_Context.fonts/font_first` 与 CSS `--font-display/body/mono`；snapshot `font_family`；原生 PPTX 文本 run 的 latin/ea/cs `typeface` |
| 画布 | `tokens.canvas_width_in/canvas_height_in` | 安全 16:9 时继承为原生 PPTX 页面尺寸（`outline_to_snapshot -> convert_html_to_native(canvas=...)`）；HTML 固定 1920×1080 并通过 CSS 变量/`data-pptf-canvas-*` 暴露实际画布 |
| 元数据 | `design_source.metadata` 的 `source_kind/brand_detected/theme_name/slide_count/master_count/layout_count` | 写入 `design.brand_injection.metadata`（脱敏，不含路径） |

模板/源稿主题色通过既有 `template._palette_from_slots` 映射到语义 token（模板 theme slot 不是直接 1:1 语义色，仍按 AESTH-004 口径转换）。字体来自模板/源稿 theme 的 `majorFont/minorFont`；AESTH-004 的字体白名单与回退（DS004）保持不变。

## 3. 安全回退规则（不产出不可读稿）

### 3.1 WCAG 对比度

- 使用与 stylepack 相同的 9 项检查：`ink/background 4.5`、`ink/surface 4.5`、`muted/background 4.5`、`muted/surface 4.5`、`on_accent/accent 4.5`、`on_accent/accent_alt 4.5`、`accent/background 3.0`、`accent_alt/background 4.5`、`background/panel 4.5`。
- 不足时按确定性规则**局部修正**：优先把失败 token 回退到所选内置风格的安全值（`on_accent` 可按黑/白最高对比度修正，`surface/panel/rule/accent_alt` 等辅助背景可回退），保留仍安全的品牌主色/背景/前景；修正后重新校验全部 9 项。
- 若局部修正陷入冲突/无法满足（例如品牌主背景与所有安全前景均冲突），**整体回退内置风格安全色板**。
- 无论局部修正还是整体回退，都记录 warning（列出失败 pair、实际对比度与处理结果）并写入 `report.limitations`；`palette_source` 为 `brand_repaired` / `overrides_repaired` / `safe_fallback`。
- 缺失色板 token 时缺项回退内置风格对应值并记录 warning。

### 3.2 字体

- 仅接受 PowerPoint 静态门 / `allowed_font_families` 机制认可的 Microsoft YaHei 体系字体名（`Microsoft YaHei`、`Microsoft YaHei UI`、`微软雅黑`、`微软雅黑 UI`）；通过 `is_font_family_allowed`/`normalize_font_name` 规范化匹配。
- 角色字体不在允许清单时回退内置风格对应字体栈并记录 warning，不把不被门禁认可的字体写进原生 PPTX；被拒字体名在进入 warning 前经路径/凭据脱敏与控制字符清理（`redact_report_text`），不把不可信 theme 字符串原文写入 report/design-review。
- 品牌字体栈顺序：品牌字体 → 品牌 fallbacks（允许清单内）→ 内置风格原字体栈 → 通用族（保留 `sans-serif`/`monospace` 等结尾，保持 3 风格等宽/衬线/无衬线语法语义）。
- 模板主题字体为 Arial/Calibri 等非允许字体时，沿用 AESTH-004 DS004 回退 Microsoft YaHei；报告 `notices` 与 `brand_injection.warnings` 如实记录。
- 字体许可说明保留在 `tokens.fonts.strategy` / `design.brand_injection.font_strategy`，不打包任何字体文件。

### 3.3 画布

- 仅当模板/源稿 slide size 同时满足：宽高比 16:9（相对误差 ≤ 0.5%）、宽度 13.333in–40in（下限避免投影级字号被压到 13pt 以下）时继承画布；原生 PPTX 写入实际页尺寸（如 16×9in）。
- 不安全（如 4:3、过小、过大、缺失）回退默认/显式画布并记录 warning；`design.brand_injection.canvas.applied=false` 与 `reason` 说明原因。
- `--canvas` 显式指定时以用户输出目标为准：`standard=13.333×7.5in` / `wide=20×11.25in`；省略 `--canvas` 时才继承模板/源稿安全画布（否则默认 `wide`）。显式覆盖品牌画布时写入 limitation 说明，不假称采用模板画布；`render_html_deck(..., canvas=(w,h))` 接收 effective canvas，`deck.html` 的 `--pptf-brand-canvas-*` / `data-pptf-canvas-*` 与报告 `design.canvas` 一致（不再输出被覆盖的品牌尺寸）。
- 画布阈值统一为 16:9（±0.5%）且宽度 **13.333in–40in（含边界）**；模板/源稿 payload 违规回退并记录 warning（告警文案引用实际常量 13.333in）。
- HTML 固定 1920×1080 画布（STYLE-002 契约不变）；画布通过 snapshot 缩放写入原生 PPTX，保持 16:9 比例一致。

### 3.4 明确不支持 / 未继承

- **不克隆模板/源稿母版、版式几何、主题 XML、背景图片、Logo/图片资产**；不声称完整套用模板母版外观。
- 不支持非 16:9 或过小/过大画布布局重排（STYLE-002 固定 1920×1080）。
- 不支持任意非 Microsoft YaHei 体系字体（由 PPTX 静态门/编辑语义门约束）。
- 不支持图片/装饰形状保真（沿用 AESTH-007a/b 边界）。

## 4. API 与 redesign 集成

### 4.1 STYLE-002 扩展（向后兼容）

```python
from pptforge.design.html_template import (
    render_html_deck, outline_to_snapshot, resolve_brand_injection,
)

plan = resolve_brand_injection("swiss", brand_tokens=design_source, overrides=None)
deck = render_html_deck(outline, "swiss", brand_tokens=design_source)
snapshot = outline_to_snapshot(outline, "swiss", brand_tokens=design_source)
```

- `brand_tokens` 接受 `DesignSource` / `DesignSource.to_dict()` / `TemplateTokens` / 含 `palette`/`fonts`/`canvas_width_in`/`canvas_height_in` 的映射；带 `origin` 且非 `user_template`/`source_theme` 的来源（如 `user_style`/预设）不注入。
- `overrides` 可选，优先级高于 `brand_tokens`，支持 `{"palette": {...}, "fonts": {"display": ..., "body": ..., "mono": ...}, "canvas": {"width_in": ..., "height_in": ...}}` 或扁平 palette token 映射；非法键/颜色/画布越界抛 `DesignValidationError`。**显式 `overrides.canvas` 必须满足 16:9（±0.5%）且宽度 13.333–40in**，否则直接抛 `DesignValidationError(field="overrides.canvas")`（不静默降级）；仅 `brand_tokens` 派生的品牌画布走 warning + 回退。
- `render_html_deck` 另接受可选 `canvas=(width_in, height_in)` / `{"width_in":..., "height_in":...}` 作为 effective 输出画布；品牌注入时 HTML 增加 `--pptf-brand-origin`、`--pptf-brand-palette`、`--pptf-brand-canvas-width/height` 与 `data-pptf-brand-*`/`data-pptf-canvas-*` 属性，其中 canvas 属性只输出 effective 尺寸；`HtmlDeck.to_dict()` 增加 `brand` 摘要（默认无该 key）。
- 未传参数时 `_Context`/CSS/HTML/snapshot 与旧 STYLE-002 行为一致。
- snapshot 顶层 schema 不变（仍 1920×1080 + 既有 page keys）；品牌色/字体通过既有颜色与 `font_family` 字段体现，画布通过 redesign 传给 `convert_html_to_native` 的 `canvas` 体现。

### 4.2 redesign 报告与脱敏

`report.design` 新增 `brand_injection`（以及 design-review `appendix.brand_injection` / `provenance.canvas_size`）：

- `applied`、`origin`、`palette_source`、`palette`（最终 9 色）、`palette_replaced`、`font_source`、`font_families`、`fonts`、`font_strategy`、`canvas`（applied/width_in/height_in/reason）、`metadata`、`warnings`、`effective_canvas`。
- `design.origin` / `design.design_source` 继续由 AESTH-004 产生；`report.warnings` 包含模板/源稿静态提示 + 注入回退 warning + DS 系列 notices；`report.limitations` 包含模板/源稿边界说明（保留“未将”句）与所有注入回退 warning；`warnings_summary` 的 `total` 与 `warnings` 等长。
- 模板路径/文件名、内部临时路径、私有源文本不进入 `deck.html`、`report.json`、`design-review.json`、CLI stdout/stderr；模板 `theme_name` 等 metadata 经脱敏。
- `brand_injection.warnings` 与所有报告 warning/limitation 在进入 `report.warnings`、`report.design.brand_injection.warnings`、design-review `appendix` 前统一脱敏：绝对/用户路径、常见凭据 token（`sk-`/`ghp_`/`github_pat_`/`AKIA` 等）替换为占位符，控制字符（`\x00` 等）清理并压缩空白；不可信主题字体名不会以原文进入报告。
- 模板只读保护沿用：`--template` 位于 `--out` 树内或与 `--report` 同路径 → rc=2 且不触碰模板/既有交付；缺失/空/损坏/错误扩展名模板 → rc=2、stdout 为空、无输出残留。

## 5. 验证

- 合成回归：`tests/test_aesth009_template_injection.py`（无 skip）覆盖模板优先级、源稿品牌注入、无品牌回退、HTML/snapshot/原生 PPTX 实含模板色/字体/画布、对比度修正/回退 warning 与 report limitations、字体/画布/缺字段回退、三风格 native gates、invalid/damaged 模板 rc=2 无残留、路径脱敏、确定性；并覆盖不可信字体警告在 report/design-review/appendix 的路径/凭据/控制字符脱敏、显式 `--canvas` 覆盖时 HTML 与报告 effective canvas 一致、`overrides.canvas` 16:9/13.333–40in 策略抛错、13.333/13.33 边界。
- 干净 venv（`/home/10053917/civenv-aesth009`，`TMPDIR=/home/10053917/tmp-aesth009`）：`ruff check src tests`、`mypy src`、`pytest` 全绿。
- 真实私有 14 页 PPTX + 本地合成模板（16×9、主色 `0F5C99`、背景 `F5F1E8`、`Microsoft YaHei UI`）`--style swiss --preview`：rc=0、视觉硬门通过、原生 16×9in、`native_ratio=1.0`、文本可编辑 1.0、notes 14/14、min_font_pt=13.0、模板色/字体实际写入 `deck.pptx` 与 `deck.html`、模板只读未改、report 无路径泄露。详情与指标见 `docs/design/redesign-pipeline.md` §6.3。

## 6. 残余限制（后续可扩展）

1. 仅注入 tokens（色板/字体/画布），未克隆母版/版式/主题 XML/图片资产；若需完整模板母版继承，需后续独立卡片实现 OOXML master/layout 克隆与静态门配套。
2. 字体限制在 Microsoft YaHei 体系；引入其它设计来源字体需先扩展 PPT 静态门/编辑语义门与字体许可/缺失回退策略。
3. 非 16:9 模板画布暂不支持布局重排，回退默认/显式画布并记录 warning。
4. 视觉美学最终交付保留人工确认位；离线 heuristic 与视觉门不替代人工审美签收。
