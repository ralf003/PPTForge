# HTML Deck → 原生可编辑 PPTX 桥接（AESTH-005a 核心离线桥接）

Part 1（`AESTH-005a`）实现核心离线桥接：DOM snapshot JSON / mapping 或 `NativeDeckBlueprint` → `NativeDeckBlueprint` → `SlideForgeNativeAdapter.build` → 原生可编辑 PPTX。实时 HTML DOM 提取、浏览器安全隔离与 CLI `.html` 入口位于 stacked Part 2（`AESTH-005b`）；Part 1 对 `.html`/HTML 文本输入显式报 `html_extraction_not_available` 并提示先抽取 snapshot 或使用 Part 2。

## 1. 架构与 API

- 模块 `src/pptforge/design/html_native.py`，从 `pptforge.design` 导出 `HtmlToNativeError`、`HtmlNativeResult`、`convert_html_to_native`、`snapshot_to_blueprint`。
- 产物一律经 `SlideForgeNativeAdapter.build`（静态/OOXML/语义/策略门），随后默认 `evaluate_editability` 复验，再原子发布；无新增依赖，不绕过适配器。
- `convert_html_to_native(source, out, *, canvas=None, title=None, author=None, min_font_pt=13.0, max_font_pt=200.0, policy=None, base_dir=None)`：`policy` 同时用于适配器门与映射后的 `evaluate_editability` 复验（含 allowed fonts/reading/min native 等，修复旧默认策略阻断非 YaHei/reading 蓝图）；`source` 支持 snapshot JSON、NativeDeckBlueprint JSON/对象、mapping；`out` 为目录包（`deck.pptx`、`editable_map.json`、`report.json`、`blueprint.json`、`conversion_report.json`、可选 `assets/`）或 `.pptx` 文件（单文件原子写，报告在 `result.report`）。
- `snapshot_to_blueprint(snapshot, *, canvas=None, title=None, author=None, min_font_pt=13.0, max_font_pt=200.0)` 为纯确定性映射。

## 2. 输入契约

Snapshot 顶层：`schema_version=1`、`kind="dom_snapshot"`、`title`、`author`、`width_px`/`height_px`（别名 `width`/`height`）、`pages`（别名 `slides`）。每页：`role`、`background`、`notes`、`shapes`、`lines`、`text_blocks`（别名 `blocks`）、`images`。字段：
shape `rect{x,y,w,h},fill,line_color,line_width_px,dashed,radius_px,kind,shadow`；line `x1,y1,x2,y2,color,width_px,dashed`；text `text,rect,font_size_px,color,bold,font_weight,font_family,italic,align,valign,line_height,pre,letter_spacing_px,runs[]`（run: `text,bold,italic,color,font_family,font_size_px,letter_spacing_px`，拼接须等于块 `text`）；image `path,rect,fit(contain|stretch|cover),alt,raster_scale`。坐标为源像素；颜色 `#RGB`/`#RRGGBB`；图片路径必须相对 `base_dir`（无绝对路径/`..`）；严格校验未知字段、类型、颜色、尺寸、重复 `source_ref`、至少一个非空可编辑文本；整页图片（≥90% 页面）报 `full_page_raster_forbidden`。

Blueprint：`canvas=None` 保留原画布与单位；仅 `units="inches"` 支持显式 `canvas` 等比缩放并重新校验；非 inches 配显式 `canvas` 报 `invalid_blueprint`；缺失备注补写确定性页面说明；其余语义原样保留。

## 3. 画布、字号与布局

- 画布：默认 `standard` 13.333×7.5in；`wide`/`large` 20×11.25in；支持 `"WxH"`、`(w,h)`、`{"width_in","height_in"}`；宽高比须与源一致（否则 `canvas_aspect_mismatch`）。
- 几何/字号：`px_per_inch = source_width_px / canvas_width_in`（1920px→standard≈144 px/in→0.5pt/px；wide→96 px/in→0.75pt/px）；`pt = font_size_px × 72 / px_per_inch` 钳制 `[13,200]pt` 并计数告警，不丢文本。示例：18px→13pt/13.5pt，26px→13pt/19.5pt，48px→24pt/36pt，94px→47pt/70.5pt，376px→188pt/200pt（standard/wide）；阅读型密集稿建议 `--canvas wide`。
- 换行/重排：系统微软雅黑度量（`PPTFORGE_MSYH_FONT`/`PPTFORGE_MSYH_BOLD_FONT` 可覆盖，缺失回退 em）；保守留白公式；仅裁剪首尾空白行，内部空行与 `pre` 空行保留并计高；`line_height` 钳制 PPTX 行距 0.8–1.25。
- 重叠/对比度：超大展示字在上下文本垂直带内自适应并必要时缩小（≥13pt）；其余按“候选位移后总重叠面积最小”移动，残余冲突按 0.92 步长收缩或静态门拦截；对比度按中心与 Z 序有效背景计算 WCAG，同时评估向白/向黑候选并取实际更高对比度方向（黑白分界约 0.179 而非 0.45）。
- 样式/字体/备注：阴影一律 `shadow=False` 告警；适配器清除 `<p:style>`/阴影（最终无 `<p:style>`、无 `<a:outerShdw>`）。默认策略输出 Microsoft YaHei（latin/eastAsia/cs）并回退源 `font_family`；当 `policy` 提供 `allowed_font_families`（AESTH-006a 接口）时，块/run 的 `font_family` 在白名单内透传，块/run 的 `bold`/`italic`/`color`/`font_size`/`letter_spacing_px` 透传为 `NativeTextBlock`/`NativeTextRun`（旧适配器安全降级并在 `font_policy.rich_text_supported=false` 标注）；块盒宽按最大 run 字号保守留白，内联 `<small>` 页码不折行。`notes` 映射/自动补齐，报告不写备注正文（Part 2 的 HTML 提取只把 `data-notes`/`aside.notes`/`[data-role="notes"]` 当备注，普通 `.notes` 为可见内容）。

## 4. 原生层 vs 图片层与报告

标题/正文/数据/特殊字符/换行保持原生文本；背景/色块/边框/圆角/圆形/胶囊为原生形状，非均匀边框拆原生线条；图片占位复制到输出 `assets/` 为图片层（`native_editable=false`）；整页位图/截图拒绝。`conversion_report.json` 含 `schema_version,bridge,source.kind,canvas,font_policy,native_ratio,native_object_count,total_object_count,text_editable,editable_text_ratio,editable_text_chars,image_layers,skipped,warnings,pages,totals,metrics,gates,output_sha256`，递归脱敏无绝对路径；Part 2 将追加 `security`。

## 5. CLI 与原子写

```bash
pptforge design html-to-pptx deck.snapshot.json --out out/native --canvas wide
pptforge design html-to-pptx deck.blueprint.json --out out/deck.pptx
```

成功 rc=0 并打印页数/原生比例/文本可编辑/图片层/路径；错误 rc=2 且 stderr 以 `错误：` 开头，不产生半成品；已存在目录/文件/符号链接拒绝覆盖。目录模式 staging 全部通过后 `renameat2(RENAME_NOREPLACE)` 发布（回退 mkdir+移动+回滚）；文件模式临时文件 + `os.link` 不覆盖；失败清理 staging、本次创建空父目录与临时文件。`.html` 输入在 Part 1 返回 rc=2 `错误：...html_extraction_not_available...`（指引 snapshot / Part 2）。

## 6. 错误码、测试与限制

`HtmlToNativeError(ValueError)` 带 `code`/`issues`、中文消息、无绝对路径；默认/兜底 `code` 为 `html_to_native_error`。错误码：`input_not_found,input_unreadable,unrecognized_input,invalid_json,invalid_input,invalid_snapshot,invalid_blueprint,html_extraction_not_available,full_page_raster_forbidden,invalid_image,canvas_aspect_mismatch,invalid_canvas,invalid_font_policy,invalid_argument,invalid_policy,quality_gate_failed,policy_failed,editability_gate_failed,adapter_failed,adapter_report_error,invalid_report,output_exists,output_error,invalid_output,html_to_native_error`。其中适配器 `static`/`ooxml`/`semantic` 门失败（或 `AdapterQualityError`）映射 `quality_gate_failed`，仅 `policy` 门失败映射 `policy_failed`，未识别失败映射 `adapter_failed`，均附收集到的 issues（脱敏）。图片格式仅支持可被 python-pptx 嵌入的 PNG/JPEG/GIF/BMP/TIFF；WEBP/ICO 等不支持格式在输入校验阶段报 `invalid_image`。默认页面备注对图片层采用格式中性表述（不声称高 DPI 透明 PNG）。

测试（无 skip、不依赖浏览器/私有稿）：snapshot 映射/跳过项/样式清理、标准与 wide 画布及字号、溢出换行不丢文本、空行/pre、对比度修复、重叠修复、run 宽度/letter-spacing/small 页码与 flex 年份对、blueprint 直通/重缩放/非 inches 拒绝、原子写/失败清理/错误码、WEBP/ICO 等不支持图片早拒绝、JPEG/BMP 图片层备注格式中性、callable allowed_families 策略映射、旧适配器缺富文本字段安全降级、适配器 gate 失败码区分（quality/policy/adapter）、editable map/adapter report、无 style/阴影、静态/OOXML/语义/编辑门与 review 兼容、确定性、报告脱敏、CLI snapshot/blueprint 与 `.html` 明确错误、文档无本机路径。验证命令：

```bash
uv venv .venv && VIRTUAL_ENV=.venv uv pip install -e '.[dev]'
.venv/bin/ruff check src tests && .venv/bin/mypy src
TMPDIR=/tmp/pptforge-tmp .venv/bin/pytest
```

已知限制：标准画布对密集 1920×1080 稿因 13pt 下限相对放大，保真建议 `canvas="wide"`；字号 13–200pt、行距 0.8–1.25、阴影清除；布局为通用启发式，极端艺术排版可能需人工微调；原生形状仍为 `roundRect`（radius=0 几何等同矩形），后处理留 AESTH-006。Part 2（AESTH-005b，stacked）恢复实时 HTML/DOM 提取：Playwright+Chrome/注入提取器、默认 Chromium 沙箱、`PPTFORGE_HTML_ALLOW_NO_SANDBOX` 显式 opt-in 告警、隔离临时 profile、禁页面 JS、非本地网络阻断、栅格隔离页脚本/事件处理器清理、`report.security`、带空格路径 extractor 与 CLI `.html` 参数及其测试/文档；不改本核心 API 语义。
