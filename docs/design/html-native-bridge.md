# HTML Deck → 原生可编辑 PPTX 桥接（AESTH-005）

本文件说明 `pptforge.design.html_native`（AESTH-005b，Part 2，stacked on AESTH-005a `#164`）的架构、输入契约、浏览器提取前置、画布/字号策略、原生与图片层边界、CLI 用法、错误契约、CI 测试策略与已知限制，并给出与 AESTH-006 的衔接点。

## 1. 架构

```
HTML deck ──(实时 DOM 提取, 可选)──┐
DOM snapshot JSON / mapping ───────┼─→ NativeDeckBlueprint ─→ SlideForgeNativeAdapter.build ─→ deck.pptx
NativeDeckBlueprint JSON / 对象 ───┘         │                         │
                                             │                         ├─ editable_map.json
                                             ├─ conversion_report.json  ├─ report.json
                                             │  (native ratio /         └─ 可编辑语义门复验
                                             │   text_editable / 图片层 /
                                             │   skipped / warnings)
                                             └─ blueprint.json
```

- 核心模块：`src/pptforge/design/html_native.py`；公开入口同时从 `pptforge.design` 导出。
- 产物一律经 `SlideForgeNativeAdapter.build` 生成（不绕过适配器的静态门、OOXML 门、语义可编辑门与策略门），构建后把调用方 `AdapterGatePolicy` 映射到 `design.editability.GatePolicy`（含 allowed fonts / min native ratio / require_notes / reading / min_font 等）复验，再原子发布。
- 不新增任何 Python 依赖：仅使用标准库、Pillow、python-pptx 与已合并的适配器/设计内核。浏览器提取调用的是**系统已有**的 Playwright（Python）与 Chrome/Chromium，或用户注入的外部提取器。
- 默认标准画布 13.333×7.5in；支持 `wide`（20×11.25in，NATIVE-001 等比口径）与任意保持 16:9 比例的自定义画布。

### 公开 API

```python
from pptforge.design.html_native import (
    HtmlToNativeError,
    HtmlNativeResult,
    convert_html_to_native,
    extract_html_snapshot,
    snapshot_to_blueprint,
)

result = convert_html_to_native(
    source,                 # .html/.htm 路径 | snapshot JSON 路径 | blueprint JSON 路径 | mapping | NativeDeckBlueprint
    out,                    # 目录（完整产物包）或 .pptx 文件路径
    canvas=None,            # None：HTML/snapshot 用 standard；blueprint 保留原画布
    title=None,
    author=None,
    min_font_pt=13.0,       # 投影级下限，不允许低于 13pt
    max_font_pt=200.0,      # 适配器上限，不允许高于 200pt
    policy=None,            # 可选 AdapterGatePolicy / mapping；缺省按适配器默认策略
    base_dir=None,          # snapshot/blueprint 内相对图片路径的基准目录
    page_selector=".slide", # HTML 实时提取的页元素选择器
    raster_selectors=(),    # 仅局部 SVG/插画元素；禁止整页与含 HTML 文本的容器
    raster_pages=None,      # 1-based 页码；None/空=全部页
    raster_scale=2.0,       # 嵌入 PNG 的 DPR（1..8）
    extractor=None,         # callable 或外部命令/脚本；缺省自动发现系统 Playwright
    extractor_timeout_s=180.0,
    chrome_path=None,       # 可覆盖 Chrome/Chromium 路径（也支持 PPTFORGE_CHROME）
) -> HtmlNativeResult
```

`HtmlNativeResult` 提供 `blueprint`、`report`、`pptx_path`，目录模式还提供 `out_dir`、`editable_map_path`、`adapter_report_path`、`conversion_report_path`、`blueprint_path` 与脱敏后的 `adapter_report`。

纯映射入口：

```python
blueprint = snapshot_to_blueprint(snapshot_mapping, canvas="standard")
```

## 2. 输入 contract

### 2.1 DOM snapshot JSON（离线/确定性主路径）

```json
{
  "schema_version": 1,
  "kind": "dom_snapshot",
  "title": "可选标题",
  "author": "可选作者",
  "width_px": 1920,
  "height_px": 1080,
  "pages": [
    {
      "role": "cover | section | content | summary",
      "background": "#RRGGBB",
      "notes": "可选页面备注；缺省由桥接生成确定性说明",
      "shapes": [
        {
          "rect": {"x": 0, "y": 0, "w": 100, "h": 100},
          "fill": "#RRGGBB | null",
          "line_color": "#RRGGBB | null",
          "line_width_px": 2,
          "dashed": false,
          "radius_px": 0,
          "kind": "rect | rounded_rect | pill | circle（可选，缺省由 radius_px 推导）",
          "shadow": false,
          "source_ref": "可选唯一引用"
        }
      ],
      "lines": [
        {"x1": 0, "y1": 0, "x2": 100, "y2": 0, "color": "#RRGGBB", "width_px": 1, "dashed": false}
      ],
      "text_blocks": [
        {
          "text": "原生文本（允许含 \\n）",
          "rect": {"x": 0, "y": 0, "w": 400, "h": 40},
          "font_size_px": 24,
          "color": "#RRGGBB",
          "bold": false,
          "font_weight": 400,
          "font_family": "Archivo（命中 allowed_font_families 时透传；默认策略仍 Microsoft YaHei）",
          "italic": false,
          "letter_spacing_px": 0,
          "align": "left | center | right",
          "valign": "top | middle | bottom",
          "line_height": 1.2,
          "pre": false,
          "runs": [
            {
              "text": "内联 run（可选；拼接须等于 text）",
              "bold": true,
              "italic": false,
              "color": "#RRGGBB",
              "font_family": "IBM Plex Mono",
              "font_size_px": 18,
              "letter_spacing_px": 0
            }
          ],
          "source_ref": "可选唯一引用"
        }
      ],
      "images": [
        {
          "path": "assets/illustration.png",
          "rect": {"x": 0, "y": 0, "w": 200, "h": 120},
          "fit": "contain | stretch | cover",
          "alt": "可选说明",
          "raster_scale": 2.0,
          "source_ref": "可选唯一引用"
        }
      ]
    }
  ]
}
```

- 坐标为源像素（`width_px × height_px`），按等比缩放到目标画布；`x/y/w/h` 必须为有限数，`w/h > 0`。
- 颜色严格为 `#RGB` / `#RRGGBB`（归一化为大写 `#RRGGBB`）；不支持 `rgba()`/命名色；透明度由实时提取器预混。
- 图片 `path` 必须是 `base_dir` 内的相对路径（无绝对路径、无 `..`）；文件必须可被 Pillow 校验且为常见格式。
- 别名：`width`/`height` 可替代 `width_px`/`height_px`，`slides` 可替代 `pages`，`blocks` 可替代 `text_blocks`（不可与原名同时出现）。文本块/run 支持 `font_family`、`bold`/`italic`、`color`、`font_size_px`、`letter_spacing_px`（映射为 `NativeTextRun`/`NativeTextBlock` 的 `runs`/`font_family`/`italic`/`char_spacing_pt`；run 拼接必须与块 `text` 完全一致；块盒宽按最大 run 字号保守留白，避免 `<small>` 页码折行）。
- 严格校验：未知字段、重复 `source_ref`、非法值、缺少尺寸/页/可编辑文本都会显式报 `HtmlToNativeError`，不静默降级。
- 要求至少存在一个非空可编辑文本块；整页图片（单图覆盖页面 ≥90%）会以 `full_page_raster_forbidden` 拒绝，禁止整页截图假原生。

### 2.2 NativeDeckBlueprint JSON / 对象

- 输入可为 `NativeDeckBlueprint` 实例或 JSON 对象；`canvas=None` 时**保留原画布与单位**（用于一致性校验/既有蓝图）。
- 仅 `units="inches"` 的蓝图支持显式 `canvas` 重缩放：按目标画布等比缩放几何/线段与字号，字号限制在 `[13, 200]pt`，并重新校验。`units="normalized"` 等非 inches 蓝图若同时显式传入 `canvas`，会明确报 `invalid_blueprint`，不会静默改写几何或把线段钳到 0..1。
- 缺失备注的页面会补写确定性页面说明（满足 `require_notes` 策略）；其余蓝图语义原样保留。

### 2.3 HTML 实时 DOM 提取

- 输入 `.html`/`.htm` 文件，或 API 传入 HTML 文本字符串。
- 默认页面选择器 `.slide`；**备注契约只认**：页面 `data-notes` 属性、其后代 `[data-notes]` 属性值、以及 `aside.notes` / `[data-role="notes"]` 文本（这些显式备注元素不参与可见图形/文本提取）。普通 `.notes` 容器视为**可见内容**，走原生形状/文本提取，不会被吞成演讲者备注。直接写在 `.slide` 上或直接 inline 子级（如 `<span>`）的可见文本也会作为合法文本块提取。内联 `<small>`/`<em>`/`<code>` 等按字符级样式提取为块内 `runs`（字体、字号、粗体、斜体、颜色、letter-spacing；run 输出 schema 不含 `font_weight`（粗体以 `bold` 布尔表达，`font_weight` 仅块级；旧 snapshot 中 run 级 `font_weight` 仍兼容接受，用于在缺省 `bold` 时推导粗体，输出不再回写）），保留语义行宽不拆行。`sans-serif`/Arial/无衬线族按 sans 度量分类，不误判为 serif。

## 3. 浏览器提取前置与注入

实时提取不是 CI 必需路径，也不新增 Python 依赖。解析顺序：

1. **注入 callable**：`extractor(html_path, options) -> snapshot mapping`。`options` 含 `page_selector`、`raster_selectors`、`raster_pages`、`raster_scale`、`assets_dir`、`base_dir`；图片路径须相对 `base_dir`（即 `assets_dir.parent`）。
2. **注入外部命令/脚本**：`extractor` 参数或环境变量 `PPTFORGE_HTML_EXTRACTOR`。`Path` 实例或**指向存在文件的单个路径字符串**（允许空格/中文/特殊字符）会直接作为脚本/可执行文件执行（`.py` 用当前 Python 解释器，其余需可执行位），不经过 `shlex` 拆分；只有真正的命令字符串才按 `shlex` 解析（路径参数请用引号）。命令追加参数：`--html <file> --out <snapshot.json> --assets-dir <dir> --page-selector <sel> --raster-scale <n>`，以及重复的 `--raster-selector <sel>` 与可选 `--raster-pages 1,3`。命令须写出 snapshot JSON 并将 PNG 写入 `assets_dir`（路径相对 `assets_dir.parent`）。
3. **内置提取器**：自动发现同时满足 `import playwright.sync_api` 的系统 Python（当前解释器 → `python3`/`python` → 常见路径），并发现系统 Chrome/Chromium（`PPTFORGE_CHROME` 或常见可执行名/路径）。可用 `PPTFORGE_HTML_EXTRACTOR_PYTHON` 显式指定带 Playwright 的解释器。
4. 工具缺失/启动失败时抛 `HtmlToNativeError(code="html_extraction_not_available")`（message 保留 `AESTH-005b`、`snapshot` 及安装/注入/sandbox opt-in 指引；兼容旧文档/测试中的内部别名 `browser_tooling_missing`），不静默失败。
5. **安全边界（内置提取器默认把输入 HTML 视为不可信）**：
   - 默认启用 Chromium 进程沙箱：`launch_persistent_context` 与栅格隔离浏览器都显式传 `chromium_sandbox=True`；仅当显式设置环境变量 `PPTFORGE_HTML_ALLOW_NO_SANDBOX=1`（以及 CLI/API 显式 opt-in 的传递）时才设置 `chromium_sandbox=False` 并追加 `--no-sandbox`，此时 `report.security.chromium_sandbox=false` 且 `warnings` 写入告警；限制：仅限可信本地输入。`_builtin_launch_config`/`_builtin_browser_args` 与 `report.security` 保持同一套真实 launch 配置。
   - 主提取使用隔离的临时 `user_data_dir` persistent context（提取结束删除），并通过 `context.new_page()` 取页，不依赖 persistent context 上不可用的 `context.browser`；栅格隔离页使用单独以相同沙箱配置 `chromium.launch(...)` 的浏览器实例创建独立 context（`device_scale_factor=raster_scale`、`java_script_enabled=False`、`service_workers="block"`）。
   - 网络路由：允许 `data:`/`about:`；`file:` 仅允许输入 HTML 所在目录以及显式 `asset_roots`（API/CLI `--asset-root` 或环境变量 `PPTFORGE_HTML_ASSET_ROOTS`，`os.pathsep` 分隔）内的路径，并用 `Path.resolve()` 阻止 `..`/符号链接越界；其余 scheme 以及越界 `file:`（link/CSS/SVG image/meta refresh/base 导航等）全部 `abort()`。
   - 栅格隔离页同样禁用脚本与网络，并在写入前清理 `outerHTML`：移除 `<script>`/`<iframe>`/`<object>`/`<embed>`/`<base>`/`<meta>`/`<link>` 以及 `on*`、`srcdoc`、`javascript:`/`vbscript:`/`data:text/html`；样式中的 `</style` 被转义，外部 stylesheet 链接仅保留允许根内的 `file:`/`data:`。目标尺寸只作用于选中 root（`.pptforge-raster-root > svg:first-child`），不重设嵌套 SVG 尺寸；SVG 元素/结束标签大小写保持不变。
   - `report.security` 记录 `input_trust`、`extractor`、`chromium_sandbox`、`no_sandbox_opt_in`、`isolated_profile`、`network_policy`、`untrusted_javascript`、`raster_html_sanitized` 与 `trust_boundary`；外部提取器由调用方自行保证其沙箱/网络/清洗策略（报告标注 `injected_*`）。
6. 栅格化保护与资源上限：只允许显式 `raster_selectors` 选中的局部 SVG/插画；面积 ≥90% 页面报 `full_page_raster_forbidden`；目标含非 SVG HTML 文本报 `raster_target_has_text`；`--raster-pages` 可限定生效页；独立调用 `extract_html_snapshot` 时 `raster_selectors` 需显式提供 `assets_dir`（否则 `assets_dir_required`），`convert_html_to_native` 自动提供隔离资产目录。透明 PNG 在隔离页以 `device_scale_factor=raster_scale` 渲染（默认 2×），尺寸仅作用于选中 root SVG（`.pptforge-raster-root > svg:first-child`）。硬上限：DOM 元素 5000/页、形状 2000/页、线条 2000/页、文本块 1500/页、网格线 400/元素、页面宽高 12000px、栅格像素 w×h×scale² ≤64,000,000；实时提取超限报 `extractor_limit_exceeded`，snapshot 输入超限在 `_parse_snapshot` 报 `invalid_snapshot`。

## 4. 画布、字号与溢出策略

- **画布**：`canvas=None`/`"standard"` → 13.333×7.5in；`"wide"`/`"large"` → 20×11.25in；也支持 `"WxH"` 字符串、`(w,h)` 英寸元组或 `{"width_in","height_in"}`。宽高比必须与源页面一致（相对误差 ≤0.5%），否则 `canvas_aspect_mismatch`。
- **几何缩放**：`px_per_inch = source_width_px / canvas_width_in`；矩形/线段/线宽均按该比例映射。标准画布 1920px 宽 → 约 144 px/in → `0.5 pt/px`；wide 画布 → 96 px/in → `0.75 pt/px`（与 NATIVE-001 一致）。
- **字号缩放**：名义字号 `pt = font_size_px × 72 / px_per_inch`，逐块及逐 run 钳制到 `[min_font_pt, max_font_pt]`（默认 13–200pt；蓝图校验下限仍为 13pt，reading 模式放宽门禁阈值但不突破蓝图下限）；被钳制的块数进入报告与 warnings。小于下限的块/run 提升到 13pt 后重新计算框尺寸（不丢文本）。
- **换行/重排**：使用系统微软雅黑（`PPTFORGE_MSYH_FONT` / `PPTFORGE_MSYH_BOLD_FONT` 可覆盖，缺失时回退静态门 em 估算）。多行块在度量宽度超过原列宽 5% 时合并重排；单行块在明显超出原宽（>1.5× 且原宽 ≥60px）时按原宽换行；超宽内容以保守的 NATIVE-001 同款留白公式扩展文本框后必要时换行。静态门估计高度与视觉行高同时满足。
- **Run 感知盒宽/折行**：含显式字体族或 `runs` 的块按逐 run 的字体类别（sans/serif/mono）、字号、粗斜体与 `letter-spacing` 累计估算行宽，并结合浏览器源 bbox + 留白扩盒；单行混排（`<small>` 页码、眉标/步骤标签、多字体行内 run）保持语义单行、不拆词（换行只在空白/CJK 字符边界发生）。盒宽同时满足静态门按“段内最大 run 字号”推导的 em 容量，避免门禁把混排文本判为多行导致溢出；多行容器按行数/最大 run 字号计算高度。单行块默认垂直居中（`valign=middle`），使因行高补白增长的盒子围绕源 bbox 中心展开；同排相邻文本（flex/inline 对，如年份+Q）不参与超大展示字的纵向带自适应，避免把它们拆开/缩小；标题与顶栏小字只在小面积边缘相交时由冲突位移移动较小字号块，不压低大标题。
- **行高**：源 `line_height` 映射到 PPTX 行距并钳制在 `0.8–1.25`，避免 1.5×+ 行距把文本推出框外；多行文本仍按 1.28/1.30 倍行高留足高度。
- **空行/段落**：仅去除首尾空白行；内部空行（`A\n\nB`）在普通文本与 `pre` 块中均保留并计入高度/行数估算（普通文本段落间不跨空行合并）。
- **重叠处理**：
  1. 超大展示字（如数字/大标题，≥18pt 且显著大于相邻文本）优先在上下相邻文本留出的垂直带内重新定位；仅在带内放不下时缩小字号（不低于 13pt）；若因 YaHei 度量导致横/纵向增长并冲突，先回缩到源 bbox 高度再定位。
  2. 其余文本框按“候选位移后总重叠面积最小”选择上下/左右移动，避免把密集列整体推到底部；仍无法消除时从较大字号块按 0.92 步长收缩（不低于 13pt），或用 `report` 显式记录残余问题并由适配器静态门拦截。
- **对比度**：按文本块中心与 Z 序有效背景（页面底色 + 非文本实心形状）计算；低于 WCAG 对比阈值时分别评估向白与向黑两个方向的候选，取实际对比度更高的方向（黑白等对比分界约 0.179 相对亮度，而非固定 0.45），与静态门口径一致。
- **阴影/样式**：快照形状的 `shadow` 一律输出 `False` 并计入 warning；适配器统一清除 `<p:style>` 与阴影效果，最终 PPTX 无 `<p:style>`、无 `<a:outerShdw>`、`theme_style_refs=0`。
- **备注**：`notes` 原样映射（显式 `data-notes`/`aside.notes`/`[data-role="notes"]`）；普通 `.notes` 可见内容不会进入 notes；缺失时生成确定性说明（页码、角色、重建方式、原生对象计数、内容口径见页面），保证 `require_notes` 通过；报告不写入备注正文。
- **字体族与富文本**：默认策略仍输出 Microsoft YaHei（latin/eastAsia/cs 同设）并把源 font_family 回退到默认；当调用方 `policy` 提供 `allowed_font_families`（AESTH-006a 接口）时，块/run 的 `font_family` 在允许清单内透传（A 的 Newsreader/Noto Serif CJK SC、B 的 Archivo/IBM Plex Mono、C 的 IBM Plex Sans Condensed/Mono 等），清单外回退默认字体并计入 `normalized_font_blocks/runs`。块/run 的 `italic`、`bold`、`color`、`font_size`、`letter_spacing_px` 透传为 `NativeTextBlock`/`NativeTextRun`（`italic`/`runs`/`char_spacing_pt`）；run 字号独立按源 `font_size_px × 72 / px_per_inch` 钳制到 `[13,200]pt`，不随块级字号钳制/收缩比例改变，保证测量、框高与蓝图输出一致；未安装 AESTH-006a 的适配器会安全降级为块级 YaHei 文本并在报告 `font_policy.rich_text_supported=false` 标注。

### 4.1 画布与字号口径示例（`--canvas standard|wide`）

以 1920×1080 px 源页面为例，两种画布的字号换算口径如下：

| 源字号 px | standard 13.333×7.5in（≈144 px/in，≈0.5 pt/px） | wide 20×11.25in（96 px/in，0.75 pt/px） | 说明 |
|---:|---|---|---|
| 18 px（阅读型正文下限） | 9 pt → 钳制 **13 pt** | **13.5 pt** | standard 下被投影级下限抬高，密集版面相对放大 |
| 23 px（小字说明） | 11.5 pt → 钳制 **13 pt** | **17.25 pt** | 同上；wide 保持原始相对比例 |
| 26 px | **13 pt** | **19.5 pt** | standard 恰好达到 13pt 下限 |
| 48 px（数据/小标题） | **24 pt** | **36 pt** | 等比缩放，无钳制 |
| 94 px（页面大标题） | **47 pt** | **70.5 pt** | 等比缩放，无钳制 |
| 200 px（封面主标题） | **100 pt** | **150 pt** | 等比缩放，无钳制 |
| 376 px（超大展示字） | **188 pt** | 282 pt → 封顶 **200 pt** | 超过 200pt 上限时封顶并记录 warning |

选择建议：

- **阅读型 / 密集信息稿**（正文 18–23px、卡片/表格多）：优先 `--canvas wide`（20×11.25in），字号与几何同比例缩放，不会触发 13pt 下限抬升，视觉保真度与 NATIVE-001 口径一致。
- **投影型 / 稀疏演示稿**（正文 ≥26px 或接受小字提升）：可使用默认 `--canvas standard`（13.333×7.5in）；所有字号仍满足 13pt 投影下限，但 18–23px 小字会相对版面放大约 1.4×，密集页可能触发换行/重排。
- 自定义 16:9 画布（如 `--canvas 16x9`、`--canvas 20x11.25`）按同一公式 `pt = px × 72 / (源宽px / 画布宽in)` 计算，宽高比必须与源一致。

CLI 示例：

```bash
# 读取型快照默认标准画布（13.333×7.5in）
pptforge design html-to-pptx deck.snapshot.json --out out/standard --canvas standard

# 密集/阅读型稿保真：20×11.25in
pptforge design html-to-pptx deck.snapshot.json --out out/wide --canvas wide

# 自定义 16:9 画布（16×9in）
pptforge design html-to-pptx deck.snapshot.json --out out/deck.pptx --canvas 16x9
```

## 5. 原生层 vs 图片层

| 内容 | 输出 |
|---|---|
| 标题/正文/数据/表格化文本 | 原生文本框（每个文本块一个，不拆成逐行碎片；特殊字符与换行保留） |
| 背景、色块、边线、圆角、圆形/胶囊 | 原生形状（`radius_px` 推导 rect/rounded_rect/pill/circle；非均匀边框转原生线条） |
| 分隔线/连接线/虚线 | 原生连接线 |
| 局部 SVG/复杂插画 | 经显式 `raster_selectors` 栅格化为高 DPI 透明 PNG 图片层（`native_editable=False`）；离线 snapshot 的 PNG/JPEG/GIF/BMP/TIFF 图片按原格式复制为图片层（默认页备注采用格式中性“图片层”表述，不声称透明 PNG/重采样） |
| 页面备注 | PPTX notes |
| 整页截图/整页位图 | 明确拒绝（`full_page_raster_forbidden`） |
| 纯装饰阴影 | 清除 |

可编辑报告字段：`native_ratio`（= `metrics.native_object_ratio`）、`native_object_count`、`total_object_count`、`text_editable`（布尔，等价于全部文本原生且字符数 >0）、`editable_text_ratio`、`editable_text_chars`、`image_layers`（页、索引、相对路径、`fit`、`alt`、`rect_in`、`raster_scale`、`native_editable=false`）、`skipped`（页/类型/source_ref/原因）、`warnings`、`pages`、`totals`、`metrics`、`gates`、`output_sha256`、`canvas`、`font_policy`（含 `allowed_font_families`、`font_families_output`、`rich_text_supported`、`input_run_blocks/segments`、`italic_runs`、`letter_spacing_runs`、`passed_through_font_*`、`normalized_font_*`）、`security`。

- 目录模式产物：`deck.pptx`、`editable_map.json`、`report.json`（适配器报告，路径重写为相对名并脱敏）、`blueprint.json`、`conversion_report.json`、可选 `assets/`（内嵌图片字节的确定性副本）。
- 所有报告文本递归经过 `redact_report_text`，不写源路径/临时绝对路径，不回显备注/正文全文。
- `.pptx` 文件模式只原子写出该单个文件，转换报告在 `HtmlNativeResult.report` 中返回。

## 6. CLI 用法

```bash
# snapshot / blueprint JSON → 完整产物目录
pptforge design html-to-pptx deck.snapshot.json --out out/native

# 指定画布：standard（默认 13.333×7.5in）| wide | WxH
pptforge design html-to-pptx deck.snapshot.json --out out/native --canvas wide

# 只写单个 PPTX（原子、不覆盖）
pptforge design html-to-pptx deck.blueprint.json --out out/deck.pptx

# HTML 实时提取（需系统 Playwright+Chrome；仅局部 SVG 栅格化）
pptforge design html-to-pptx deck.html --out out/native \
  --page-selector .slide --raster-selector ".drawing svg" --raster-pages 1,2 --raster-scale 2

# 允许读取 HTML 目录之外的本地字体/资产目录（显式 opt-in；默认仅允许输入 HTML 所在目录）
pptforge design html-to-pptx deck.html --out out/native --asset-root ../fonts

# 注入外部提取器
pptforge design html-to-pptx deck.html --out out/native --extractor "python3 my_extractor.py"
```

- 成功：`rc=0`，stdout 打印页数、原生对象比例、文本可编辑、图片层数量与产物路径。
- 参数/输入/输出/构建错误：`rc=2`，stderr 以 `错误：` 开头，不产生半成品；已有目标（目录/文件/符号链接）一律拒绝覆盖。
- 原子写：目录模式先在目标父目录临时 staging，全部校验通过后 `renameat2(RENAME_NOREPLACE)`（不支持的平台回退为 mkdir+移动+回滚）发布；文件模式临时文件 + `os.link` 不覆盖发布；失败清理 staging 与本次创建的空父目录。

## 7. 错误契约

`HtmlToNativeError` 继承 `ValueError`，带稳定的 `code` 与 `issues` 列表；消息为中文且不含绝对路径（文件错误只给语义，不拼路径）。主要错误码：

| code | 含义 |
|---|---|
| `input_not_found` / `input_unreadable` / `unrecognized_input` | 输入不存在/不可读/无法识别 |
| `invalid_json` / `invalid_input` | JSON 解析失败/根类型非法 |
| `invalid_snapshot` | snapshot 字段/类型/颜色/尺寸/至少一个可编辑文本等校验失败 |
| `invalid_blueprint` | 生成/输入/适配器拒绝的 NativeDeckBlueprint 校验失败（含重复 `source_ref`、非 inches 蓝图配显式 `canvas` 重缩放） |
| `full_page_raster_forbidden` | 整页位图/整页截图拒绝 |
| `raster_target_has_text` | 试图栅格化含 HTML 文本的容器（正文必须原生） |
| `invalid_image` | 图片路径越界、不存在、损坏或格式不受支持（仅 PNG/JPEG/GIF/BMP/TIFF；WEBP/ICO 等在输入校验阶段早拒绝） |
| `assets_dir_required` | `extract_html_snapshot` 使用 `raster_selectors` 但未提供 `assets_dir`，或提取结果含图片层而 `assets_dir` 缺失（避免栅格资产被丢弃） |
| `extractor_limit_exceeded` | 实时提取超出资源上限（DOM 元素 >5000、单页形状 >2000/线条 >2000/文本块 >1500、网格线 >400、页面尺寸 >12000px、或栅格 w×h×scale² >64,000,000 像素）；snapshot 输入同类的数量/尺寸超限以 `invalid_snapshot` 拒绝 |
| `canvas_aspect_mismatch` / `invalid_canvas` | 画布比例/取值非法 |
| `invalid_font_policy` | 字号上下限非法（min<13 / max>200 / min>max） |
| `invalid_argument` / `invalid_policy` / `invalid_extractor` | 其他参数校验 |
| `html_extraction_not_available` | 无浏览器工具/无注入提取器而需要实时 HTML 提取（message 含 AESTH-005b/snapshot/安装或注入指引；旧名 `browser_tooling_missing` 仅作兼容别名说明） |
| `extractor_not_found` / `extractor_failed` / `extractor_timeout` / `extractor_invalid_output` | 外部提取器执行/输出失败（stderr 脱敏截断） |
| `page_selector_empty` / `page_size_mismatch` | 实时提取找不到页或各页尺寸不一致 |
| `quality_gate_failed` | 适配器 static/ooxml/semantic 质量门失败（或 `AdapterQualityError`），附收集 issues |
| `policy_failed` | 仅适配器 policy 策略门失败（如字体白名单/reading/图片面积策略），附 issues |
| `editability_gate_failed` | 构建后语义可编辑门（`evaluate_editability`）失败 |
| `adapter_failed` | 适配器未成功完成且无法归类到具体 gate，或未生成 deck.pptx；附脱敏错误 |
| `adapter_report_error` / `invalid_report` | 适配器 report.json 读取/结构非法，或报告字段非法（非有限数/非字符串键/不支持值） |
| `output_exists` / `output_error` / `invalid_output` | 输出目标已存在、父路径非法或发布失败 |
| `html_to_native_error` | `HtmlToNativeError` 默认/兜底错误码 |

## 8. CI 测试策略

`tests/test_aesth005_html_native.py` 不 skip、不依赖私有稿，覆盖：

- 合成多页 snapshot fixture：形状/边线/圆角/阴影清理、线条、文本（特殊字符、换行、对齐、valign、行高、font_weight）、图片占位、显式/自动 notes、空白块/越界形状/零线段跳过；
- 画布：默认标准、wide、自定义、1280×720 源映射、比例不匹配与非法参数；
- 字号策略：13pt 下限/200pt 上限、坐标映射、换行不丢文本、对比度修正、重叠修复；
- 全链路：snapshot → 原生 PPTX → 静态门 / OOXML 门 / 默认与 `native` 语义可编辑门 / `review_deck`；可编辑 map 与 adapter report 一致性、无 `<p:style>`/无阴影、字体全为 Microsoft YaHei（latin/ea/cs）、notes、图片层与透明 PNG、确定性（两次字节一致）；
- 输入/错误路径：格式错误、未知字段、重复 ref、损坏/越界/整页图片、输出已存在/符号链接、缺父目录失败清理、临时目录无残留；
- 外部提取器注入：callable、`.py` 脚本路径、`PPTFORGE_HTML_EXTRACTOR` 环境变量；错误脱敏；
- **安全回归**：默认无 `--no-sandbox`（显式 `PPTFORGE_HTML_ALLOW_NO_SANDBOX` opt-in 才启用并在报告/警告记录）；恶意 `<script>`/事件处理器不执行；外部 HTTP 请求/资源被阻断（本地计数服务器为 0）；隔离栅格页清除 `<script>`/`on*`/`javascript:`；`_sanitize_active_markup` 单测覆盖 SVG 大小写保留与危险属性清理；
- **实时浏览器分支（可选环境断言，不 skip）**：检测到本机 Playwright+Chrome 时对小型 HTML fixture 执行实时提取、SVG 栅格化、notes/文本原生、整页与文本容器拒绝；可见 `.notes` 保留且仅 `data-notes`/`aside.notes`/`[data-role="notes"]` 进入 notes；`<small>` 页码与 italic/runs/多字体提取（AESTH-006a 环境下验证 PPTX run 字体/斜体/颜色/字距）；混排 run/letter-spacing 盒宽不折行、flex 年份+季度对与标题不被位移/缩小；恶意大网格/DOM 元素/巨型栅格面积触发 `extractor_limit_exceeded`，页面尺寸超限 `invalid_snapshot`；工具缺失时断言 `html_extraction_not_available`（AESTH-005b/snapshot 指引）；
- **输入/适配器契约回归**：块字号触发 200pt 上限时 run 字号测量/框高/蓝图输出一致（同按源 px 钳制，不叠乘块比例）；snapshot 页数/DOM/形状/线条/文本块/图片/总元素/尺寸超限报 `invalid_snapshot`，实时提取超限报 `extractor_limit_exceeded`；WEBP/ICO 等不可嵌入图片在输入校验阶段报 `invalid_image`；JPEG/BMP 图片层默认备注格式中性；callable `allowed_families()` 策略三处 helper 一致映射；最小/旧适配器缺富文本字段时安全降级（无 TypeError、`rich_text_supported=false`、plain block）；适配器失败按 static/ooxml/semantic vs policy vs 未知分别映射 `quality_gate_failed`/`policy_failed`/`adapter_failed`；超长 HTML 文本（不 stat 路径）走 html_text；负坐标/越界形状按页交集裁剪；长 token（URL/标识符）按 `measure_fn` 硬断防止溢出；混淆 scheme（`java	script:`/`&#x09;javascript:`/`data:text/html`）清理且保留安全 `data:image/png|jpeg|gif`；launch 配置单一来源注入嵌入式脚本；legacy snapshot run `font_weight` 兼容推导 bold；`assets_dir_required` 错误路径；
- **文档可移植性检查**：`docs/design/html-native-bridge.md` 不含本机绝对路径/用户名/仓外路径引用；
- CLI：目录/文件模式、重复输出拒绝、非法画布/缺输入/非法参数 rc=2 与 `错误：` 前缀；
- 渲染分支：存在 `soffice`/`pdftoppm` 时渲染 PNG 并交给 `review_deck`；缺失时断言显式 `PreviewUnavailableError`。

本地验证命令（干净 venv）：

```bash
uv venv .venv
VIRTUAL_ENV=.venv uv pip install -e '.[dev]'
.venv/bin/ruff check src tests
.venv/bin/mypy src
TMPDIR=/tmp/pptforge-tmp .venv/bin/pytest
```

## 9. 本地 smoke 结果（私有稿仅本地验证，产物不入库）

对本地 14 页私有 Swatch/瑞士网格稿（HTML，1920×1080）执行：

- **实时 HTML 提取 + wide 画布（20×11.25in，与 NATIVE-001 口径对齐）**：14 页；原生对象 625/625 = 100%；可编辑文本字符 7289（ratio 1.0）；note 14/14；图片层 0；`min_font_pt=13.0`；`theme_style_refs=0`、`external_relationships=0`；经默认语义可编辑门与 `GatePolicy.native()` 通过；渲染 14 页 PNG + contact sheet 逐页回看，第 7 页大数字/说明/底栏经通用展示字自适应与重叠修复后无越界遮挡，整体结构与 NATIVE-001 对应。
- **默认 standard 画布（13.333×7.5in）**：同样 14 页、625/625 原生对象、文本可编辑；小字号块触发 331 次 13pt 下限提升、17 块重排、34 块换行、重叠/展示字调整；全部门禁通过，但密集页（如第 7/8 页）在 13pt 下限下相对版面偏紧，属下述已知限制。
- **一致性校验**：把 NATIVE-001 已抽取的 `B-native-blueprint.json` 作为原生蓝图输入（保留 20in 画布），产物指标与 NATIVE-001 报告逐项一致：14 页、原生对象 669/669 = 100%、可编辑字符 8125（ratio 1.0）、notes 14/14、`min_font_pt=13.0`、style/external 均为 0。说明桥接的 blueprint 直通路径不改变既有原生结果。
- 本地产物与渲染图写入仓库外的临时输出目录（不入库），不依赖任何固定本机路径。

评测提示：`review_deck` 启发式对私有原稿给出 `fail`（DENSITY/LAYOUT/SLOP 等告警，NATIVE-001 原稿同样为 `fail`）；桥接只保证结构、可编辑、门禁与报告兼容，不篡改启发式评分。

## 10. 已知限制

1. **标准画布的密集 1920×1080 稿**：几何等比缩到 13.333×7.5in 后，13pt 投影级下限会让 18–23px 小字相对版面放大约 1.4×，密集页可能出现换行/重排拥挤或视觉贴合；保证不丢文本、通过静态/语义门，但视觉保真需使用 `canvas="wide"`（20×11.25in）或提高源稿字号/降低密度。
2. **字号钳制**：小于 13pt 统一提升到 13pt，大于 200pt 封顶 200pt；块与 run 仍按 13pt 下限处理（reading 模式只放宽门禁阈值，不改映射/蓝图下限），块盒宽按最大 run 字号保守扩大。
3. **字体族/富文本**：默认策略输出 Microsoft YaHei；传入 `allowed_font_families`（需适配器为 AESTH-006a+）时按允许清单透传块/run 字体与 italic/color/size/letter-spacing。需要旧适配器时自动降级为块级 YaHei，并在报告标注 `rich_text_supported=false`；备注等继承默认字体的 run 通常为 YaHei，允许清单建议包含 Microsoft YaHei。本地缺失 YaHei 字体文件时度量回退 em 估算。
4. **阴影**：非原生保留，一律清除；不产出柔阴影。
5. **行高**：PPTX 行距钳制 0.8–1.25，避免超出文本框；极度松/紧的源行高不会逐像素复现。
   **空行**：只裁剪首尾空白行，内部空行保留并计入高度。
6. **形状语义**：矩形/圆角/胶囊/圆形、纯色/透明填充、单色实线/虚线边线、非均匀边框拆线；渐变网格仅识别 `repeating-linear-gradient` 简单网格；复杂 CSS 背景/裁剪/滤镜不还原。
7. **实时提取**：仅支持 `.slide` 风格页容器与常见 CSS；内置提取器默认禁用页面 JavaScript 并阻断非本地网络（依赖运行时 JS 生成内容的 HTML 不会渲染动态内容）；SVG 栅格化在隔离页渲染（依赖内联/可解析样式），极端外部字体/跨文档样式可能与原页略有差异；含 HTML 文本的容器拒绝栅格化。默认启用 Chromium 沙箱，只有显式 opt-in 才关闭并在报告告警；外部提取器不受桥接沙箱/路由控制。备注只认 `data-notes`/`[data-notes]` 属性与 `aside.notes`/`[data-role="notes"]`；普通 `.notes` 保留为可见内容。内联 `<small>`/`<em>`/`<code>` 等提取为字符级 runs（不支持 run 级 line-height 独立字段，行间距仍由块级 `line_height` 控制）；极端 CSS `font-variant`/自定义字距/连字不保证逐像素一致。
8. **图片层**：`raster_selectors` 需显式指定；不自动识别任意复杂插画；整页图片一律拒绝；图片按内容哈希复制到输出 `assets/`。
9. **蓝图单位**：只有 `units="inches"` 的蓝图支持显式 `canvas` 重缩放；`normalized` 等非 inches 蓝图配 `canvas` 会报 `invalid_blueprint`（`canvas=None` 保留原单位与原画布）。
10. **重叠/布局**：通用启发式（展示字带内自适应 + 冲突评分位移 + 字号回缩）不内嵌任何私有稿专用覆盖；run 宽度按字体类别启发式估算（不加载第三方字体文件），不同字体实际字宽可能有几个百分点误差，盒宽以浏览器源 bbox + 保守留白兜底；同排 flex/inline 对按“并排”规则避免被纵向带拆开；极端自定义艺术排版可能仍需人工微调。原生形状仍由适配器 `add_box` 输出 `roundRect`（`radius=0` 时几何等同于矩形），零半径转 `rect` 的后处理留给后续 AESTH-006 与适配器协同。
11. **预览/评审**：桥接不自动渲染或调用 VLM；`review_deck` 启发式告警不代表桥接失败。完整视觉确认由调用方按设计评审流程执行。

## 11. 与 AESTH-006 的衔接

AESTH-006 可在不改本桥接契约的前提下接入：

- 在 `SlideForgeNativeAdapter` / 后处理层实现零半径 `roundRect → rect`、展示字/标题层级映射与更细的阴影/样式策略；
- 在 `convert_html_to_native` 外层接入 stylepack/template 解析（当前输入已携带 `role`、颜色、notes、font_policy 与逐页诊断，可直接作为模板化输入）；
- 增设更精细的语义布局/骨架重建前，保留本模块的快照 contract 与 `HtmlToNativeError` 错误码；
- 若扩展提取器：外部提取器协议保持 `--html/--out/--assets-dir/--page-selector/--raster-*` 不变，即可替换内置浏览器实现而不影响 CI 离线快照路径与既有测试。
