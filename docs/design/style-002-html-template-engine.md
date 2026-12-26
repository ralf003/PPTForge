# STYLE-002 · 通用 HTML 风格模板引擎

> 分支：`agent/style002-html-template-engine-20261226-1150`（基于 `dd97c94`）
> 模块：`pptforge.design.html_template` + `pptforge.design.html_templates`
> 引擎版本：`1.0.0`；outline schema：`1`；模板版本：`1.0.0`

## 1. 目标与边界

把 STYLE-001 / OSS-002 已验证的三套视觉方向（A editorial 纸本评论、B swiss 瑞士网格、
C technical 技术蓝图）产品化为**通用、确定性、离线**的 HTML 风格模板引擎：

- 输入严格校验的语义大纲 `DeckOutline`（不写任何绝对坐标）；
- 模板由 AESTH-004 stylepacks tokens 驱动：色板、字阶、栅格、间距、圆角、发丝线全部来自
  `pptforge.design.tokens`；HTML 专用字体栈、字阶倍率、版式常量放在
  `src/pptforge/design/html_templates/*.json`，Python 代码不散落颜色/字号硬编码；
- 输出固定 **1920×1080** 的 standalone HTML deck：无外链、无脚本、无字体二进制、无时间戳/随机量；
- 同一套布局可离线导出 html_native `dom_snapshot` JSON（`outline_to_snapshot`），
  与 AESTH-005a/b 的离线桥接/浏览器提取契约对齐；
- 不引入任何第三方依赖（仍只有 `python-pptx` / `PyYAML` / `Pillow`），不改 CLI/adapters/
  editability/critics，不复制 AGPL 项目代码或品牌资产，不包含任何私有稿内容。

公共 API：

```python
from pptforge.design.html_template import (
    DeckOutline, SlideSpec, SlideElement, LabelValue, ChartSeries,
    HtmlDeck, render_html_deck, outline_to_snapshot, validate_outline_data,
)

deck = render_html_deck(outline, style_id="swiss", density="standard",
                        cover_density=None, out_path="out/deck.html")
snapshot = outline_to_snapshot(outline, style_id="swiss")
```

`render_html_deck` 返回 `HtmlDeck`（`html` 字符串 + 脱敏元数据 `to_dict()`，不含本地路径）；
`out_path` 可选，原子写入 UTF-8 文件。`style_id` 仅支持 `editorial` / `swiss` / `technical`，
未知风格抛 `StylePackNotFoundError`；非法 outline/密度/字段抛 `DesignValidationError`。
模板 token 加载（`HtmlTemplate.from_dict` / `validate_html_template_data` /
`load_html_template`）对缺 key、嵌套 mapping 未知 key、类型错误与非 mapping 输入统一抛
`StylePackValidationError` 并携带明确字段路径，不泄露原始 `KeyError`/`TypeError`。

## 2. Outline Schema（严格 dataclass）

所有模型继承 `DesignModel`，构造即校验；`from_dict` 拒绝未知字段；`to_dict` 输出确定顺序。

### DeckOutline（`schema_version=1`）

| 字段 | 类型 | 说明 |
| --- | --- | --- |
| `title` | str（必填，非空） | deck 标题，也用于 HTML `<title>` 与页脚 |
| `subtitle` | str | 可选副标题 |
| `author` | str | 可选作者，写入页脚与 snapshot `author`（空则 `PPTForge`） |
| `slides` | tuple[SlideSpec]（非空） | 至少一页 |
| `schema_version` | int = 1 | 仅支持 1 |

### SlideSpec

| 字段 | 类型 | 说明 |
| --- | --- | --- |
| `role` | str（必填） | `cover / agenda / section / content / key-points / cards / data / chart / table / timeline / roadmap / comparison / quote / summary` |
| `title` | str（必填，非空） | 页面标题 |
| `subtitle` | str | 副标题（正文页作为 muted 说明） |
| `action_title` | str | 行动主张/lede（与 title 分层呈现） |
| `kicker` | str | 眉题；缺省自动使用角色英文标签 |
| `elements` | tuple[SlideElement] | 除 `cover` / `section` 外不得为空 |
| `notes` | str | 备注；为空时自动生成确定性摘要（角色/标题/主张/元素摘要，≤800 字） |

### SlideElement（按 `kind` 严格校验）

通用字段：`kind`、`title`、`text`、`caption`、`items`、`pairs`、`headers`、`rows`、
`categories`、`series`、`image_path`、`alt`。`LabelValue(label, value, note="")`、
`ChartSeries(name, values)`。

| kind | 必填 | 可选 | 语义 / 渲染 |
| --- | --- | --- | --- |
| `text` | `text` | `title`, `caption` | 段落/说明 |
| `bullets` | `items`（非空非空串） | `title`, `text`, `caption` | 要点；`text` 为导语 |
| `cards` | `pairs`（label=标题, value=正文, note=角注） | `title`, `text`, `caption` | 条目卡/网格 |
| `kv` | `pairs` | `title`, `caption` | 事实/参数侧栏；有主内容时自动成为右栏（双栏） |
| `stat` | `pairs`（label=指标名, value=大数字, note=口径） | `title`, `text`, `caption` | 数据页大数字 |
| `table` | `headers`, `rows`（等长、行非全空） | `title`, `caption` | 账本/矩阵；单元格允许空串 |
| `comparison` | `headers`（≥2）, `rows` | `title`, `text`, `caption` | 对比矩阵；`text` 为结论注 |
| `chart` | 数据模式：`categories`+`series`（等长，数值非负有限）；占位模式：`text` | `title`, `text`, `caption` | 数据模式生成原生矩形+文本柱状图；占位模式为虚线框 |
| `image` | `image_path`（相对路径，禁绝对路径/`..`/盘符/URL/反斜杠） | `title`, `caption`, `alt` | 占位框 + 路径/alt 原生文本；不输出 `<img>` |
| `timeline` | `pairs`（label=时间/里程碑, value=描述, note=角注） | `title`, `text`, `caption` | 时间线/路线图列 |
| `quote` | `text` | `title`, `caption` | 引语；`caption` 为出处 |
| `callout` | `text` | `title`, `caption` | 底部结论带（style 各自实心/全幅形式） |

显式错误：未知 slide role、未知元素 kind、缺必填字段、使用该 kind 不允许的字段、
空标题、空内容（含必填文本字段为纯空白/换行/tab）、表格列数不一致、chart 类目/系列
长度不一致、负值、非法图片路径、未知字段、错误 schema_version。

## 3. 三套视觉风格（tokens + 版式清单）

### 3.1 派生规则

- 画布：1920×1080；stylepack `tokens.canvas_width_in=13.333`，`1in ≈ 144px`，`1pt ≈ 2px`。
- 色板：stylepack `tokens.palette` 全量写入 CSS 变量 `--color-*`，全部形状/文本只引用变量或
  palette token 名（代码无十六进制硬编码）。
- 字阶：`type_scale[key] × (1920/(canvas_width_in*72)) × template.type_multipliers[key]`，
  结果取整且下限 26px（=13pt 投影级下限），写入 `--type-*`。
- 栅格：`--grid-columns / --grid-margin-x / --grid-margin-y / --grid-gutter / --grid-col-width`
  由 stylepack `tokens.grid` 推导；画面边距/栏宽全部由它计算。
- 间距/发丝线/圆角：`tokens.spacing`、`tokens.hairline_pt×2`、`tokens.radius`（三套均 0）。
- 密度：`density` / `cover_density` ∈ `compact(0.88) / standard(1.0) / airy(1.14)`，
  仅缩放间距、内边距与栏/行 gap，不改色板/字阶 token；`SlideSpec` 无密度字段，按 deck 级控制。

| 项目 | editorial | swiss | technical |
| --- | --- | --- | --- |
| 字体栈（首字体 + fallback） | `Newsreader`（Noto Serif CJK SC / Source Han Serif CN / Microsoft YaHei / serif）；正文 Source Han Sans CN；等宽 IBM Plex Mono | `Archivo`（Source Han Sans CN / Noto Sans CJK SC / Microsoft YaHei）；正文 Source Han Sans CN；等宽 IBM Plex Mono | `IBM Plex Sans Condensed`（Source Han Sans CN / Noto Sans CJK SC / Microsoft YaHei）；等宽 IBM Plex Mono |
| 色板来源 | stylepack editorial（暖纸底/墨色/铁锈 accent） | stylepack swiss（纸白/黑/群青蓝 accent） | stylepack technical（石墨底/琥珀 accent/青色 accent_alt） |
| 实测字阶 px（cover_title / page_title / section / body / caption / footnote / stat） | 205 / 78 / 100 / 36 / 28 / 26 / 317 | 180 / 84 / 99 / 36 / 28 / 26 / 312 | 140 / 67 / 86 / 36 / 28 / 26 / 186 |
| 栅格（mx / my / gutter） | 120 / 79 / 32（12 栏） | 104 / 75 / 29（12 栏） | 101 / 72 / 26（12 栏） |
| 签字元素 | 报头双线（仅封面）、斜体衬线大数字/页码、铁锈实心命题面板、账本横线 | 顶部结构线、超大蓝/黑序号、蓝/黑面板、顶部粗规则分点、无卡片阴影 | 30px 工程图框 + 角标、96px 网格 CSS 层（仅视觉，不进 snapshot）、单色号 `SHEET NN / TOTAL`、琥珀全幅结论带 |

### 3.2 三套都覆盖的版式

| Outline role / 元素 | editorial | swiss | technical |
| --- | --- | --- | --- |
| `cover` | 报头双线 + 衬线巨标题 + 右侧铁锈命题面板 | 顶部结构线 + 大字号标题 + 右侧蓝底编号面板 + 右上页码 | 图框/网格 + 大标题 + 右侧青色描边 `FIG. 01 · SYSTEM` 面板 + 左下 meta 网格 |
| `agenda` | 斜体序号 + 衬线标题 + 说明行 + 右侧铁锈决策面板 | 蓝色巨序号 + 黑/蓝粗规则行 + 右侧黑底面板 | 等宽 `01/02` + 青色序号 + 细规则行 + 右侧青色描边索引面板 |
| `section` | 眉题 + 衬线章节标题 + 右侧斜体巨型页码 | 蓝底超大海报序号 + 章节标题 | `SHEET` 眉题 + 大标题 + 右侧青色 `stat` 级页码 |
| `content` / `key-points` | 标题/action title + 正文；要点斜体序号单列（>6 自动双列）；`kv` 自动右栏双栏；卡片为 2 列无框顶部细线条目 | 标题/页码 + 要点 3 列方格（顶部 3px 规则 + mono 序号）；`kv` 双栏；卡片 3 列白底+顶部蓝/黑规则；无圆角无阴影 | 标题 + 青色 action title；要点 5 列步骤流（青/琥珀顶部线 + mono 步骤号）；`kv` 双栏；卡片 2 列青框面板 + mono 索引 |
| `cards` | 卡片元素专用：2 列条目 + 顶部线 + 斜体强调 | 3 列白底网格 + 蓝/黑顶线 | 2 列工程面板 + 青色边框 + 序号 |
| `data` | `stat`：巨型衬线数字并排（第二数铁锈色）+ 指标/口径；可叠 context 文本 | `stat`：海报级字体（第二数蓝色）+ 指标/口径 | `stat`：2 列描边数据面板（label=cyan mono，value=ink/cyan） |
| `chart` | 水平条形账本图（原生矩形条 + 类目/系列/数值文本） | 垂直分组柱图（蓝色基线 + 蓝/黑柱） | 水平条形图 + 青色基线；标题/类目/数值为 mono/正文文本 |
| `chart` 占位 | 虚线框 + `CHART PLACEHOLDER` + `text` | 同上（surface 填充） | 青色虚线框 + 等宽标签 |
| `table` | 账本：无填充，顶/表头/底双规则 + 发丝行线 | 蓝色表头填充白字 + 白/纸底交替行 | 深色表头面板 + 青色表头字 + 外框/列线/行线 |
| `timeline` / `roadmap` | 顶部细线（首列铁锈粗线）+ 斜体时间 + 描述；`roadmap` 的 cards 自动转列 | 顶部 4px 黑/蓝线 + 大字号时间 | 描边面板 + 顶部青/琥珀线 + mono 时间 |
| `comparison` | 同账本表 + 底部斜体结论注 | 同蓝表头表 + 底部注 | 同深色表头表 + 底部注 |
| `quote` | 上下双线拉引 + 衬线引语 + mono 出处 | 无装饰大字引语 + 蓝色 mono 出处 | 青色描边框 + `STATEMENT` 标签 + 大引语 |
| `image` | 虚线占位框 + `IMAGE PLACEHOLDER`/alt/相对路径原生文本 | 同上（surface） | 青色虚线框 + mono 路径 |
| `summary` | 行动项（要点/卡片）+ 底部铁锈结论带 | 行动项 + 底部蓝色结论带 | 行动项 + 全幅琥珀结论带 |

AI-slop 规避：三套均无圆角卡片堆叠（`radius=0`）、无投影、无标题下装饰线、无渐变/装饰色条
（technical 网格为风格 token 明确允许的图框/网格语法，实现为 CSS `linear-gradient` 装饰层，
不参与提取）；颜色只来自 stylepack palette。

## 4. HTML DOM 契约（与 AESTH-005a/b 对接）

### 4.1 文档结构

```html
<!doctype html>
<html lang="zh-CN" data-pptf-style="swiss" data-pptf-style-version="1.0.0"
      data-pptf-template-version="1.0.0" data-pptf-engine-version="1.0.0"
      data-pptf-schema="1">
<head>… <style>…</style></head>
<body><main class="pptf-deck" data-pptf-style="swiss" …>
<section class="slide pptf-slide pptf-role-content"
         data-role="content" data-pptf-role="data" data-slide-index="6"
         data-notes="…">
  <!-- 可选：technical 只有 <div class="pptf-grid" aria-hidden="true"></div> -->
  <div class="pptf-shape" data-pptf-node="shape" data-pptf-role="callout-band" style="…"></div>
  <div class="pptf-rule pptf-rule-horizontal" data-pptf-node="line" data-pptf-role="rule" style="…"></div>
  <div class="pptf-text pptf-font-display" data-pptf-node="text" data-pptf-role="title" style="…">…</div>
</section>
</main></body></html>
```

约定：

- 页面选择器 `.slide`（字段 1920×1080，绝对定位像素几何，`overflow:hidden`）。
- `data-role`：**桥接可接受的归一化角色** `cover | section | content | summary`
  （`agenda/key-points/cards/data/chart/table/timeline/roadmap/comparison/quote` 归一为 `content`）；
  `data-pptf-role` 保留大纲原始语义 role。
- 备注仅写入每个 `.slide` 的 `data-notes`（换行以 `&#10;` 保留，HTML 转义）；不生成可见
  `.notes`/`aside`，不会污染文本提取。每页必非空（显式 notes 或自动摘要）。
- 节点：`data-pptf-node="shape" | "line" | "text"` 全部带 `data-pptf-role`
  （`title`、`subtitle`、`action-title`、`kicker`、`callout`、`callout-label`、`page-number`、
  `footer`、`table-head/table-cell`、`chart-bar`、`chart-legend`、`chart-category`、
  `chart-value`、`stat-value`、`timeline-time`、`quote-text`、`image-frame`、`image-alt`、
  `image-path` 等）。图片占位框额外带 `data-pptf-kind="image"` 与 `data-image-path`。
- 文本节点全部为独立绝对定位块（`display:flex; flex-direction:column; white-space:pre-wrap;
  overflow-wrap:break-word`），无嵌套行内富文本，因此浏览器提取器按节点即得到干净的原生文本块；
  字号≥26px、颜色为 `#RRGGBB`（经 CSS 变量）。形状只使用直角矩形（`border-radius:0`、
  `box-shadow:none`）。线条为单边 `border-top`/`border-left` 的 0 宽度规则，浏览器提取器将其识别为 line。
- CSS 变量：`:root` 包含 `--color-*`（palette 全量）、`--font-display/body/mono`、
  `--type-*`、`--grid-*`、`--space-*`、`--hairline`、`--radius-*`、`--grid-line`、`--grid-step`、
  `--pptf-style`、`--pptf-engine-version`；含 `@page { size: 1920px 1080px; margin: 0; }`、
  `@media print` 分页与精确打印颜色规则。
- 无 `<script>` / `<link>` / `@import` / `url(...)` / `http(s)://` / `<img>` / 外部字体；
  形状无阴影，无整页位图。
- 合法字体栈：OFL 名称在前（`Newsreader` / `Archivo` / `IBM Plex Sans Condensed` /
  `IBM Plex Mono` / `Source Han Sans CN` / `Noto Serif CJK SC` 等），显式包含
  `Microsoft YaHei`（或 Noto/Source Han）fallback，只引用字体名不打包二进制。

### 4.2 与 html_native 的两条桥接路径

1. **浏览器提取（AESTH-005b `extract_html_snapshot` / `convert_html_to_native`）**：
   - 默认 `page_selector=".slide"`；读取 `data-role`（已归一化，合法）、`data-notes`、
     计算样式（字体/字号/颜色/对齐/行高/字距/斜体）、背景/边框形状、单边线；
   - `technical` 的 `.pptf-grid` 是纯 CSS 装饰层（background-image 为 linear-gradient，无纯色背景/无边框），
     提取器不会产出数百个 1px 网格形状（与 005b 参考 v3 一致），网格只影响肉眼渲染；
   - 正文/表格/图表标签均为原生文本块，柱形与面板为原生形状/线条，可编辑；
   - 未使用栅格化/整页截图（`image_layers=[]`）。
2. **离线确定性 snapshot（`outline_to_snapshot(outline, style_id)`）**：
   - 与 HTML 同一次布局计算直接产出 `kind="dom_snapshot"`, `schema_version=1`,
     `width_px=1920`, `height_px=1080`, `pages[]`（role/background/notes/shapes/lines/
     text_blocks/images=[]），无时间戳、无绝对路径；
   - 可直接 `convert_html_to_native(snapshot, out_dir, canvas="standard")` 或
     `snapshot_to_blueprint(snapshot, canvas="standard")`；
   - 与浏览器提取的差异：snapshot 文本块使用布局盒矩形（列宽可用空间），浏览器提取使用
     字形紧包围盒；两者语义、角色顺序、notes、颜色与文字一致。`technical` 网格仅存在于 HTML CSS。

## 5. 限制与已知取舍

- 仅内置三套风格；新增风格需：`html_templates/<id>.json` + `_BaseStyle` 实现 +
  `_STYLE_RENDERERS` 注册 + 测试；stylepack 须先存在。
- 无行内富文本 runs（每个元素/单元格单一样式）；无图表多轴/饼图/折线，仅分组柱状图
  （editorial/technical 横向、swiss 纵向），数值限定非负有限数；表格/对比矩阵不支持合并单元格。
- 图片元素为**占位框 + 原生文本**（title/alt/相对路径）；不内嵌 base64、不访问文件/网络；
  如需真实插画图层，由桥接层 `raster_selectors` 选择局部 SVG/插画（严禁整页截图）。
- 文本换行/字号自适应使用确定性字符宽度估算（CJK 全宽、拉丁近似），离线无浏览器度量；
  极长文本会降至 26px 下限，仍不允许时不会截断文本，但建议在 outline 层控制密度。
- 浏览器实际渲染依赖本机字体回退：未安装 OFL 字体时回退 Source Han / Noto / Microsoft YaHei /
  系统 sans/serif；PPTX 适配默认策略仍将字体回退到 `Microsoft YaHei`（允许清单策略可保留
  `font_family` 第一字体，如 `Archivo` / `Newsreader` / `IBM Plex Sans Condensed`）。
- 字号 26px（13pt）在标准 16:9 画布换算时可能触发适配层 12.9997pt→13pt 下限夹取告警，
  文本不丢失、门禁通过。
- 技术网格仅 HTML 可见，不进入 snapshot/native（避免引入大量无意义 1px 形状）。

## 6. 测试、证据与后续 AESTH-007 集成

### 6.1 自动化验证

- `tests/test_style002_html_template.py`：15 个用例（无 skip），覆盖严格 outline 校验/未知字段、
  三风格确定性/转义/HTML 结构/1920×1080/CSS tokens 与字体栈/无外链无脚本/notes data-notes/
  未知风格与非法密度报错/全角色与全元素类型（text/table/chart/图表占位/image 占位）/
  密度控制/快照契约（边界/颜色/字号/notes）/`snapshot_to_blueprint` + `convert_html_to_native`
  原生 PPTX（门禁全绿、原生文本可编辑、幻灯片文本与备注核对）/模板加载严格校验/
  可选 Chrome smoke 分支（默认执行确定性断言，不 skip）。
- 完整仓库验证（本地新建干净 venv，`PYTHONPATH` 指向本分支源码）：
  - `ruff check src tests` → 全部通过；
  - `mypy src` → 82 个源文件无问题；
  - `pytest` → **917 passed**（其中新增 15 项，旧测试原样通过）。

### 6.2 本地渲染 / 桥接 smoke（产物不入库）

合成 outline（15 页，覆盖全部 role 与 value 类型）在本地临时目录生成三风格 HTML + snapshot；
本地 Chrome/Playwright 渲染 QA 与 PNG 联系表输出到本地演示目录（均不入库，仓库无私有内容）：

- Chrome DOM QA（Playwright + 本地 Chrome）：三风格各 15 页，JS 错误 0，
  slide 溢出 0，文本重叠 0，最小可见字号 26px（仅有因精确行高与字形墨迹差导致的
  `scrollHeight > clientHeight` 提示，页面 overflow 可见、无裁切）；
- AESTH-005b 提取器（`aesth005b` 本地分支 `extract_html_snapshot`，Chrome headless）：
  - editorial：15 页 / notes 15 / text 214 / shapes 18 / lines 42；
  - swiss：15 页 / notes 15 / text 213 / shapes 29 / lines 46；
  - technical：15 页 / notes 15 / text 233 / shapes 49 / lines 157（CSS 网格未生成形状）；
  - 三风格提取结果经 `convert_html_to_native(canvas="standard")` 均 `static_ok/semantic_ok/
    editability_ok/adapter_policy_ok/ooxml_ok=true`、`text_editable=true`、`native_ratio=1.0`；
- 离线 `outline_to_snapshot` 同样三风格全部门禁通过、`native_ratio=1.0`、`image_layers=[]`。

### 6.3 后续 AESTH-007（content → outline → HTML）集成方式

1. 将现有 `DesignInput`/`Page`/items/table/chart 映射为 `DeckOutline`：
   - `Page.role`：`cover→cover`、`section→section`、`summary→summary`，其余 `→content`；
   - `Page.skeleton` 语义映射：`stat→data`（items/指标→`stat.pairs` 或 `kv`）、`table→table`、
     `chart→chart`（categories/series 直传）、`flow→timeline`（steps→`timeline.pairs`）、
     `matrix→comparison`、`track→content` / `cards`；无 skeleton 的 content 按 items 选择
     `bullets`/`cards`；
   - `Page.title` → `SlideSpec.title`（若有陈述式结论可填入 `action_title`），
     `Page.subtitle`/`slide_notes` → `subtitle`/`notes`；
   - 证据/口径/缺口写入 `SlideSpec.notes`（不占图面），保持现有 provenance 语义；
   - 图片/插画若仅有相对路径，先落为 `image` 占位或交给桥接层局部栅格化。
2. 风格选择：`style_id = stylepack.style_id`（editorial/swiss/technical，沿用 AESTH-004
   `auto_select_style` / CLI `--style`），可选 `density` / `cover_density`。
3. 产物链：`render_html_deck(outline, style_id, out_path=...)` 产出可人工预览的 HTML；
   原生 PPTX 走 `outline_to_snapshot(outline, style_id)` → `convert_html_to_native(snapshot, out_dir)`
   （离线，无浏览器依赖；浏览器提取作为可选同级校验）。
4. 渲染回看与门禁沿用现有 `build → run_gates → 渲染逐页 PNG → 多模态回看` 链路；HTML 模板
   不替代 PPTX 专项质量门。

## 7. 改动文件

- 新增 `src/pptforge/design/html_template.py`（模型、三风格布局、HTML 渲染、snapshot 适配）
- 新增 `src/pptforge/design/html_templates/{__init__.py,editorial.json,swiss.json,technical.json}`
- 新增 `tests/test_style002_html_template.py`
- 新增 `docs/design/style-002-html-template-engine.md`
- 未修改既有 exports、CLI、adapters、editability、critics、依赖或 CI 配置。
