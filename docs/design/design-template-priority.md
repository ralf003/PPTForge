# AESTH-004 风格模板优先级与内置风格模板包

- 日期：2026-12-26
- 分支：`agent/aesth004-template-stylepacks-20261226-0415`
- 基线：`origin/main` `97ea527`（AESTH-001/002/003 已合并）
- 范围：`src/pptforge/design/**`（新增 `tokens.py`、`template.py`、`stylepacks/`）、`tests/test_design_template_priority.py`、本文件。
- 结论：把“风格模板优先级 + 3 套内置风格模板包”落成确定性工程库：
  `resolve_design_source(...)` 严格按 **用户模板 > 用户显式风格 > 源 PPT 品牌/模板 > 内置预设风格** 解析，
  产出可序列化、脱敏、可回放的 `DesignSource`；3 套自有风格包（`editorial` / `swiss` / `technical`）
  提供 token、WCAG 对比度校验、语义版式目录、反 AI-slop 清单、review profile 映射与 provenance。
  不新增依赖、不修改 CLI/generate/refine/adapters、不改任何 C0 路径、不打包外部素材/字体。

## 1. 优先级规则

`resolve_design_source(template_path=None, source_deck_path=None, style_id=None, default_style=None)`
按固定优先级解析，显式输入互不静默替换：

| 优先级 | `DesignOrigin` | 触发条件 | 继承/采用内容 | 布局策略 |
| --- | --- | --- | --- | --- |
| ① 最高 | `user_template` | 提供 `template_path` | 模板母版/版式关联、主题色、字体策略、Logo 元数据、画布尺寸 | 继承模板版式（`inherited_layouts=true, layout_rebuilt=false`） |
| ② | `user_style` | 未给模板，提供 `style_id` | 主题 token 全部按内置风格包；源稿（若给）只保留主题/Logo **元数据**供审计 | 版式按风格包语义目录 + 确定性骨架重建 |
| ③ | `source_theme` | 未给模板/风格，`source_deck_path` 有效品牌主题 | 源稿主题色、字体策略、母版、画布、Logo 元数据 | **旧版式/旧布局不保留**，`inherited_layouts=false, layout_rebuilt=true` |
| ④ 最低 | `preset_style` | 其余情况（含无品牌/空源稿回退） | `default_style` 或自动选择（确定性默认 `swiss`） | 风格包语义目录；`layout_rebuilt=true` |

### 1.1 “源稿品牌继承但布局重建”的含义

源稿（`source_deck_path`）常带旧的丑布局（文本/形状拼贴、低密度版式）。本解析器只把源稿当作
**品牌主题来源**：

- 继承：`theme_slots`（经 `palette` 语义映射）、字号/网格基线之外的字体策略（若在微软雅黑体系内；
  否则回退 `Microsoft YaHei` 并记录 `DS004`）、母版、画布尺寸、Logo/资产元数据（母版/版式/页面
  内嵌图片的数量、位置与 sha256 列表，不复制二进制、不保存坐标）；
- 不继承：旧 slide 内容、旧版式几何、旧页眉页脚布局。`SourceMetadata` 显式写入
  `inherited_layouts=false` / `layout_rebuilt=true`，并记录源稿 `layout_count` 仅作 provenance；
- AESTH-005 重建时按 `stylepack` 语义版式目录 + `engine/skeletons.py` 重新生成页面，
  仅把继承到的主题/品牌信息作为 token 输入（模板优先场景才保留模板母版/版式基底）。

### 1.2 显式覆盖与回退记录

- 模板 + 源稿：模板最高，源稿只做合法性检查/只读校验，记录 `DS006`（info）；
- 模板 + `style_id`：模板最高，`style_id` 仍会校验存在性但不采用，记录 `DS007`（info）；
- 源稿 + `style_id`：`user_style` 覆盖源品牌主题/画布，源稿主题/品牌信息仍进 metadata，
  Logo 元数据可选保留（`inherited_logo=true` 仅表示元数据保留，不表示复用旧页面），记录 `DS005`；
- 源稿 + `default_style`：源稿品牌优先于 `default_style`；无品牌/空源稿时才用 `default_style`；
- 无任何来源：回退内置预设并记录 `DS001`（warning），不算错误；
- 自动选择：`auto_select_style()` 当前确定性返回 `swiss`（与 OSS-002 推荐的默认主线一致），
  不做内容猜测；可用 `default_style` 显式改选。

### 1.3 错误语义

| 场景 | 行为 |
| --- | --- |
| 模板/源稿文件不存在、目录/非普通文件、非 `.pptx`、空文件、损坏 zip/非演示包、超过 100 MiB、加密（OLE 魔数） | 抛 `DesignInputError`，稳定 `code`（`template_missing` / `template_not_file` / `template_invalid_type` / `template_corrupt` / `template_encrypted` / `template_too_large` / `template_unreadable` / `template_invalid_path`，源稿同前缀 `source_*`）；**不静默换模板**；错误文本不含内部路径 |
| 模板/源稿只读 | 仅以只读方式解析 zip/`Presentation`，从不写回；测试断言 sha256 前后一致 |
| 源稿仅 Office 默认无品牌主题（标准 Office 色板 + Calibri/宋体等默认字体） | `brand_detected=false`，回退内置预设（默认 `swiss` 或 `default_style`），记录 warning `DS002` |
| 模板主题缺失/不可解析 | 模板仍按 `user_template` 采用（画布/母版/版式保留），主题 token 回退默认安全色板，记录 `DS003` |
| 源稿主题缺失/不可解析 | 不作源品牌，回退内置预设，记录 `DS003` |
| 源稿 0 页（空稿） | 即使主题带品牌色也不作源品牌，回退内置预设，记录 `DS011`；`metadata.slide_count=0` |
| 源稿缺失（未提供 `source_deck_path`） | 正常按优先级落到预设，记录 `DS001`（或已有 `style/template` 时按高优先级解析） |
| 显式 `style_id`/`default_style` 未知或为空 | 抛 `StylePackNotFoundError`（`DesignValidationError`/ValueError 子类，不静默回退）；路径样式的输入在错误消息中脱敏 |
| 模板/源稿字体不在微软雅黑体系 | 回退 `Microsoft YaHei`（latin/ea/cs 同设），`inherited_fonts=false`，记录 warning `DS004` 并保留原主题字体名到 `metadata.theme_fonts` |

`SourceMetadata` 的 `inherited_layouts` 与 `layout_rebuilt` 互斥校验（不能同时为真），保证
“声称继承旧版式又声称重建”的矛盾状态在构造时即失败。

## 2. 内置风格模板包（3 套）

目录 `src/pptforge/design/stylepacks/`：`__init__.py`（模块 API，等价于 `stylepacks.py` 入口）+
`editorial.json` / `swiss.json` / `technical.json`。全部为 PPTForge 自有 MIT 资产，不包含任何图片、
图标、模板或字体二进制；`provenance` 显式记录许可证/来源/无外部素材/字体策略。

### 2.1 定位与 token 摘要

| 风格 | 定位 | 底色/墨色/锚点色 | 关键对比度（ink/bg, muted/bg, on_accent/accent, accent/bg） | 字阶 body/page_title/stat | 网格（12 栏） | 圆角/发丝线 |
| --- | --- | --- | --- | --- | --- | --- |
| `editorial` 纸本评论 | 对外阅读/评审材料：暖纸底、铁锈锚点、大字号评论版式 | `F3EEE3` / `181511` / `B23A1E` | 15.73 / 5.38 / 5.97 / 5.16 | 18 / 34 / 72pt（ratio 1.333） | 0.83in 边距 / 0.22in 栏距 | 全 0 / 1.0pt |
| `swiss` 瑞士网格 | 内部评审/主线模板：12 栏硬网格、群青信息块、投影稳定 | `F7F6F1` / `0A0A0B` / `1E2BFF` | 18.29 / 6.04 / 7.38 / 6.82 | 18 / 42 / 80pt（ratio 1.5） | 0.72in 边距 / 0.20in 栏距 | 全 0 / 1.5pt |
| `technical` 技术蓝图 | 技术深潜/数据密集评审：石墨深底、琥珀结论带、青色结构标注 | `0B1116` / `EEF1EC` / `FFB000` | 16.66 / 7.24 / 10.36 / 10.36 | 18 / 32 / 64pt（ratio 1.25） | 0.70in 边距 / 0.18in 栏距 | 全 0 / 1.0pt |

完整 9 槽语义 palette（`background/surface/panel/ink/muted/accent/accent_alt/on_accent/rule`）、
字号阶梯（`cover_title/cover_sub/section/page_title/item_name/body/caption/footnote/stat`）、
间隔阶梯（`spacing xs→xl`）、`radius`、`hairline_pt`、`line_rules` 均在各自 JSON 中声明；
三套均 `schema_version=1`、`version=1.0.0`。

**WCAG 校验**：`tokens.contrast` 声明 `min_body=4.5`、`min_large=3.0` 与显式 `checks`
（`foreground/background/minimum`，覆盖 `ink/background`、`ink/surface`、`muted/background`、
`on_accent/accent`、`accent/background` 等必需配对）。`TemplateTokens.validate()` 逐对实算对比度，
低对比/非法 token/降低阈值/缺少校验项/非法十六进制颜色均抛 `StylePackValidationError`。

**字体策略**：不打包外部字体；三套风格包的 `body/display/mono/allowed/fallbacks` 全部限定在
微软雅黑体系（`Microsoft YaHei`、`Microsoft YaHei UI`、`微软雅黑`、`微软雅黑 UI`），
`strategy` 字段注明原方向字体意图（衬线/压缩/等宽）仅作为排版原则，PPTX 输出统一微软雅黑
（latin/ea/cs 同设），保证既有静态门/投影级字号门可通过。

### 2.2 版式目录（语义槽位，无硬编码坐标）

每套风格包 `layouts` 覆盖 8 类必需语义页面：`cover / section / content / data / chart / table /
quote / summary`。每个条目固定结构：

```json
{
  "purpose": "该页型的用途与主张",
  "density": "low | medium | high",
  "slots": [
    {
      "slot": "title", "kind": "heading", "required": true,
      "max_chars": 36, "color_token": "ink", "size_token": "page_title",
      "font_token": "display"
    }
  ],
  "rules": ["适用规则与禁忌"]
}
```

- 槽位只描述语义角色（`heading/text/label/panel/number/chart/table/quote/footer`）、
  字数上限与 token 引用（`color_token`/`surface_token` 指向 palette，`size_token` 指向 type_scale，
  `font_token` 指向 body/display/mono），**禁止坐标键**（`x/y/left/top/right/bottom/width/height/
  bbox/rect/px/pos_x/pos_y` 会被校验器拒绝）；
- 各风格的版式目录体现真实结构差异（如 editorial 封面 `thesis_panel` 承载论点、swiss 封面
  `system_panel` 即系统图、technical 内容/数据/图表/结论页 `takeaway_band` 琥珀结论带；data/chart/table/quote
  分别有数字对撞/图表结论带/账本脚注/证据引用等语义槽位），不是换色换皮。

### 2.3 反 AI-slop 与许可证

- `anti_slop`：每套显式列出 `SLOP001`–`SLOP005`（标题下装饰线、无意义色条、默认字体敷衍、
  堆叠圆角空卡片、emoji 图标），全部 `severity=redline`，并校验这些都是映射 review profile 的红线；
- `style_bans`：风格级额外禁令（如禁止圆角/阴影/渐变、强调色数量限制、深底不得低对比、
  禁止表格图片化等）；
- `provenance`：`license=MIT`（校验强制）、`origin` 说明为 PPTForge 自有风格包、
  仅参考公开通用设计原则/内部 OSS-002 研究结论，不复制第三方代码/模板/品牌资产/AGPL 材料；
  `assets=none`、`fonts_policy` 说明不打包字体；`source=PPTForge AESTH-004 built-in stylepack v1`。

### 2.4 stylepacks API

```python
from pptforge.design.stylepacks import (
    list_stylepacks,          # ('editorial', 'swiss', 'technical')
    get_stylepack,            # 未知/空/路径串 -> StylePackNotFoundError
    validate_stylepack,       # 已构造对象校验
    validate_stylepack_data,  # JSON 数据校验（含低对比度/非法 token）
    resolve_stylepack,        # style_id > default_style > 自动选择
    auto_select_style,        # 确定性默认 swiss
    StylePack,
)
```

映射：`editorial → editorial`、`swiss → swiss`、`technical → technical`（AESTH-001 既有
`DesignProfile`），校验时还会核对：字号下限/标题正文比/对比度阈值不低于映射 profile 约束、
anti-slop 均属于映射 profile 红线。

## 3. 接口与 provenance 报告字段（`pptforge.design.template`）

### 3.1 公开 API

```python
from pptforge.design import (
    DesignOrigin,          # StrEnum: user_template | user_style | source_theme | preset_style
    DesignSource,          # 解析结果（schema_version=1）
    TemplateTokens,        # token 契约（schema_version=1）
    SourceMetadata,        # provenance 元数据（schema_version=1）
    SourceNotice,          # code/level/message/detail 记录
    resolve_design_source,
    design_source_to_review_profile,
    design_source_review_profile_id,
    resolve_design_source_to_review_profile,
)
```

典型用法（AESTH-005 接线前即可单独使用）：

```python
source = resolve_design_source(
    template_path="brand_template.pptx",   # 可选，最高优先级
    source_deck_path="old_deck.pptx",      # 可选，源品牌主题
    style_id="swiss",                      # 可选，显式内置风格
    default_style=None,                    # 可选，预设回退（默认自动选 swiss）
)
profile = design_source_to_review_profile(source)  # -> AESTH-001 DesignProfile
# review_deck(deck, profile=profile) 契约完全不变
```

`design_source_to_review_profile` 映射：`user_style`/`preset_style` 用风格包的
`review_profile_id`（editorial/swiss/technical）；`user_template` 与 `source_theme`（品牌模板无风格包）
使用默认 `consulting` profile（中性基线评审）；如后续需要“模板品牌 + 特定评审 rubric”，
由 AESTH-005 显式传 `profile=` 或扩展参数，不改变既有 `DeckDesignReview` / `review_deck` 契约。
旧 profile/review JSON schema、`review_deck` 签名与 `DeckDesignReview` 字段均未改动（无新增必填字段）。

### 3.2 `DesignSource.to_dict()` / `from_dict()`

确定性键顺序（无时间戳/随机量/绝对路径/用户名/密钥）：

```json
{
  "schema_version": 1,
  "origin": "user_template | user_style | source_theme | preset_style",
  "style_id": "editorial | swiss | technical | null",
  "style_version": "1.0.0 | null",
  "review_profile_id": "editorial | swiss | technical | consulting",
  "tokens": { "...": "TemplateTokens.to_dict()" },
  "metadata": { "...": "SourceMetadata.to_dict()" },
  "notices": [
    {"code": "DS002", "level": "warning", "message": "...", "detail": "..."}
  ]
}
```

`DesignSource` 另有只读便捷属性 `warnings`（warning 级 message 列表）与 `fallback_codes`
（warning 级 code 列表），便于消费方审计；序列化以 `notices` 为单一事实来源。

`TemplateTokens` 字段：`schema_version, palette, fonts, type_scale, type_ratio, grid, spacing,
radius, hairline_pt, line_rules, canvas_width_in, canvas_height_in, contrast`。
模板/源稿解析生成的 token 继承主题色/字体策略/画布，字号阶梯/网格/间距/圆角/发丝线使用
`theme.py` 派生的确定性基线（不复制模板/旧稿坐标）；`contrast.checks` 为空表示未对模板色板做
WCAG 声明（由后续评审/门禁按实际页面判定），风格包则必须带齐必需 checks 并通过校验。

`SourceMetadata` 字段：

- `schema_version, source_kind`（`user_template | source_deck | none`）
- `sha256, size_bytes, slide_count, master_count, layout_count, layout_names`
- `theme_name, theme_slots, theme_fonts, brand_detected`
- `logo: {present, count, locations[], media_sha256[]}`（仅元数据：母版/版式/页面内嵌图片的
  位置计数与内容哈希，不保存图片、坐标或路径）
- 继承语义开关：`inherited_theme_colors, inherited_fonts, inherited_master,
  inherited_layouts, inherited_logo, inherited_canvas, layout_rebuilt`
- 所有字符串在构造与 `to_dict`/`to_json` 时统一脱敏：绝对路径/用户目录/UNC 路径 →
  `<redacted-path>`；`sk-`/`ghp_`/`github_pat_`/`AKIA`/`Bearer`/`key=value` 等 →
  `<redacted-secret>`。`from_dict` 严格拒绝未知字段并重新校验。

### 3.3 Notice 代码表

| code | level | 触发 |
| --- | --- | --- |
| `DS001` | warning | 未提供模板/风格/源稿，回退内置预设（自动 `swiss` 或 `default_style`） |
| `DS002` | warning | 源稿仅 Office 默认无品牌主题，回退内置预设 |
| `DS003` | warning | 模板/源稿主题缺失或不可解析（模板保留画布/母版/版式；源稿回退预设） |
| `DS004` | warning | 模板/源稿主题字体不在微软雅黑体系，回退 `Microsoft YaHei` |
| `DS005` | info | 显式 `style_id` 覆盖源稿品牌；源稿 Logo 元数据可选保留 |
| `DS006` | info | 显式模板覆盖已提供源稿（源稿品牌未采用） |
| `DS007` | info | 显式模板覆盖已提供 `style_id`（风格包未采用） |
| `DS009` | warning | 模板无可用版式，布局将按确定性骨架重建 |
| `DS010` | info | 源稿品牌继承：保留主题色/字体策略/母版/画布/Logo 元数据，旧版式不保留，布局重建 |
| `DS011` | warning | 源稿为空（0 页），回退内置预设 |

### 3.4 与既有 AESTH-001/002 兼容

- 未改动 `models.py` / `review.py` / `critique` 契约：`review_deck(deck, profile=design_source_to_review_profile(source))`
  直接可用，`DeckDesignReview` JSON/schema 保持 `schema_version=1` 且无新必填字段；
- 未改 CLI；`pptforge review` 仍按既有 `--profile` 工作，AESTH-005 再接入 `--style/--template/--show-styles`；
- 未改 `adapters/`、`generate/`、`refine/`，无新增依赖（仅 stdlib + 既有 `python-pptx`/Pillow/PyYAML）。

## 4. 边界、许可证与后续 AESTH-005 接入

### 4.1 边界

- 仅支持 `.pptx` 普通文件输入，最大 100 MiB；加密/旧二进制/OLE 包显式 `*_encrypted` 报错；
- 源稿品牌检测基于主题 XML 的 `clrScheme`/`fontScheme`：若命中常见 Office 默认色板 + 默认字体
  组合则视为无品牌回退预设；自定义主题色/字体会被识别为品牌并继承（模板始终按用户模板处理）；
- 模板可继承母版/版式关联与主题，但**不把内容装进模板占位符**（沿用 GEN-004 边界：坐标由骨架推导）；
- 源稿品牌场景下只继承主题/字体/母版/画布/Logo 元数据，**旧版式不保留**，布局统一重建；
- 源稿为空（0 页）按回退预设处理（warning `DS011`），不抛异常；显式错误路径文件仍抛 `DesignInputError`；
- 字体不随包分发：所有 token 只允许微软雅黑体系别名；原方向字体意图仅写入 `fonts.strategy` 说明；
- Logo/资产只保留哈希/计数/位置元数据，不复制图片二进制；后续如需实际复用 Logo，由 AESTH-005
  在获得明确授权/资产路径时另行实现（本卡不做资产外带）；
- 风格包/模板 token 不是自动视觉合格证明：3 套风格包 WCAG 通过只保证 token 层对比度；实际页面
  仍必须过静态门、OOXML 预检、真实渲染视觉门与逐页人工/多模态回看（AGENTS §3.1/§3.2）。

### 4.2 许可证

- 风格包与解析器均为 PPTForge 自有 MIT 实现，无第三方源码/模板/字体文件；参考的只是公开通用设计
  原则（内部 OSS-002 报告的研究结论），不复制任何 AGPL 项目代码或资产；
- 风格包 `provenance` 强制 `license=MIT`、`assets=none`、`fonts_policy` 说明；仓库内不新增任何
  二进制资源文件（`stylepacks/` 仅 `__init__.py` + 3 个 JSON）。

### 4.3 后续 AESTH-005 接入方式

1. CLI：`pptforge generate/redesign` 增加 `--style <editorial|swiss|technical>`、
   `--template <template.pptx>`、`--show-styles`（列出 `list_stylepacks()` + 定位/token 摘要）；
2. 入口调用 `resolve_design_source(template_path=..., source_deck_path=..., style_id=..., default_style=...)`，
   将 `DesignSource` 写入交付 report 的 provenance 字段（确定性 JSON、已脱敏），非 `pass` 或 warning
   在控制台显式提示；
3. 渲染层消费 `DesignSource.tokens`（palette/type_scale/grid/spacing/radius/hairline/line_rules/canvas）
   与 `stylepack.layouts` 的语义槽位目录，结合 `engine/skeletons.py` 推导坐标——禁止把坐标写回
   风格包 JSON；`user_template` 可走模板基底/版式匹配（复用 GEN-004 能力），`source_theme` 必须
   丢弃旧版式并重建；
4. 评审层通过 `design_source_to_review_profile(source)` 得到 `DesignProfile` 传入 `review_deck`，
   保持 `DeckDesignReview` 契约；模板/源稿品牌默认映射 `consulting`，如产品决定按风格 rubric 评审
   可由 CLI 显式 `--profile` 覆盖；
5. 回归：保持 `test_design_template_priority.py` 全矩阵 + `test_design_review_core.py` 旧契约不变；
   新增渲染/生成测试必须同样实现真实渲染回看，不得只跑静态门。

## 5. 验证证据

验证环境（干净 venv `/home/10053917/civenv-aesth004`，`uv pip install -e '.[dev]'`，
`TMPDIR=/home/10053917/tmp-aesth004`）：

```bash
TMPDIR=/home/10053917/tmp-aesth004 /home/10053917/civenv-aesth004/bin/ruff check src tests
TMPDIR=/home/10053917/tmp-aesth004 /home/10053917/civenv-aesth004/bin/mypy src
TMPDIR=/home/10053917/tmp-aesth004 /home/10053917/civenv-aesth004/bin/pytest tests/test_design_template_priority.py -q
TMPDIR=/home/10053917/tmp-aesth004 /home/10053917/civenv-aesth004/bin/pytest
```

- `ruff check src tests`：All checks passed；`mypy src`：79 source files 无问题；
- `pytest tests/test_design_template_priority.py`：20 passed（无 skip/skipif）；
- `pytest`：835 passed，1 warning（既有 OOXML 重复 zip 成员测试警告；旧测试全部原样通过）；
- `pptforge doctor`：环境就绪；`pptforge verify examples/sample_spec.yaml -o ... --preview-dir ...`：
  6 页真实渲染视觉门全通过（既有生成链路未改动，回归验证）。

新增测试 20 项覆盖优先级全矩阵
（template/style/source/preset/组合）、显式模板覆盖源/风格、显式风格覆盖源品牌、源品牌继承与字体回退、
Office 默认/空/损坏主题回退、缺失/非 pptx/损坏/加密显式错误、输入只读与脱敏、3 风格包 token/WCAG/
版式目录/反 slop/许可证校验、review profile 映射与 review_deck 契约兼容、确定性与 roundtrip；
旧测试全部原样通过。
