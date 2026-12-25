# GEN-004 模板/品牌与生成后交付验证

## 1. 目标与结论

本阶段把 GEN-003 的 `plan/generate` 文档生成链路扩展为可控品牌交付：

- `pptforge generate --from <doc> --out <dir> --template <template.pptx>`：用户模板优先级最高，
  其次 PPTForge 安全默认主题；读取模板主题色、字体策略、画布尺寸；可安全继承母版/版式时
  以模板为基底出片，否则显式回退并记录，不冒充支持。
- 模板缺失/损坏/超大/非 PPTX/不安全输入统一 rc=2，原子交付不产假产物、不覆盖旧交付，
  原模板只读。
- 覆盖 `cover / section / content / summary` 四类页型；theme token 贯穿封面、内容、
  结论与原生表格/图表。
- 默认 16:9 与模板 4:3 / 16:10 / 自定义 12×7 均过静态门、OOXML 预检与真实渲染视觉门；
  断言 notes/内容/表格不丢、跨画布结构确定。
- 无模板路径的 report 结构、默认 16:9 字号决策、旧测试断言保持不变。

## 2. 接口与优先级

### 2.1 CLI / API

```bash
pptforge generate --from examples/product/source_docs/ai_ops_market_report.md \
  --out delivery/ --template template.pptx --preview
```

- `--template PPTX` 只加在 `generate` 子命令；模板必须为普通文件、`.pptx` 后缀、
  非符号链接、大小 `1..100 MiB`（`MAX_TEMPLATE_FILE_BYTES`）、画布边长 `1..100in`。
- 成功时 stdout 追加一行 `模板：<path>（<aspect>，主题=<palette_source>，版式继承=<是/否>）`；
  无模板时输出与 GEN-003 一致。
- Python API：`generate_delivery(..., template=<path>)`；返回值 `DeliveryResult.template`
  为 report 的 `template` 增量字段（无模板为 `None`）。
- 新增 `src/pptforge/generate/template.py`（`load_delivery_template`、`resolve_template_theme`、
  `render_template_deck`、`template_report_payload`），并从 `pptforge.generate` 导出。

### 2.2 `plan` 的评估结论

`plan` 不新增 `--template`，不透传模板元数据。理由：

1. `plan` 产出的是冻结大纲/证据/provenance，与视觉主题无关；模板只影响 `generate`
   的渲染基底与主题 token。
2. 透传会改变 `brief.json` / plan report schema，破坏 GEN-002/003 已有契约与确定性。
3. 模板错误在 `generate` 入口即校验失败（rc=2），不会消耗规划/证据阶段。

### 2.3 优先级

| 维度 | 第一优先级 | 回退 |
| --- | --- | --- |
| 画布尺寸 | 模板 slide width/height（EMU→in） | 默认 16:9 `13.333×7.5in` |
| 主题色板 | 模板 theme `clrScheme`（对比度通过既有安全配对） | 默认安全色板，记 `RD001` |
| 字体 | 模板 theme 字体中可被静态门接受的微软雅黑体系别名 | 默认 `Microsoft YaHei`，记 `RD001` |
| 母版/版式 | 模板基底 strip 原 slides + 按页型匹配版式 | 空白/首个版式或默认基底，记 `RD006` |

## 3. 模板安全校验与只读契约

`load_delivery_template` 在规划/渲染前依次校验：

- 缺失（`FileNotFoundError`）、符号链接、目录/设备等非普通文件、非 `.pptx` 后缀、空文件、
  超过 `MAX_TEMPLATE_FILE_BYTES`（100 MiB）。
- zip 包可读；必须含 `ppt/presentation.xml` 与 `[Content_Types].xml`；拒绝含
  `vbaProject` / `ActiveX` 活动内容、任一 `.rels` 中 `TargetMode="External"` 外部关系。
- 复用 `validate_pptx_package(..., require_slides=False)` 做包安全/关系完整性预检：
  成员数/单成员/总解压/XML 大小上限、非法 zip 成员（`../`）、重复成员、DTD/ENTITY、
  悬空关系等。`require_slides=False` 仅放宽“必须至少一页幻灯片”，零页模板合法（只贡献
  主题/母版/版式），其余 OOXML 检查不变。
- `Presentation` 可打开且画布尺寸有限、在安全范围内。

模板路径冲突：`_validate_output_location` 拒绝模板位于 `--out` / `--preview-dir` 输出树内，
拒绝 `--template` 与 `--report` 重叠、`--template` 与源文档重叠。全流程只读打开模板，
从不写入原路径；测试校验成功/失败后模板 sha256 不变。

## 4. 主题 token 映射与回退

### 4.1 调色板

复用 `refine.optimize.theme_from_profile` 的既有安全映射与对比度配对（WCAG ≥ 4.5）：

| 模板槽位 | Theme Palette token |
| --- | --- |
| `dk1` | `dark` |
| `dk2` | `panel` |
| `accent1` | `blue` |
| `accent2` | `cyan` |
| `accent3` | `amber` |
| `accent4` | `red` |
| `accent5` | `tint` |
| `accent6` | `tint_alt` |
| `lt1` | `white` |
| `lt2` | `bg` |
| （固定可读中性色） | `ink` / `mute` |

- 模板主题 XML 可解析且候选配色通过全部安全对比度配对：`palette_source="template"`。
- 对比度不足：回退默认安全色板，`palette_source="default"`，记录
  `{"code":"RD001","detail":"palette_contrast_fallback"}`。
- 主题 XML 不可解析/缺少 `clrScheme` 或 `fontScheme`：`theme.source="default"`，
  记录 `RD001`（`theme_xml_unavailable` 等），并用默认主题部件重置输出 theme XML，
  再写入解析后的默认 token，避免输出残缺主题导致 PowerPoint 修复。
- 最终 `apply_theme_xml` 把解析后的色板/字体写回全部 master 主题，模板中引用
  `schemeClr` 的版式/母版装饰也随解析后的 token 生效。

### 4.2 字体策略

静态门只接受微软雅黑体系别名（`Microsoft YaHei` / `Microsoft YaHei UI` / `微软雅黑` /
`微软雅黑 UI`），且要求 latin/ea/cs 同设。解析逻辑：

- 仅当模板 theme 可解析时读取字体槽位，按确定性顺序
  `major_ea → minor_ea → major_latin → minor_latin → major_cs → minor_cs`
  选择第一个合法别名；保留模板别名（空白规范化）作为全稿单一 `font_family`，
  `font_source="template"`。
- 模板字体均不在微软雅黑体系：回退 `Microsoft YaHei`，`font_source="default"`，
  记录 `RD001`，`detail="font_family_fallback:<请求字体列表>"`。
- 所有文本 run 与 theme XML 的 latin/ea/cs 同设；测试检查 `a:latin`/`a:ea`/`a:cs`
  typeface 集合完全一致。

## 5. 母版/版式安全继承

### 5.1 实现

- 以模板 `Presentation` 为基底，`strip_slides` 移除模板原有页面（原 slide 文本/关系不入
  交付包），保留母版、版式、主题与画布。
- 对 `cover / section / content / summary` 四类页型预解析版式：`match_layout` 按
  布局名关键词（含中文 `封面/章节/目录/内容/正文/结论/总结`）→ 占位符类型匹配；
  无匹配时选择模板中 `blank/空白` 版式，其次无占位符版式，再次首个版式，写 `RD006`。
- 渲染阶段用匹配版式 `add_slide`，渲染后移除 slide 上的占位符（布局/母版保留），
  版式与母版的装饰形状、Logo/页眉页脚等随关系继承并可见。
- 模板基底模式使用 **slide 级背景填充**（`p:bg`）写入主题 token 底色，替代全幅底矩形，
  让母版/版式装饰不被底矩形遮盖；静态门 `_slide_background_hex` 同步支持读取
  slide 级背景填充（默认 16:9 仍由既有全幅矩形判定，行为不变）。
- 渲染后统一 `apply_theme_xml` 与 `fix_chart_axis_ids`，再进入与默认路径相同的
  静态门 / OOXML 预检 / 真实渲染视觉门 / 原子提交。

### 5.2 显式边界（不冒充支持）

- 模板占位符几何不绑定语义内容：语义坐标始终由确定性骨架计算，避免任意模板占位符
  导致溢出/重叠/门禁失真；继承的是主题、画布、母版/版式关联与母版/版式装饰；
  **不是**把内容装进模板占位符。
- 模板母版/版式自带背景填充由引擎安全主题底色接管（保证对比度与视觉门）；
  母版/版式装饰形状本身按原样继承，引擎不重排/不重着色/不逐个做字体与对比度静态门；
  若与骨架内容发生视觉冲突，以真实渲染视觉门与逐页回看为准。
- 模板无可用版式、版式索引不可解析或缺少页型版式：回退 PPTForge 默认基底版式，
  `layout.inherited=false`，仍保留模板主题 token 与画布，记录 `RD006`；不宣称继承版式。
- 模板含外部关系、宏/ActiveX、非法 zip/XML/包结构、超限大小：整份模板视为不安全输入
  rc=2，不做部分继承。

## 6. 页型结构与 theme token

| 页型 | schema | 渲染 | roles | 视觉门阈值（墨迹下限 / 空白上限） | 静态/Reviewer |
| --- | --- | --- | --- | --- | --- |
| `cover` | ✓ | `_cover`（dark 底 + cyan 条 + white/cyan 字） | ✓ | 2% / 72%（深底满版另放宽留白） | 字体/对比度/notes |
| `section` | ✓ | `_section`（panel 底 + white 标题 + cyan 副题） | ✓ | 2% / 70% | 字体/对比度/notes |
| `content` | ✓ | 骨架（`table`/`stat`/`track` 等） | ✓ | 15% / 28% | 六类静态门/notes |
| `summary` | ✓ | `_summary`（dark 底 + 行式结论） | ✓ | 2% / 60% | 字体/对比度/notes |

- 规则 brief 默认仍为 `cover → content… → summary`，**不自动**从文档标题插入
  `section`：保持既有页数与内容页预算不变，避免章节页挤占内容页/超页数；
  `section` 在 Director/Replay/LLM 冻结 brief 明确给出 `page_role=section` 时全链路支持、
  可测试（brief schema、build、Renderer、Reviewer、report `quality.visual.roles`、
  `limits_for("section")`、模板版式匹配、notes）。
- 模板模式下封面/内容/结论背景、标题/强调条/指标/表格/图表系列均取解析后的 Theme
  token；测试校验封面/内容/结论 slide 背景色与模板 token 一致、内容页形状色不含默认
  色板蓝、table/chart 保持原生可编辑对象（无 `ppt/media` 图片化）。
- 生成后验证顺序不变：Reviewer → 静态门 → OOXML 预检 → 真实渲染（soffice→pdftoppm）
  → 视觉门 → 写 report → 原子提交；任一失败 rc=2，不覆盖已有交付、不留残留。
  模板与默认路径共用全部门禁，仅 report 增加 `template` 字段。

## 7. 多画布缩放与容量

- 画布映射：`sx = width/13.333`、`sy = height/7.5`，骨架坐标按 `sx/sy` 映射，
  字号按 `min(sx, sy)` 缩放并保底 `min_font_pt=13`。
- 16:9 默认输出保持原字号决策（`_text_fit_sizes` 对基准 16:9 直接返回原字号，
  不触发任何收缩）；非基准/缩放画布才启用容量兜底：按静态门同一估算口径检查
  文本框实际容量，低于 13pt 前逐级收缩字号，保证静态门文本溢出判定可通过。
- 缩小高度（`sy < 1`，如自定义 12×7）时，`stat` 描述框使用剩余安全垂直空间、
  `track` 描述框按比例保高并同步上移名称/描述（保持量化值框位置与间距），
  避免 13pt 保底后多折一行压到相邻元素/结论带。
- 验证结果：4:3（10×7.5）、16:10（13.333×8.333）、自定义 12×7（12×7）对
  `ai_ops_market_report.md` / `quarterly_review_2026Q3.docx` /
  `manufacturing_upgrade_brief.txt` 以及（环境存在 `pdftotext` 时）
  `data_governance_policy_note.pdf` 均通过静态门与视觉门（真实/模拟渲染分支）；
  跨画布页数、页型顺序、版式名、文本、notes、表格内容一致，字号/骨架容量不越界、不重叠。
  无 `pdftotext` 的环境按显式 rc=2 错误契约验证，不静默跳过或伪装成功。
- 边界：极端小画布/非横向比例在 13pt 投影下限下可能无法通过静态门，此时按契约
  rc=2 显式阻断而非降字号/静默溢出；未承诺任意自定义尺寸均能出片。

## 8. 交付 report 增量字段（向后兼容）

无 `--template` 时 report 不含 `template` 键，字段与 GEN-003 完全一致，
`schema_version` 仍为 `1`。模板路径新增：

```json
"template": {
  "path": "<CLI 传入路径>",
  "sha256": "<模板 sha256>",
  "origin": "template",
  "canvas": {"width_in": 10.0, "height_in": 7.5, "aspect": "4:3"},
  "theme": {
    "source": "template|default",
    "palette_source": "template|default",
    "font_source": "template|default",
    "font_family": "Microsoft YaHei",
    "palette": {"dark": "...", "panel": "...", "blue": "...", "cyan": "...",
                 "bg": "...", "white": "...", "ink": "...", "mute": "...",
                 "red": "...", "amber": "...", "tint": "...", "tint_alt": "..."},
    "fallbacks": [{"code": "RD001", "message": "...", "detail": "..."}]
  },
  "layout": {
    "inherited": true,
    "master_count": 1,
    "layout_count": 11,
    "roles": {
      "cover": {"layout": "品牌封面", "matched_by": "role", "reason": "...", "fallback_code": null},
      "section": {"layout": "Section Header", "matched_by": "role", "reason": "...", "fallback_code": null},
      "content": {"layout": "Title and Content", "matched_by": "role", "reason": "...", "fallback_code": null},
      "summary": {"layout": "Title and Content", "matched_by": "role", "reason": "...", "fallback_code": null}
    },
    "fallbacks": [{"code": "RD006", "message": "...", "detail": "..."}]
  },
  "fallbacks": [{"code": "RD001|RD006", "message": "...", "detail": "..."}]
}
```

`canvas.aspect` 识别 `16:9` / `16:10` / `4:3` / `custom`（refine `_aspect` 同步支持 16:10）。
`layout.roles` 固定列出四类页型；`fallbacks` 顶层聚合主题/版式回退，供消费方显式审计。

## 9. 测试与验证证据

### 9.1 新增测试

`tests/test_gen004_template_delivery.py`（15 项，无 `skip/skipif`）：

1. `generate --help` 含 `--template`；`plan` 保持 style-free 无该参数。
2. 模板元数据/theme token/版式继承（封面重命名+版式装饰标记）/旧 slide 剥离/模板只读/
   表格原生/notes/确定性字节一致。
3. 非微软雅黑字体回退 + latin/ea/cs 同设 + RD001 + 静态门。
4. 低对比度配色回退默认色板 + `palette_contrast_fallback` + 可读输出。
5. 不可解析主题重置为有效默认主题 + `theme_xml_unavailable` + 保留画布/版式。
6. 版式无匹配→空白/首个版式 RD006；无版式→默认基底 `layout.inherited=false` 边界。
7. 错误路径：缺失/目录/符号链接/非 PPTX/损坏/非演示包/外部关系/非法 zip 成员/
   宏/DTD/超大（monkeypatch 上限）；rc=2、无假产物、旧交付不变、模板 sha 不变。
8. 模板位于输出树 / 与 `--report` 重叠：rc=2、模板只读。
9. 模板路径渲染失败：rc=2、不覆盖旧交付、无残留。
10. 模板路径视觉门失败（空白 PNG）：rc=2、不覆盖旧交付。
11. 多画布 4:3/16:10/自定义 12×7：画布/token/页型/版式/文本/notes/表格一致、
    静态/OOXML/视觉门通过；md/txt/docx 始终验证自定义 12×7 容量/notes/门禁；
    PDF 走 `HAS_PDFTOTEXT` 环境分支：有 `pdftotext` 时追加完整生成与门禁验证，
    无 `pdftotext` 时断言 rc=2、错误信息明确指出缺少 `pdftotext`/`poppler-utils`、
    不产出交付目录/假产物（非 skip）。
12. `section` Replay 全链路：brief/报告/模板版式（Section Header）/panel 底色/notes/
    Reviewer/静态/视觉门/`limits_for` 一致。
13. 模板主题下 table/chart 原生可编辑（含图表系列/分类值）。
14. 无模板默认 report 兼容（无 `template` 键、默认 16:9）。
15. 真实渲染双分支：有 soffice/pdftoppm 时 4:3 与 16:9 模板真实出片 + 预览 PNG +
    视觉门全过；无工具时 rc=2、渲染不可用错误（缺少 soffice 或 pdftoppm）、无产物。
    分支用 `if HAS_RENDER_TOOLS` 断言，不 skip。

### 9.2 干净 venv 验证

```bash
uv venv /home/10053917/civenv-gen004
VIRTUAL_ENV=/home/10053917/civenv-gen004 uv pip install -e '.[dev]'
/home/10053917/civenv-gen004/bin/pptforge doctor   # 环境就绪
/home/10053917/civenv-gen004/bin/python -m ruff check src tests  # All checks passed
/home/10053917/civenv-gen004/bin/python -m mypy src              # 52 files, no issues
TMPDIR=/home/10053917/tmp-gen004 /home/10053917/civenv-gen004/bin/python -m pytest
# 609 passed, 1 warning（其中 GEN-004 15 passed；旧测试全部原样通过）

# 模拟无 pdftotext / 无 soffice 环境分支（PATH 清空，绝对路径解释器）：
PATH=/nonexistent /home/10053917/civenv-gen004/bin/python -m pytest \
  tests/test_gen004_template_delivery.py -o addopts= -q
# 15 passed（PDF 分支断言 rc=2 + 缺少 pdftotext 提示 + 无产物；
#           真实渲染分支断言 rc=2 + 渲染不可用错误 + 无产物）
```

CI 兼容说明：quality job 未安装 `poppler-utils`（无 `pdftotext`）与 LibreOffice，
render-preview job 有 `soffice/pdftoppm` 但 tests 仍在 quality 跑。因此新增测试所有
外部工具依赖均为环境分支断言：md/txt/docx 路径不依赖任何外部 binary 始终完整验证；
PDF 与真实渲染在工具缺失时验证显式 rc=2 错误契约与无假产物，绝不 `skip/skipif`。

另执行 AGENTS 要求的 `pptforge build examples/sample_spec.yaml` → soffice→pdftoppm →
`check-visual` 与逐页多模态回看：6 页全部通过，内容页 P3 墨迹 30.5% / 最大空白 17.1%、
P5 墨迹 29.8% / 最大空白 18.1%，封面/分隔/结论页按分档阈值通过，无溢出/重叠。

真实渲染稳定性说明：并行/共享环境下 LibreOffice 默认复用统一用户配置且可能试探
`DISPLAY`，并发转换会出现 `BadWindow` 或“无输出”。`engine/preview.py` 现为每次转换创建
独立临时 `UserInstallation` 并强制无头 `svp` 后端、移除 `DISPLAY/WAYLAND_DISPLAY`；
4 路并发转换验证全部成功，消除真实渲染分支假红（PDF/PNG 结果不变）。

### 9.3 真实本地渲染证据（LibreOffice 7.3.3.2）

环境：`LibreOffice 7.3.3.2 d1d0ea68f081ee2800a922cac8f79445e4603348`、110 dpi、
`TMPDIR=/home/10053917/tmp-gen004`、素材 `examples/product/source_docs/ai_ops_market_report.md`
（6 页：cover / content×4（stat,stat,table,stat）/ summary）。
合成模板：安全色板 `dk1=0E1B2C dk2=19324F accent1=7C3AED accent2=06B6D4 accent3=D97706
accent4=B91C1C accent5=E7E2F8 accent6=DFF2F1 lt2=F5F7FA lt1=FFFFFF`；封面版式重命名
`品牌封面`；`Title and Content` 版式插入 `TemplateBrandMark` 装饰条；无旧 slide 内容。

| 画布模板 | 字体 | 模板 sha256（前 12） | PNG 尺寸 | 渲染/静态/OOXML/视觉门 |
| --- | --- | --- | --- | --- |
| 4:3 `10×7.5in` | `微软雅黑` | `0e01857877ea` | 1100×825 | 全 passed |
| 16:9 `13.333×7.5in` | `Microsoft YaHei UI` | `75a56d6c06e0` | 1467×825 | 全 passed |
| 16:10 `13.333×8.333in`（补充） | `Microsoft YaHei` | `3a74f3671e05` | 1467×917 | 全 passed |
| 自定义 `12×7in`（补充） | `Microsoft YaHei` | `b4338f6549ec` | 1320×770 | 全 passed |

视觉门逐页指标（`ink_ratio / max_empty_ratio`）：

| 页 | 角色 | 4:3 | 16:9 | 16:10 | 12×7 |
| --- | --- | --- | --- | --- | --- |
| 1 | cover | 0.0483 / 0.5308 | 0.0574 / 0.5002 | 0.0542 / 0.5104 | 0.0585 / 0.5002 |
| 2 | content (stat) | 0.2817 / 0.2533 | 0.2938 / 0.2476 | 0.2840 / 0.2556 | 0.2923 / 0.2454 |
| 3 | content (stat) | 0.3129 / 0.2533 | 0.3181 / 0.2476 | 0.3062 / 0.2556 | 0.3260 / 0.2454 |
| 4 | content (table) | 0.5090 / 0.1329 | 0.5117 / 0.1344 | 0.4713 / 0.1344 | 0.5131 / 0.1329 |
| 5 | content (stat) | 0.2935 / 0.2422 | 0.3014 / 0.2347 | 0.2920 / 0.2422 | 0.3047 / 0.2347 |
| 6 | summary | 0.0972 / 0.2397 | 0.1160 / 0.2397 | 0.1059 / 0.2397 | 0.1108 / 0.2397 |

（内容页阈值 墨迹≥0.15、空白≤0.28；封面/结论按分档阈值；全部 `issues=[]`。）

逐页回看结论（4:3 与 16:9 合成模板渲染 PNG 全页肉眼检查）：

- P1 封面：深底 `0E1B2C` + 白色标题 + `06B6D4` 强调条，留白为封面设计意图；
  使用模板重命名版式 `品牌封面`，未出现 `TemplateBrandMark`（仅内容版式带标记），
  证明按页型选择模板版式而非全局硬套。
- P2/P3/P5 内容（stat）：强调色/指标/分隔线使用模板 `accent1=7C3AED`；P2/P3/P5 的
  各列指标名与描述完整，4:3 下长描述折 4–5 行仍位于结论带上方，无叠字、无越界；
  顶部左侧可见模板版式装饰条 `TemplateBrandMark`，版式继承可见而非只换色。
- P4 内容（table）：表头深色、隔行浅紫 tint 与模板 token 一致；4 行数据单元格完整，
  表格底边与结论带无重叠；原生表格可编辑（非图片）；模板装饰条可见。
- P6 结论（summary）：深底、青色条、4 条结论行与截断省略号布局正常，无溢出/重叠；
  底部留白符合结论页设计阈值。
- 16:9/16:10/12×7 同页型结构与文本一致，仅画布比例/缩放后的换行与字号分档变化；
  12×7（`sy<1`）经描述框容量适配后 P2/P3/P5 长描述完整且静态门通过。
- 补充 `section` Replay 真实渲染（4:3 模板，5 页）：视觉门 roles
  `cover/content/section/content/summary`；section 页 `ink=0.0308 / empty=0.4556`
  （深底满版，阈值 2%/70% 分档），`panel=19324F` 底色、模板 `Section Header` 版式，
  标题/副题/notes 正常，无空页假红。

### 9.4 LibreOffice 与 Microsoft PowerPoint 差异

- 本地真实渲染链路为 LibreOffice 7.3.3.2 → PDF → pdftoppm PNG；它用于硬门与回看，
  不等同于 Microsoft PowerPoint 的实际排版。字体度量/字距、表格自动行高、
  母版/版式占位符提示与主题字体替换行为在 PowerPoint 中可能略有差异。
- 模板母版/版式装饰形状在 PowerPoint 编辑视图可能显示占位符提示（slide 自身占位符已
  移除，布局占位符保留为版式定义）；放映/导出以最终视觉为准。
- 输出已做 OOXML 包结构预检、图表轴 ID 修复、theme XML 规范化与 zip 归一化；
  本地未运行 Open XML SDK schema 校验（沿用仓库既有 CI 边界），最终交付仍建议在
  PowerPoint 打开做一次人工确认。
- 本地环境 `Microsoft YaHei` 字体可用；若在无该字体的机器打开，PowerPoint 会按系统
  字体回退，以模板允许的微软雅黑别名在 XML 中保留为准。

## 10. 改动清单

- `src/pptforge/generate/template.py`（新增）：模板严格校验、主题 token 解析/回退、
  版式匹配与模板基底渲染、report 增量载荷。
- `src/pptforge/generate/delivery.py`：`template` 参数、路径只读冲突校验、模板渲染接线、
  report `template` 字段、`DeliveryResult.template`。
- `src/pptforge/generate/__init__.py`：导出模板 API。
- `src/pptforge/cli.py`：`generate --template` 参数与成功输出版本行。
- `src/pptforge/engine/renderer.py`：模板基底 slide 级背景填充模式；非基准画布文本容量兜底
  （基准 16:9 保持原行为）。
- `src/pptforge/engine/skeletons.py`：`sy<1` 小高度画布下 stat/track 文本框容量适配
  （默认 16:9 输出不变）。
- `src/pptforge/engine/preview.py`：LibreOffice 转换使用独立临时 `UserInstallation` 与
  无头 `svp` 环境，消除共享环境并发渲染的 `BadWindow`/无输出假红。
- `src/pptforge/gates/ooxml.py`：`validate_pptx_package(require_slides=False)` 可选参数
  （零页模板预检，默认行为不变）。
- `src/pptforge/gates/checks.py`：静态门背景读取兼容 slide 级背景填充。
- `src/pptforge/refine/template.py`：版式角色关键词补充中文别名、`_aspect` 支持 `16:10`。
- `tests/test_gen004_template_delivery.py`（新增）、`README.md`（最小 `--template` 用法）、
  本设计文档。

## 11. 边界与遗留

- `plan` 不消费/不透传模板，模板仅在 `generate` 生效（理由见 2.2）。
- 版式继承不绑定模板占位符几何，不把模板母版/版式静态文本纳入静态门字体/对比度判定；
  模板背景填充由安全主题底色接管；详见 5.2。
- 不自动生成 `section` 页（保持规则 brief 默认页数/行为）；Replay/LLM brief 显式给出
  `section` 时全链路支持。
- 文档规则规划仍不产出 `chart` 页（GEN-003 边界）；模板主题下原生 table/chart
  可编辑性由 Renderer 级测试覆盖，待后续 GEN 阶段接入文档图表规划。
- 极端小画布/非横向尺寸可能因 13pt 投影下限无法通过静态门而显式 rc=2；未承诺任意尺寸。
- 真实渲染证据基于 LibreOffice 7.3.3.2，不等同 PowerPoint；最终交付保留人工视觉确认位。
- 证据 PNG/临时模板位于 `/home/10053917/tmp-gen004/evidence`（本地产物，不提交仓库），
  验证完成后清理自有临时目录。
