# 原生适配器底座：SlideForge Native Adapter（AESTH-003）

- 日期：2026-12-26
- 分支：`agent/aesth003-native-adapter-20261226-0010`
- 基线：`origin/main` `9919e88`（OSS-003 Spike 报告与接口草案之后）
- RIPER-5 阶段：**R4 Execute**（实现 + 本地验证；PR #157 已同步 `origin/main` `d60b0ab`，含 merge commit `839da9e`，并修复初次评审 findings #1–#8 与 APPROVE 非阻断 findings (a)(b)(c)）
- 范围：只新增 `src/pptforge/adapters/**`、`tests/test_adapters_native.py`、`docs/design/native-adapter.md`；不改 CLI / 现有管线 / 依赖声明 / C0 路径 / `examples/**`；不复制 AGPL 或品牌资产。
- 证据口径：本地 Linux + LibreOffice + Pillow 合成素材；未在 Microsoft PowerPoint 桌面端复验。

## 1. 目标与结论

本卡落地 OSS-003 推荐 P0 的 **SlideForge 原生 OOXML 构造底座**：

- 受控 vendor SlideForge（MIT，commit `ba6f64ab293ec60b4e069e684168a4e3c804ec63`）的
  `scripts/pptx_kit.py`（仅此一个源码文件），保留 MIT LICENSE 与 NOTICE。
- 定义与 OSS-003 草案一致的 `Adapter` / `AdapterInput` / `AdapterOutput` /
  `EditableMap` / `AdapterReport`，以及本地产物输入 `NativeDeckBlueprint`。
- 实现 `SlideForgeNativeAdapter`：本地蓝图 → 原生可编辑 `.pptx`，同时产出
  `editable_map.json` 与 `report.json`；后台零网络、零 LLM、零外部图像 API。
- 输出在 staging 内构建并跑 PPTForge 静态门 + OOXML 预检 + 适配器语义检查，
  通过后才原子提交到输出目录；已有目录不覆盖，失败不留假产物。
- 本轮不接 HTML/SVG 解析，不读取 PPTX 模板/母版；这些由后续任务把输入转换为
  `NativeDeckBlueprint` 后复用本适配器。

## 2. 架构与数据流

```
NativeDeckBlueprint (JSON / dataclass / dict / .json 文件)
        │  validate()：几何 / 颜色 / 字号 / 表结构 / 图表声明 / source_ref 唯一性
        ▼
SlideForgeNativeAdapter.build(...)  |  build_from_blueprint(...)  |  convert(AdapterInput)
        │
        ├─ 图片预检：本地路径解析（base_dir）+ 文件存在 + Pillow verify
        ├─ staging 目录（输出父目录下 .<name>.stage-*）
        │     ├─ vendored pptx_kit 原生构造：背景/形状/线/图片/表格/文本/标题/备注
        │     ├─ 删除所有形状 <p:style>；写入 theme XML；固定 core properties
        │     ├─ zip 成员时间戳归一（1980-01-01）→ 字节确定性
        │     ├─ 分析指标 + editable_map 记录（unsupported 记录 skipped）
        │     ├─ run_gates + validate_pptx_package + 语义检查（字体/样式/外部关系）
        │     └─ 写 editable_map.json / report.json（仅门禁全绿后）
        └─ os.rename(stage, output_dir) 原子提交；失败清理 stage 与新建空父目录
        ▼
AdapterOutput(pptx_path, editable_map_path, editable_map[], assets[], report, success=True)
```

关键文件：

| 文件 | 职责 |
| --- | --- |
| `src/pptforge/adapters/contract.py` | OSS-003 草案契约（StrEnum / dataclass，`to_dict()` 可 JSON 序列化）+ 扩展字段 |
| `src/pptforge/adapters/blueprint.py` | `NativeDeckBlueprint` / `NativePageBlueprint` 与元素模型、校验、JSON roundtrip |
| `src/pptforge/adapters/slideforge_native.py` | 适配器实现、原子构建、指标/门禁/报告、`build_from_blueprint` |
| `src/pptforge/adapters/errors.py` | 显式错误类型（输入错误继承 `ValueError`，质量门阻断继承 `RuntimeError`） |
| `src/pptforge/adapters/_vendor/slideforge/` | vendored `pptx_kit.py` + `LICENSE` + `NOTICE`（来源 commit 与改动说明） |
| `tests/test_adapters_native.py` | 49 个回归用例（无 skip；含真实渲染视觉门的环境分支与评审 findings 回归） |

## 3. 适配器契约

与 `OSS-003 adapters/poc/adapter_contract_draft.py` 对齐，并保持 JSON 可序列化
（`dataclasses` + `to_dict()`，不依赖任何尚未合并的 `design/**` 模块）：

- **`Adapter` Protocol**：`capabilities`、`licenses`、`dependencies`、
  `preflight()`、`convert(request)`、`cleanup(request, output)`。
- **`DesignInputKind`**：保留草案 6 种输入，新增 `native_blueprint = "native_blueprint"`
  作为本轮本地产物输入；`AdapterInput` 新增可选 `blueprint` 与 `output_dir` 字段。
- **`AdapterInput`**：`kind`、`work_dir`、`content_ir`、`html`、`svg`、`template_pptx`、
  `components`、`raster_page`、`options`、`allow_network`、`allow_external_llm`、
  `allow_external_image_api`、`blueprint`、`output_dir`。
- **`EditableMap` / `EditableElement`**：`slide_index`（从 1 开始）+
  `source_ref` / `kind` / `shape_name` / `shape_type` / `native_editable` /
  `bbox_in=(x, y, w, h)`（英寸）/ `text_chars` / `note`；`native_ratio` 为元素级
  原生可编辑比例（含 skipped 非原生项）。
- **`AdapterOutput`**：`pptx_path`、`editable_map_path`、`editable_map[]`、
  `assets[]`、`report`、`success`、`report_path`。
- **`AssetRecord`**：本地图片的解析路径、sha256、`origin="local"`、`license="UNKNOWN"`。
- **`AdapterReport`**：在草案字段（`adapter`、`adapter_version`、`engine_license`、
  `elapsed_s`、`native_object_ratio`、`editable_text_chars`、`picture_count`、
  `media_count`、`gate_results`、`fallback_used`、`warnings`、`error`）之上增加：
  `engine`、`engine_version`、`engine_source_commit`、`slide_count`、
  `native_object_count`、`total_object_count`、`editable_text_ratio`、
  `text_shape_count`、`table_count`、`picture_area_ratio`、`notes_page_count`、
  `notes_chars`、`theme_style_refs`、`external_relationships`、`font_family`、
  `font_runs`、`fonts_missing_ea_cs`、`fonts_compliant`、`min_font_pt`、
  `media_sha256s[]`、`skipped[]`、`output_path`、`output_sha256`、
  `editable_map_path`、`report_path`。
- **`GatePolicy`**：保留草案 12 个策略字段与默认阈值；`build()` 默认执行
  `DEFAULT_POLICY`，支持 `policy=GatePolicy(...)`/dict 或 `options["policy"]`，
  并把逐项结果写入 `report.gate_results["policy"]`（详见第 6 节）。
- **`SlideForgeNativeAdapter.capabilities`**：
  `name="slideforge_native"`、`accepts=(NATIVE_BLUEPRINT,)`、`offline=True`、
  `requires_network_by_default=False`、`requires_node/browser/soffice/docker=False`、
  `native_editability=NativeEditability.NATIVE`、
  `supported_elements=(background,title,subtitle,text,shape,line,image,table,notes)`、
  `unsupported_elements=("chart",)`。`convert()` 还兼容 `kind=CONTENT_IR` 且
  `blueprint`/`content_ir` 携带 `NativeDeckBlueprint` 或等价 dict 的调用方式。

## 4. NativeDeckBlueprint（本地语义/几何蓝图）

`NativeDeckBlueprint`：`title`、`pages[]`、`author`、`width_in`、`height_in`、
`units ∈ {"normalized", "inches"}`。`units="normalized"`（默认）时坐标为 0–1
画布比例；`units="inches"` 时为英寸。两种单位都严格校验落在画布内、宽高有限且
`w/h > 0`。

`NativePageBlueprint` 字段：

| 字段 | 说明 |
| --- | --- |
| `title` / `subtitle` | 可选标题/副标题；默认框由归一化比例（0.05/0.04/0.90/0.15 与 0.05/0.20/0.90/0.08）映射到当前画布，可显式 `title_box` / `subtitle_box` 覆盖 |
| `role` | `cover/section/content/summary`（复用 `models.ROLES`） |
| `background` | `#RRGGBB` 背景色，默认取 `theme.py` 的 `bg` |
| `title_color/subtitle_color/title_size_pt/subtitle_size_pt` | 默认取 `theme.py` 的 `dark/mute/page_title/body` |
| `shapes[]` | `kind ∈ {rect, rounded_rect, pill, circle}`；支持填充色、`fill_alpha`、线性渐变 `gradient[]` + `gradient_angle_deg`、线色/线宽/虚线、圆角 `radius`、`shadow`、形状内文本 |
| `lines[]` | 起止点 `(x1,y1,x2,y2)`、颜色、线宽、虚线；禁止零长度/越界 |
| `images[]` | 本地 `path`（必须是 `base_dir` 内相对路径；拒绝绝对路径、越界 `..`、指向 `base_dir` 外的 symlink，规范化后允许内部子目录/`..`）、`rect`、`fit ∈ {contain, stretch, cover}`、`alt`；缺失/损坏图片显式报错且错误信息不泄露越界绝对路径 |
| `tables[]` | `rect`、`headers[]`、`rows[][]`、`col_ratios`、`header_fill`、`stripe_fill`、字号；列数一致性校验 |
| `text_blocks[]` | `text`（支持 `\n` 多段）、`rect`、字号/颜色/粗体/对齐/垂直对齐/行距；字号下限 13pt（`theme.layout.min_font_pt`） |
| `charts[]` | 仅声明/校验（`column/bar/line/pie`）；本轮不做原生渲染，显式 `skipped` + warning + editable map 记录 |
| `notes` | speaker notes 文本；写入对应 notes slide（run 同样设置微软雅黑） |
| `source_ref`（各元素可选） | 未提供时用确定性默认值：`p{n}.background`、`p{n}.title`、`p{n}.subtitle`、`p{n}.shape[i]`、`p{n}.line[i]`、`p{n}.image[i]`、`p{n}.table[i]`、`p{n}.text[i]`、`p{n}.chart[i]`；同页重复显式/默认 ref 会被校验拒绝 |

所有模型提供 `to_dict()` / `from_dict()`；`NativeDeckBlueprint` 另有
`to_json()` / `from_json()` / `save()` / `load()`。`from_dict` 严格拒绝未知字段、
未知形状/图表类型、非对象输入；解析后默认执行 `validate()` 并以
`BlueprintValidationError`（`ValueError`）抛出全部问题。直接构造 dataclass 时，
适配器入口也会再次调用 `validate()`。

校验覆盖：空 Deck/空页、标题空白、画布尺寸安全范围（1–100in）、未知单位、
颜色格式、坐标有限性/正宽高/越界、零长度线段、字号 <13pt 或 >200pt、
表格列数/行数/`col_ratios` 一致性、图表分类/系列/饼图约束、
`fill_alpha` 依赖 `fill` 且与 `gradient` 互斥、渐变至少 2 个单调色标、
`source_ref` 唯一性、未知字段/未知元素/错误类型。

## 5. 输出与能力矩阵

输出目录固定三文件（原子创建，输出目录必须不存在）：

- `deck.pptx`：原生可编辑演示文稿；
- `editable_map.json`：`{"schema_version":1,"adapter":"slideforge_native","slides":[EditableMap.to_dict()...]}`；
- `report.json`：`AdapterReport.to_dict()`（含 `output_sha256`）。

支持项（全部来自 vendored `pptx_kit` + python-pptx 现有依赖，无新依赖）：

| 蓝图元素 | 生成方式 | 原生可编辑（editable_map `native_editable`） |
| --- | --- | --- |
| 页面背景 | `pptx_kit.add_box` 全幅原生形状 | 是 |
| 色块/圆角/胶囊/圆形 | `add_box` / `add_circle_badge`；实色、透明度、`set_linear_gradient`、线/虚线、可选阴影 | 是 |
| 线条 | `add_line_seg` | 是 |
| 标题/副标题/文本块 | `add_text`；逐 run 设置 `Microsoft YaHei` latin/ea/cs；多段换行 | 是 |
| 形状内文本 | autoshape 文本框架；逐 run `set_run_font` | 是 |
| 图片（本地路径） | contain/stretch 用 `add_picture_fit`；cover 用 `prepare_slot_image` 后按声明 bbox 精确放置：无需裁剪/mask 时保留源图字节与格式，JPEG 裁剪仍存 JPEG（透明 PNG/alpha/mask 才用 PNG）；写 `descr` alt；`assets[].sha256` 与 `report.media_sha256s` 记录实际嵌入媒体字节 sha256 | 否（PICTURE 计入非原生对象） |
| 表格 | `add_table_matrix`；移除主题表格样式/网格线，表头/斑马纹可配置；`a:tcPr` 边框按 `lnL/lnR/lnT/lnB` 插入在 `solidFill/cell3D/headers/extLst` 之前（OOXML schema 顺序） | 是（TABLE） |
| speaker notes | `notes_slide.notes_text_frame`；字体同样设置微软雅黑 | 备注不占图面 |
| 图表 | `pptx_kit` 无原生图表构造器 | **skipped**：`report.skipped[]` + `report.warnings[]` + editable map `kind="chart"`、`shape_type="skipped"`、`native_editable=False`，不静默丢弃 |

不支持/本轮不处理：HTML/SVG/IR 直接解析（需先转 `NativeDeckBlueprint`）；
PPTX 模板/母版/版式继承（可由后续任务提取主题后作为蓝图输入）；图表/视频/音频/
SmartArt/动画；外部 URL 图片或任何网络/LLM/图像 API（遇到本地缺失图片直接报错，
不会访问网络；图片路径限制在 `base_dir` 内，拒绝绝对路径/越界/外指 symlink）。

图片几何严格受 bbox 约束：cover 在适配器内按目标比例裁剪后铺满声明矩形（不调用
`add_image_slot` 的 0.3in 最小高度兜底）；vendored `add_image_slot` 也已改为
`img_h = h - cap_h`，小高度不再溢出声明 bbox，caption 空间不足时显式 `ValueError`。

## 6. 质量保障、确定性与错误语义

- **字体**：所有可见文本 run（标题、文本块、形状文本、表格单元格）与 notes run 均写
  `Microsoft YaHei` 的 `a:latin` / `a:ea` / `a:cs`；报告统计 `font_runs` 与
  `fonts_missing_ea_cs`。
- **阴影铁律**：每个 slide 的全部形状在保存前删除 `<p:style>`；报告与语义门断言
  `theme_style_refs == 0`；`pptx_kit` 自身 `clear_shadow` 继续写空 `<a:effectLst/>`。
- **确定性**：坐标映射、默认 `source_ref`、元素/形状顺序完全由蓝图决定；
  core properties 固定为 2000-01-01，保存后把 zip 成员时间戳统一为 1980-01-01；
  同一蓝图重复构建得到字节一致的 `deck.pptx` 与 `editable_map.json`（`report.json`
  的 `output_path`/`elapsed_s` 随运行环境不同）。
- **主题**：通过现有 `engine.theme_xml.apply_theme_xml` 写入 PPTForge 主题；
  视觉常量（字体、色板、字号默认值）取自 `pptforge/theme.py`。
- **门禁**：在 staging 内重新打开产物运行 `run_gates`（字体/字号/越界/对比度/
  溢出/重叠）与 `validate_pptx_package`（包结构/关系/OOXML 安全），外加适配器
  语义检查（字体三标签、`<p:style>` 清零、外部关系为 0）。任一失败抛出
  `AdapterQualityError`（携带 `issues`）并清理 staging，不产生输出。
- **GatePolicy 实际执行**：`build()`/`build_from_blueprint()` 默认评估
  `DEFAULT_POLICY`，也接受 `policy=GatePolicy(...)`、`policy={...}` 或
  `options["policy"]`（`GatePolicy.from_dict` 严格校验字段）。全部策略项都会写入
  `report.gate_results["policy"]`：`min_native_object_ratio`、
  `require_all_text_editable`、`require_notes`（逐页非空备注）、
  `require_font_family`、`require_ea_font`、`min_font_pt`、
  `forbid_svg_only_blip`、`forbid_external_relationships`、
  `max_picture_area_ratio`、`run_pptforge_static_gate`、
  `run_pptforge_ooxml_gate`，以及 `run_pptforge_visual_gate`（离线进程内适配器
  不调用 soffice，显式记为 `delegated_to_caller`）。所有硬门（static/OOXML/
  语义）始终执行且不可被策略关闭。
- **策略失败语义**：策略任一 `ok=False` 时，返回 `AdapterOutput(success=False,
  report=report, assets=assets, editable_map=..., pptx_path=None,
  editable_map_path=None, report_path=None)`；`report.error` 以 `policy_failed：`
  开头、`report.gate_results["policy"]` 保留完整检查结果、`warnings` 追加策略门
  条目；**不写文件、不发布输出目录、清理 staging**（原子写一致，不产生假产物）。
  静态/OOXML/语义硬门失败仍抛 `AdapterQualityError` 并不留产物。
- **视觉门/预览**：适配器不依赖 soffice（`requires_soffice=False`）；
  `run_pptforge_visual_gate` 在策略中记录为委派给调用方；调用方或测试用现有
  `engine.preview.preview_pptx` + `gates.visual.run_visual_gates` 做渲染回看。

错误语义（调用方自行决定 rc，例如统一映射为非零退出码）：

| 场景 | 异常 | 类型 |
| --- | --- | --- |
| 非法 blueprint / 未知字段 / 未知形状/图表类型 / 重复 source_ref / 几何或字号非法 | `BlueprintValidationError`（含全部校验问题） | `ValueError` 子类 |
| 蓝图文件缺失 / 图片缺失 / 图片损坏 | `BlueprintValidationError` | `ValueError` 子类 |
| `convert()` 输入类型不支持或缺少 blueprint | `AdapterInputError` | `ValueError` 子类 |
| 输出目录已存在（文件/目录/符号链接）或非法输出名 | `AdapterOutputError` | `ValueError` 子类 |
| 构建产物未过 static/OOXML/语义门 | `AdapterQualityError`（`issues` 列表） | `RuntimeError` 子类 |

原子性：输出目录必须不存在；在输出父目录创建 `.{name}.stage-*` staging，成功写完
三文件后通过 **`renameat2(RENAME_NOREPLACE)`（Linux）** 原子发布；若内核/libc 不支持
则退回 `mkdir` 原子占位 + 逐文件 `os.replace` + 失败回滚的兼容实现，两种情况都不会
覆盖竞态中新建的空目录/文件/符号链接（发布前也有存在性检查，但最终以原子 no-replace
为准）。任何一步异常都会删除 staging，若本次新建了缺失父目录且其为空也一并移除。
已存在的输出文件/目录（含空目录、symlink）一律拒绝，不会覆盖或留下假产物。

`convert()` 输出目录规则：优先 `AdapterInput.output_dir`，其次
`options["output_dir"]`；否则若 `work_dir` 已存在则用 `work_dir/slideforge_native`
（避免覆盖工作目录已有内容），若不存在则直接用 `work_dir`。相对图片路径按
`options["base_dir"]`（缺省为 `work_dir`；`build_from_blueprint` 缺省为蓝图文件
所在目录或输出目录父目录）解析。

## 7. 指标口径

- `native_object_ratio = native_object_count / total_object_count`：按 PPTX 实际
  形状统计；`PICTURE` 不计入 native，其余（AUTO_SHAPE/TEXT_BOX/LINE/TABLE）计入；
  全幅背景形状计入 native。
- `editable_text_ratio = 1.0`：所有渲染出的文本都在原生文本框架/表格单元格中，
  无栅格化文本；`editable_text_chars` 为可见文本字符数（含表格单元格，不含 notes）。
- `text_shape_count`：含非空文本的文本形状数（不含表格）；`table_count`：表格数。
- `picture_count` / `picture_area_ratio` / `media_count`：PICTURE 形状数、图片外接框
  总面积 / 全部页面面积、`ppt/media/*` 部件数。
- `notes_page_count` / `notes_chars`：非空 speaker notes 的页数与字符数。
- `font_family` / `font_families` / `font_runs` / `fonts_missing_ea_cs` / `min_font_pt`：
  从重新打开的 PPTX 实际 run XML（`a:rPr` 的 `a:latin`/`a:ea`/`a:cs` typeface）
  解码统计实际字体族；`GatePolicy.require_font_family` 依据实测 `font_families`
  判断（而非模块常量）；`font_runs` 为 run 数、`fonts_missing_ea_cs` 为缺少/
  不符合 YaHei latin/ea/cs 的 run 数、`min_font_pt` 为全部 run（含 notes）最小字号。
- `media_sha256s`：`ppt/media/*` 实际嵌入媒体字节的 sha256 升序列表；
  `assets[].sha256` 记录每个（源路径、嵌入媒体 sha256）变体的实际嵌入字节哈希
  （裁剪/重编码时与源文件 sha 不同，`note` 标注 `cover crop/re-encode embedded media`），
  因此 `assets[]` 与报告哈希都能和包内媒体逐一核对。
- `skipped[]`：未原生落地的已知元素（当前为图表），含 `slide_index` / `source_ref` /
  `kind` / `reason` / `bbox_in`；对应 warning 同步写入 `warnings[]`。
- `editable_map` 与 `report.skipped` 均不写入正文内容，只记引用、形状名、类型、
  bbox、字符数与统计，降低私有稿泄漏面。

## 8. 许可证、来源与依赖审计

- **vendored 组件**：SlideForge `scripts/pptx_kit.py`，来源
  `https://github.com/123zhaozheng/SlideForge`，pinned commit
  `ba6f64ab293ec60b4e069e684168a4e3c804ec63`，MIT（Copyright (c) 2026 SlideForge
  Contributors）。`src/pptforge/adapters/_vendor/slideforge/` 内保留完整 `LICENSE`
  与 `NOTICE`（来源 URL/commit、拷贝文件清单、未拷贝文件理由、改动说明）。
- **明确未拷贝**：`render_pptx.py`（依赖 PyMuPDF/fitz，AGPL-3.0/商业双许可）、
  `generate_components.py`（外部图像 API）、`extract_components.py` 及其他脚本、
  任何品牌/模板/字体/示例资产。
- **实际依赖**：vendored `pptx_kit.py` 只 import 标准库 + `python-pptx` + `Pillow`
  （无 `numpy`/`requests`/`python-dotenv`/`fitz`；测试用 AST 审计 import 集合）。
  适配器本身同样只用标准库 + 现有 `python-pptx`、`Pillow`、`PyYAML`（未新增依赖，
  `pyproject.toml` 未改）。`Pillow` 元数据许可为 MIT-CMU，`python-pptx` 为 MIT，
  与 PPTForge MIT 兼容；无 AGPL 组件进入源码或运行路径。
- **对 vendored 文件的改动**（NOTICE 逐项登记）：增加 provenance 头注释、
  ruff/mypy 兼容的格式/类型注解（含 `PptxPresentation` 类型别名）、将 3 处
  `RGBColor(...)` 默认参数提升为模块级常量；修复 `_set_cell_borders` 在 `a:tcPr`
  中把边框按 schema 顺序插入到 fill 之前；新增 `prepare_slot_image` 并改造
  `add_image_slot`（无裁剪/mask 保留源字节与格式、JPEG 裁剪保持 JPEG、透明/mask
  用 PNG、slot 高度严格 clamp 到声明 bbox，caption 过小显式报错）。文件头
  provenance 注释与 NOTICE 一致列出上述行为修复；未改变 OOXML 构造意图与配色。

## 9. 后续接入：HTML 蓝图与 PPTForge IR

本轮不修改现有管线，接入点保持清晰：

1. **OSS-002 HTML 设计蓝图 → `NativeDeckBlueprint`（后续任务）**：
   - 在独立转换模块（如 `adapters/html_to_blueprint.py`，本轮未建）解析受控 HTML
     契约（1280×720 → `units="normalized"`，1px=1/1280、1/720），把 DOM 语义块
     转成 text blocks / shapes / lines / tables / images / notes；
   - 图标/插画仍只允许本地 PNG 路径（不访问网络）；图表等暂不支持项写入
     `NativeChart` 走显式 skipped，或由上层先降级为文本/表格；
   - 转换结果交给 `SlideForgeNativeAdapter.convert(AdapterInput(kind=NATIVE_BLUEPRINT,
     work_dir=..., blueprint=bp, options={"base_dir": assets_dir}))` 即可复用本卡
     全部门禁、原子提交、editable map 与 report。
2. **PPTForge `Deck/Page/骨架` IR → `NativeDeckBlueprint`（后续任务）**：
   - 现有 `engine/skeletons.py` 已计算确定性坐标，后续映射层可把每个骨架页面
     转成等价 `NativePageBlueprint`（坐标直接取英寸，`units="inches"`），文本
     源语义保留 `source_ref`（如 `p2.items[0]`），然后复用同一协议；
   - 蓝图与 OSS-003 `Adapter` 协议分离，编排层可在 `AdapterRouter` 中按输入类型
     选择本适配器或未来 HTML 引擎，失败回退时按 `EditableMap` / `report.skipped`
     定位缺口，不做整页栅格化。

最小调用示例（合成内容）：

```python
from pptforge.adapters import (
    NativeDeckBlueprint, NativePageBlueprint, NativeRect, NativeShape,
    NativeTextBlock, build_from_blueprint,
)

bp = NativeDeckBlueprint(
    title="示例",
    pages=[
        NativePageBlueprint(
            title="标题",
            background="#F4F6FA",
            shapes=[NativeShape(rect=NativeRect(0.05, 0.32, 0.90, 0.50), fill="#0B1F3A")],
            text_blocks=[
                NativeTextBlock(
                    text="原生可编辑正文",
                    rect=NativeRect(0.10, 0.42, 0.60, 0.12),
                    font_size_pt=24,
                    color="#FFFFFF",
                )
            ],
            notes="证据/口径/缺口写进备注。",
        )
    ],
)
out = build_from_blueprint(bp, "delivery/native_out")
print(out.pptx_path, out.editable_map_path, out.report.output_sha256)
```

## 10. 验证证据（干净 venv，2026-12-26）

- 环境：`/home/10053917/civenv-aesth003`（uv 新建，`pip install -e '.[dev]'`），
  `TMPDIR=/home/10053917/tmp-aesth003`。
- 命令与结果（评审修复后，提交前执行）：
  - `TMPDIR=... /home/10053917/civenv-aesth003/bin/ruff check src tests` → 通过；
  - `TMPDIR=... /home/10053917/civenv-aesth003/bin/mypy src` → 通过（62 files）；
  - `TMPDIR=... /home/10053917/civenv-aesth003/bin/pytest` → 全绿：780 tests
    （`tests/test_adapters_native.py` 49 项，无 skip，既有测试原样通过）；
  - `pptforge doctor` 与 `pptforge build examples/sample_spec.yaml -o ...` 既有链路
    回归通过（未改既有管线）。
- 评审 findings 回归证据（均在 `tests/test_adapters_native.py`）：
  - #1 OOXML tcPr 顺序：解析真实表格 slide XML 断言每个 `a:tcPr` 子元素以
    `lnL, lnR, lnT, lnB, solidFill` 顺序出现，重复构建字节一致，并过 OOXML gate；
  - #2 图片路径：绝对路径、`../` 越界、`assets/../../` 越界、base 外 symlink 均
    抛 `BlueprintValidationError` 且错误文本不含越界绝对路径/文件名，失败无残留；
    合法嵌套子目录、内部规范化的 `..`、base 内 symlink 可构建；
  - #3 图表非法值：`None`/标量/字符串/元组/字典/空列表/嵌套/NaN 均只收集 problem
    并抛 `BlueprintValidationError`，不再 TypeError；`from_dict` 同样拒绝；
  - #4/#8 默认值漂移：逐个模型断言 `from_dict` 最小字段结果等于 dataclass 默认值，
    `from_json(to_json()) == original`（含表格显式覆盖），monkeypatch
    `_DEFAULT_HEADER_PT` 验证 `from_dict` 引用同一 theme 常量；
  - #5 JPEG cover：800×400 JPEG cover 裁剪后嵌入媒体仍为 JPEG（444×400），字节数
    小于源图与等价 PNG 重编码；无裁剪 cover 字节与源图完全一致；透明 PNG 仍 PNG；
    `assets[].sha256` 与 `report.media_sha256s` 均等于实际 `ppt/media/*` 字节 sha256；
  - #6 GatePolicy：默认策略通过 rich 蓝图（`checks` 覆盖全部 12 项）；缺 notes /
    图片面积超限 / 原生比例不足 / 字体族或最小字号不满足时返回 `success=False`、
    `report.error=policy_failed:...`、不创建输出目录、无 staging 残留；放宽策略或
    覆盖字段可再次通过；
  - #7 原子发布：已有空目录/文件/symlink 均拒绝；渲染后竞态创建空目录时
    `RENAME_NOREPLACE` 拒绝且空目录保持为空；双线程并发 `_rename_noreplace` 仅一个
    成功；fallback 事务发布/拒绝也单测覆盖；
  - #8 几何溢出：0.075in 高的极小 cover 图片 bbox 严格落在声明 rect 内；
    `pptx_kit.add_image_slot` 0.2in 高度不再被撑到 0.3in，caption 空间不足抛
    `ValueError`；
  - APPROVE findings：(a) 空文本 circle/rect 的非法 `text_color` 不参与 K.rgb 解析而可
    构建，非空文本仍校验并报错；(b) 手工 Arial PPTX 实测 `font_families=["Arial"]`、
    `font_family="Arial"`，默认 `require_font_family` 策略判失败（基于实测值）；
    (c) vendor 文件头与 NOTICE 均准确列出 `_set_cell_borders`/`prepare_slot_image`
    等行为修改。
- 合成蓝图实测（`tests/test_adapters_native.py` 的 `_rich_blueprint`）：
  - 20 shapes = 19 原生 + 1 PICTURE → `native_object_ratio = 0.95`；
  - 9 个文本形状 / 138 字符；notes 32 字符 / 1 页；`font_runs=11`、
    `fonts_missing_ea_cs=0`、`theme_style_refs=0`、`external_relationships=0`、
    `min_font_pt=13.0`、`media_sha256s` 与 `assets[]` 一致；
  - 图表 1 个显式 skipped（report + warning + editable map 记录）；
  - static 门 / OOXML 预检 / 语义门 / policy 全通过；LibreOffice 真实渲染：
    墨迹 55.42%、最大空白 20.42%、视觉门通过；逐页 PNG 人工回看无溢出、无重叠、
    无异常留白；
  - 同一蓝图重复构建 `deck.pptx` 字节一致（sha256 相同），`editable_map.json`
    内容一致；`normalized` 与 `inches` 两种坐标单位生成一致几何。
- 未验证项：Microsoft PowerPoint 桌面端真实渲染/字体度量、Windows/WPS 兼容、
  HTML/IR 直连（后续卡）、原生图表（本轮显式 skipped）、视觉门策略（适配器委派
  给调用方执行）。

## 11. 已知限制与约束

- **图表 skipped**：`pptx_kit` 没有原生图表构造器；`NativeChart` 只做数据结构
  校验并显式记录 skipped/warning，不冒充已交付。
- **形状内文本 + 现有静态对比度门**：现有 `gates/checks.py` 计算对比度时跳过
  含文本形状自身填充，只按底层实色形状判定；蓝图若在浅色底上放“深色填充 + 白字”
  的带文本 autoshape，可能被静态门误报对比度。实现保持原生形状内文本（PowerPoint
  可直接改字改色），测试蓝图使用与底层协调的配色；后续可在门禁层修正该口径，
  本轮不改 `gates/**`。
- **模板/母版**：不读取 PPTX 模板，只使用 PPTForge 主题写入；母版/版式继承留给
  后续任务。
- **视觉回看环境**：仅在本地 LibreOffice 渲染验证；PowerPoint 桌面端字体度量与
  圆角/透明度呈现仍需人工复验。
- **策略失败不发布**：默认 `GatePolicy.require_notes=True` 等策略不满足时返回
  `success=False` 且不创建输出目录（report 在内存中返回供诊断）；需要放宽时由调用方
  显式传入自定义 `GatePolicy`。
- **视觉门策略委派**：`GatePolicy.run_pptforge_visual_gate` 记录为
  `delegated_to_caller`，适配器不启动 soffice，保持 `requires_soffice=False` 与
  离线确定性；真正渲染回看由调用方/测试执行。
- **无 CLI 接线**：本轮只在 `pptforge.adapters` 暴露 Python API，不改 CLI 与既有
  生成/精修管线；后续由编排层调用。
