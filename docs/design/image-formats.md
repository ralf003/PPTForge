# RF-018 非 PPT 独立图片格式能力设计评估

- 状态：设计评估 v1（2026-12-25）
- 基线：`origin/main` `662d08d`（`feat: add document planning and provenance with deterministic fallback (GEN-002) (#145)`）
- 任务卡：`docs/design/product/delivery-plan.md:48`（RF-018，P2，无依赖）
- RIPER-5 阶段：**R2/R3 设计评估（仅文档）**。本卡只新增 `docs/design/image-formats.md`，不修改运行时代码、依赖、C0 路径、`examples/**` 或既有文档；文中所有“建议/提案/拆分卡”均为设计建议，**不等于已实现能力**。

## 0. 结论摘要

1. **当前 main 没有“非 PPT 独立图片输入 → 页面”能力，也没有通用 PPT→PNG/PDF 导出 API/CLI。**现有能力只有：`Page.image` 单图字段与 `hero`/`split` 两个图片骨架（`src/pptforge/models.py:87`、`src/pptforge/engine/skeletons.py:613-716`）；`preview_pptx` 内部预览链路（`src/pptforge/engine/preview.py:28-88`）；docx 摄取只记录图片元数据（`src/pptforge/io/ingest.py:107-123`、`964-1021`）；Refine 原始媒体复用（`src/pptforge/refine/extract.py:594-647`、`src/pptforge/refine/transform.py:169-177`、`746-807`）。
2. **格式建议**：首期只把 PNG / JPEG / WebP / GIF / TIFF / BMP 作为独立图片输入，经**统一资产校验与规范化**后转成规范 PNG（或保留原字节用于 Refine 保真）；**SVG、EMF、WMF 首期不支持，明确报错或延后单卡**。前六种格式所需解码/编码/元数据能力已由已声明依赖 Pillow 提供（`pyproject.toml:14-18`），**无需新增 Python 依赖、无需 C0 依赖审批**；SVG/EMF/WMF 若引入外部转换器，以及图表 OCR 若引入 OCR 引擎，均需另行 C0/运维/许可审批。
3. **页面骨架建议**：单图复用现有 `hero`/`split`，不新增单图骨架；多图（2–6 张）建议新增确定性 `gallery` 骨架；全景/信息图首期不新增骨架，分别按“带裁剪告警复用 `hero`”与“图片素材页 + 备注，不冒充可编辑”处理。新增骨架必须遵守既有容量/未知骨架报错/跨画布映射/`note`/注册表三处同步契约（`src/pptforge/engine/skeletons.py:35-48`、`1067-1105`、`AGENTS.md` §3.1）。
4. **导出建议**：不新建另一套渲染器；在现有 `preview_pptx` 链路上抽取共享内部助手，提供独立导出 API/CLI，支持 PDF / PNG（可同时），补齐 PDF-only 不必依赖 `pdftoppm`、隔离 LibreOffice profile、超时、原子发布、包预检、报告清单与可选视觉门复用；Windows PowerPoint 逐像素一致仍明确不做承诺。
5. **图表截图反向重建建议**：只做**受控原型 + 强制人工确认**，范围限定为现有原生 `ChartSpec` 支持的 column/bar/line/pie 简单静态图；不宣称全自动还原，不引入 OCR/视觉新依赖作为首期前置，不支持的类型/低置信度结果显式进入 `unsupported`/`needs_user`。
6. **需求映射**：现有 `requirements.md` 无独立图片输入、导出、截图反向重建的专用需求编号；建议由产品确认新增 `REQ-D1`/`REQ-D2`/`REQ-D3`（见 §4.2），同时映射到现有 `REQ-B4`/`REQ-C2`/`REQ-C3`/`REQ-C4` 等；本文不修改 `requirements.md`。

---

## 1. 目标、边界与基线事实

### 1.1 本周期范围与明确不做

| 类别 | 本周期（设计评估覆盖） | 明确延后 / 不做 |
| --- | --- | --- |
| 独立图片输入 | PNG/JPEG/WebP/GIF/TIFF/BMP 资产校验、规范化、安全边界；单图/图文/多图/全景/信息图到页面骨架的映射设计 | SVG/EMF/WMF 原生支持与矢量可编辑化（首期拒绝或延后单卡）；PSD/ICO/AVIF/HEIC 等杂项格式；从网页/URL 拉图 |
| PPT→PNG/PDF 导出 | 导出 API/CLI 设计、分辨率/DPI、字体/工具探测、临时隔离、视觉门复用、错误语义与原子发布 | PDF/A、带标签 PDF、Word/Excel 导出；与 Microsoft PowerPoint 逐像素一致；替代 PowerPoint 作为权威渲染器 |
| 图表截图反向重建 | 限定类型（柱/条形/线/饼）的原型流程、结构化校验、置信度与人工确认位、与原生 chart 的关系 | 全自动截图→可编辑 PPT 宣称；3D/堆叠/组合/散点/双轴/雷达/仪表盘等复杂图表；从信息图/复杂照片自动提取全部文字与结构 |
| 现有能力 | 只读调查，不修改现有骨架输出、Refine 保真语义、视觉门阈值 | 不新增重量级依赖、不绕过 C0（`pyproject.toml` 依赖、`root/**`、`.github/**`、`scripts/**`）；不把私有图片/客户截图提交入库；不自动发布 |

范围边界遵循 `docs/design/product/requirements.md:63-70` 的非目标：不承诺与 PowerPoint 逐像素一致；不让 LLM 直接写坐标/手绘形状；不静默降级/丢弃；不在无授权下新增重量级依赖。

### 1.2 当前 main 已实现事实（只读调查）

> 说明：`docs/status.md:3` 记录基线为 `1b46bb5`，仍写“七骨架”“`io` 未实现摄取”“GEN-001/GEN-002/RF-024 在途”（`docs/status.md:11`、`39-45`；`docs/design/product/delivery-plan.md:31-48`）；但当前分支源码在 `662d08d` 已包含 `src/pptforge/io/ingest.py`、`src/pptforge/roles/planning.py` 与 `flow`/`matrix` 注册。该差异属于文档状态滞后，本卡不改 `docs/status.md`，以下以源码为准并如实区分。

| 能力面 | 当前 main 源码事实 | 证据（路径/符号/行号） | 对本卡的约束 |
| --- | --- | --- | --- |
| 图片页面契约 | `Page.image: str \| None` 仅支持单图；骨架只注册了 `hero`、`split` 等 9 个，无多图字段/多图骨架 | `src/pptforge/models.py:20-30`、`76-92`（`image` 在 87）；`src/pptforge/engine/skeletons.py:1067-1077` | 独立图片能力需新增受控契约；不能破坏既有单图字段与骨架输出 |
| 图片骨架渲染 | `_fill_picture` 调用 `slide.shapes.add_picture`，按 `pic.image.size` 计算比例并中心裁剪铺满，不拉伸；`hero` 为全幅图+底部深色带，`split` 为左文字栏+右满高图 | `src/pptforge/engine/skeletons.py:613-629`、`632-662`、`666-716`；`src/pptforge/theme.py:86-87` | 新图片页沿用“只交语义/路径，坐标由骨架推导”；图片载入失败必须显式，不静默 |
| 图片校验 | 仅有 `Reviewer` 的 RV003：`hero`/`split` 的 `image` 为空或 `Path(page.image).exists()` 为假时 critical；不校验可解码性、格式、像素/文件大小、EXIF、多帧 | `src/pptforge/roles/reviewer.py:24`、`129-140`；`tests/test_reviewer.py:81-94` | 需要统一资产校验层；RV003 缺口不自动修复（`src/pptforge/roles/designer.py:211-216`） |
| 既有兼容行为 | `hero` 缺图时仍渲染深色底，不抛错（测试明确断言）；`split` 图片裁剪比例通过测试验证；`split` 在 `render_skeleton` 中受容量 4 条约束，0 条会报“至少需要一个条目” | `tests/test_picture_skeletons.py:47-89`；`src/pptforge/engine/skeletons.py:35-42`、`1090-1104` | 新管线在校验层 fail-closed；是否收紧旧 `hero` 缺图回退需产品/兼容决策，不能顺手改旧测试契约 |
| 文档摄取中的图片 | `docx` 摄取只输出 `ImageRef` 元数据（`media_path`/`content_type`/`size_bytes`/`locator`/`relationship_id`），**不读取图片字节、不落盘提取**；MIME 由扩展名猜测；有 zip/路径/DTD-ENTITY 安全保护 | `src/pptforge/io/ingest.py:107-123`、`685-697`、`704-766`、`935-953`、`964-1021`、`1052-1113`；测试 `tests/test_document_ingest.py:432-600`、`773` | GEN-001 的图片是元数据引用，不能直接当独立图片输入；外部图片读取需另建资产层，不能绕开安全边界 |
| 规划中的图片引用 | `GEN-002` 索引把 `image.media_path` 作为文本元数据来源；规则建议**不自动选择** `hero`/`split`（无本地可渲染文件会触发 RV003） | `src/pptforge/roles/planning.py:440-522`（图片在 477-489）；`docs/design/gen-002-planning-provenance.md:53` | 未来素材图片落地需先经过资产校验与本地路径解析，才能进入图片骨架 |
| Refine 媒体保真 | `MediaAsset` 记录 `ppt/media/*` 的 `part_name/sha256/size_bytes`；`_picture_media` 取 `shape.image.blob` 的 sha；`_load_media` 读取源 zip 原始字节；`_add_picture` 直接传给 `add_picture`；保留裁切/旋转/alt/名称；失败返回 `needs_user` | `src/pptforge/refine/ir.py:372-382`；`src/pptforge/refine/extract.py:594-647`、`1015-1017`；`src/pptforge/refine/transform.py:169-177`、`746-807`、`877-884`、`1322-1335`、`1575-1576`；`tests/test_refine_fidelity.py:102-235` | Refine 必须优先保持原字节保真，不应默认重编码；但需补格式/解码安全校验并显式标注不支持格式 |
| 预览/视觉门链路 | `preview_pptx`：检查 `soffice` 与 `pdftoppm` → `soffice --headless --convert-to pdf` → `pdftoppm -png -r dpi` → 按数字页序返回 PNG；`verify_deck` 串联静态/OOXML 预检、预览、视觉门（`run_visual_gates`）与可选 SDK schema；`refine/quality.py` 复用同链路并将渲染不可用标为 `unavailable` | `src/pptforge/engine/preview.py:19-88`；`src/pptforge/engine/verify.py:26-125`；`src/pptforge/gates/visual.py:26-49`、`118-205`；`src/pptforge/refine/quality.py:32-172`；`src/pptforge/cli.py:100-169`、`212-240`；`tests/test_preview.py:63-187` | 导出应复用该链路与视觉门，但需补 PDF-only 导出、隔离/超时/原子化与报告；当前无独立导出 CLI |
| 原生图表 | `ChartSpec` 支持 `column`/`bar`/`line`/`pie`；限制 `MAX_CHART_CATEGORIES=12`、`MAX_CHART_SERIES=8`、`MAX_CHART_LABEL_CHARS=40`，饼图单系列非负；`_chart` 用 `add_chart` 生成原生可编辑图表 | `src/pptforge/models.py:42-44`、`66-73`、`171-217`；`src/pptforge/engine/skeletons.py:801-881` | 图表截图反向重建只能映射到这套有限契约；逆向能力当前**未实现**，旧设计也明确后置（`docs/design/refine-r3-plan.md:10`、`docs/design/refine-v1-architecture.md:13`） |
| 依赖与工具 | 运行依赖仅 `python-pptx>=1.0.0`、`PyYAML>=6.0`、`Pillow>=12.1.0`；Pillow 已用于视觉门与文本度量；`doctor` 只检查 python-pptx/PyYAML 和可选 `soffice`、字体，不检查 Pillow 版本与 `pdftoppm` | `pyproject.toml:14-18`、`20-26`；`src/pptforge/gates/visual.py:23`；`src/pptforge/engine/text_metrics.py:13`；`src/pptforge/cli.py:30-83` | 首期资产校验/规范化/导出不需要新 Python 依赖；后续卡可考虑补 `doctor` 检查（需单独变更） |

---

## 2. 格式矩阵与依赖/许可评估

### 2.1 探测环境与口径

2026-12-25 在本机只读探测（不改仓库、不提交任何图片）：

- 本机系统 Python 3.11.10、Pillow **12.0.0**（低于 `pyproject.toml:17` 声明的 `Pillow>=12.1.0`）；随后在干净 venv（Python 3.11.15、Pillow **13.0.0**、`python-pptx` 1.0.2）复测关键格式与 `MAX_IMAGE_PIXELS`，结论一致（PNG/JPEG/WebP/GIF/TIFF/BMP 可解码；SVG 不可解码；`python-pptx` 拒绝 WebP/SVG；默认 `MAX_IMAGE_PIXELS=89478485`）。正式实现仍需以声明下限 `>=12.1.0` 及干净 venv 回归；
- `python-pptx` 1.0.2（源码检查 `pptx.parts.image.Image` 的 `ext`/`_pil_props`/`content_type` 及 `add_picture`）；
- LibreOffice **7.3.3.2**（`soffice --headless`）；`pdftoppm` 20.11.0；
- 探测图片全部由 Pillow 合成在 `/tmp`，无私有素材；用 SVG→WMF/EMF 探测矢量格式边界；
- **口径限制**：LibreOffice 直接导入图片转 PDF ≠ PPTX 内嵌图片的 PowerPoint 渲染；当前环境没有 Microsoft PowerPoint，跨端行为必须标注未验证；Pillow 的编码字节可能随版本/底层库变化。

### 2.2 格式支持矩阵（输入 / 中间 / 输出）

| 格式 | 定位 | Pillow 探测（12.0.0 / 干净 venv 13.0.0 复测） | `python-pptx` `add_picture`（1.0.2） | LibreOffice 7.3.3.2 直接导入探测 | 首期结论 |
| --- | --- | --- | --- | --- | --- |
| **PNG** | 输入、中间规范图、视觉门/预览输出 | 可读写；RGBA/RGB；无损；`Image.open`/`save` OK | 支持（`ext='png'`、`image/png`）；原样嵌入 blob | 直接转 PDF 成功（本机探测） | **支持**；透明/图形类首选中间格式 |
| **JPEG** | 输入 | 可读写；RGB/CMYK；有损 | 支持（`ext='jpg'`、`image/jpeg`）；原样嵌入 | 直接转 PDF 成功（本机探测）；带 EXIF Orientation=6 的样本出现页面尺寸异常（A4 vs 图幅） | **支持**；独立输入需按 EXIF 方向规范化/sRGB 转换；Refine 保真场景默认保留原字节但标注方向风险 |
| **WebP**（静态/动图） | 输入 | 可读写；静态 RGB/RGBA、3 帧动图本机可解码 | **不支持**：`add_picture` 抛 `ValueError: unsupported image format ... got 'WEBP'`（源码 `Image.ext` 仅映射 BMP/GIF/JPEG/PNG/TIFF/WMF） | 直接转 PDF 成功（本机探测；不等同 PPTX/PowerPoint 行为） | **需规范化后支持**：Pillow 解码 → 规范 PNG；不直接把 WebP 塞进 `Page.image` |
| **GIF（静态）** | 输入 | 可读写；调色板、透明；Pillow 可读单帧 | 支持（`ext='gif'`、`image/gif`）；原样嵌入 | 直接转 PDF 成功（本机探测） | **支持**（经校验/规范化）；避免直接依赖调色板在不同渲染器下的表现 |
| **GIF（动图）** | 输入（受限） | 本机 3 帧可解码，`n_frames=3` | 接受并原样嵌入整个 GIF blob | 直接转 PDF 成功（未验证帧是否保留） | **不承诺动画播放**：首期按“首帧静态 + 显式 warning/需要确认”处理；完整动画播放延后 |
| **TIFF（单页/多页）** | 输入 | 可读写；探测单页 `n_frames=1`、2 页 `n_frames=2`；支持 RGB/RGBA/CMYK 等取决于插件 | 支持（`ext='tiff'`、`image/tiff`）；原样嵌入；`image.size` 取首帧 | 直接转 PDF 成功（本机探测） | **受限支持**：单页规范化 PNG；多页首期按首帧 + warning（或显式拒绝），不静默丢帧；CMYK/压缩变体需规范化 |
| **BMP** | 输入 | 可读写；未压缩，文件随像素暴涨 | 支持（`ext='bmp'`、`image/bmp`）；原样嵌入 | 直接转 PDF 成功（本机探测） | **支持但规范化**：解码后转 PNG，限制像素/文件大小 |
| **SVG** | 输入（矢量） | **不支持**：`Image.open` 抛 `UnidentifiedImageError`；本地 `registered_extensions()['.svg'] is None` | **不支持**：`add_picture` 抛 `UnidentifiedImageError` | 7.3.3.2 可直接把本机 SVG 转 PDF（本机探测） | **首期不支持**；若未来需要，走外部转换器（需 C0/运维/安全评审）或延后；绝不原样嵌入 SVG |
| **EMF** | 输入（Office 矢量图元） | 本机把转换出的 EMF 当 `WMF` 打开（`format=WMF`），非可靠 EMF 解析 | 探测可接受，但 `Image.ext='wmf'`、`content_type='image/x-wmf'`；写入 PPTX 时 `ppt/media/image2.wmf`，**EMF 字节被标成 WMF** | 探测转 PDF 时 stderr 出现 `Unknown IO error`（PDF 仍生成，不代表正确） | **首期不支持**；存在内容类型误标/渲染不确定性，需专门 fixture + PowerPoint 复核后再评估 |
| **WMF** | 输入（旧 Office 矢量图元） | 本机可打开转换出的 WMF（`format=WMF`） | 支持（`ext='wmf'`、`image/x-wmf`） | 可直接处理（未做真实 PPTX 跨端验证） | **首期不支持或仅转换后使用**；解析器风险与老格式兼容性需独立卡评估，不宣称保真 |
| **PDF** | 输出（矢量文档） | 不走 Pillow 读写（Pillow 的 PDF 保存不用于本设计） | 不适用 | 当前 `preview_pptx` 用 `soffice --headless --convert-to pdf` 生成内部 PDF（`src/pptforge/engine/preview.py:55-72`） | **支持作为导出输出**（经新导出 API 暴露）；不替代可编辑 PPTX |
| **PNG（导出）** | 输出（逐页位图） | 视觉门用 Pillow 读入分析（`src/pptforge/gates/visual.py:23,133`） | 不适用 | 当前用 `pdftoppm -png -r <dpi>` 从 PDF 生成（`src/pptforge/engine/preview.py:74-85`） | **支持作为导出输出**；分辨率/DPI 和页序按 §3.2 冻结 |
| 其他（ICO/AVIF/PSD/HEIC/PPM 等） | — | Pillow 可能部分可读，但不保证 | 不在 `Image.ext` 允许集合/未验证 | 未验证 | **明确拒绝**：不在白名单的格式返回清晰不支持错误，不静默降级 |

### 2.3 透明通道、EXIF、CMYK、多帧、矢量限制与规范化策略

| 维度 | 事实/风险 | 设计建议（独立图片输入） | Refine 既有媒体（`source.pptx`） |
| --- | --- | --- | --- |
| 透明通道 | PNG/WebP/GIF/TIFF 可带 alpha；PPTX/PowerPoint/LibreOffice 对透明与半透明渲染可能存在跨端差异；`run_visual_gates` 先 `Image.open(...).convert("RGB")`（`src/pptforge/gates/visual.py:133`），视觉门比较的是渲染后的 RGB PNG | 对独立输入：保留 alpha 时统一输出 PNG；图面骨架用中心裁剪铺满，不做拉伸（沿用 `_fill_picture`：`src/pptforge/engine/skeletons.py:613-629`）；不要依赖半透明叠层（`hero` 明确用实色带，避免渲染差异，见 `_hero`：`src/pptforge/engine/skeletons.py:633`） | 保留原始媒体字节（保真优先）；如 alpha 在旧渲染器出现兼容问题，报告 warning，不静默重编码 |
| EXIF 方向 | 探测：Orientation=6 的 JPEG，Pillow 原始 `size=(64,36)`，`ImageOps.exif_transpose` 后 `(36,64)`；`python-pptx` 的 `Image._pil_props` 只读 `format/size/dpi`，探测确认嵌入 blob 与源字节相同（`blob_same=True`），不会自动按 EXIF 旋转；LibreOffice 直接导入该样本还出现页面尺寸异常 | 独立输入在校验阶段读取 `getexif()`，规范化时 `ImageOps.exif_transpose()` 后重编码；记录 `exif_orientation` 到资产报告；裁剪/尺寸计算基于规范化后的图像 | 默认保留原字节以防保真损失；若检测到非 1 的 Orientation，写 warning/`needs_user` 并在真实渲染中复核；不要默认改字节 |
| CMYK / ICC | JPEG/TIFF 可含 CMYK；PNG 不支持 CMYK 存储；不同渲染器 CMYK→RGB 转换可能偏色；Pillow 本机 `littlecms2=True`（feature 探测），但版本/构建差异存在 | 独立输入默认转 sRGB（可用 Pillow 内置 `ImageCms`/`convert`，仍不新增 Python 依赖）；有 ICC 时显式记录是否做了配置文件转换；输出报告保留原模式/转换策略；不接受 `CMYK` 直接进入页面骨架 | 保留原字节；在报告标注偏色/跨端风险，不声称颜色一致 |
| 多帧 | GIF 3 帧、TIFF 2 帧本机 `n_frames` 可读；`python-pptx` 嵌入原 blob，但 `image.size`/页面裁剪按首帧；视觉门只分析渲染后的静态 PNG；PowerPoint 放映动画与 LibreOffice→PDF 行为未验证 | 首期独立输入按静态首帧处理并写显式 warning；若业务要求“动图/多页 TIFF 必须保留全部帧”，默认转入 `unsupported`/`needs_user`（或产品确认后再做拆页扩展），禁止静默丢弃 | 原样复用（`_add_picture` 使用原始字节）；在 Refine 报告中标注格式/多帧限制（当前报告未做此细分，属未来增强） |
| 矢量（SVG/EMF/WMF） | Pillow 无 SVG 解码；`python-pptx` 不支持 SVG；EMF 在本机被误标 WMF；WMF 支持仅说明 `add_picture` 接受，不保证 PowerPoint/LibreOffice 细节保真；SVG 可含脚本/外部实体/外部链接，直接交给外部转换器有安全风险 | 首期拒绝并返回明确不支持错误；如产品坚持支持，单独开卡设计“外部转换器 + 输入净化 + 栅格化声明 + 真实渲染复核”，不得宣称可编辑矢量；绝不把未净化 SVG 作为资产或 HTML/脚本载体 | 不把源包中不支持的媒体误认为 preserved；`_add_picture` 失败当前返回 `needs_user`（`src/pptforge/refine/transform.py:877-884`），这是正确方向；EMF 情况需显式告警/测试 |

### 2.4 依赖、C0 与许可风险

| 组件/候选 | 当前状态 | 新增依赖/C0？ | 许可与风险（需核实，不构成法律意见） |
| --- | --- | --- | --- |
| Pillow | **已在 `pyproject.toml:14-18` 声明**（`Pillow>=12.1.0`，dev 重复声明 `20-26`）；视觉门（`src/pptforge/gates/visual.py:23`）与文本度量已使用 | 否（校验/规范化/EXIF/编码复用现有 Pillow 不再加包） | Pillow 为 HPND / MIT-CMU 风格许可（以发行包 LICENSE 为准）；风险在于图像编解码器 CVE、不同 wheel 的 WebP/TIFF/LCMS 构建差异与解码炸弹；需固定版本策略、更新审查与安全测试 |
| python-pptx | 已有依赖；图片支持受 `Image.ext` 映射限制（BMP/GIF/JPEG/PNG/TIFF/WMF） | 否 | MIT；风险在于新格式（WebP/SVG）直接传入抛错，必须由资产层拦截/规范化 |
| LibreOffice `soffice` | 已有外部运行时（当前预览/质量门依赖；未随仓库分发）；本机 7.3.3.2 | 否（复用现有外部工具） | MPL-2.0（外部程序，按部署方式履行许可）；风险是字体缺失/版本差异、并行 profile 冲突、转换超时与不可信文档解析；需在部署/CI 固定版本策略 |
| poppler-utils（`pdftoppm`/`pdftotext`） | 已有外部运行时（`preview_pptx`、`ingest._parse_pdf`） | 否 | GPL-2.0-or-later（poppler-utils，按具体发行包核实；仅作为外部程序调用，不分发其代码）；风险是版本差异、路径/参数注入（本设计用固定参数、不经 shell）、渲染差异；部署方需自行合规 |
| SVG/EMF 外部转换器候选（如 LibreOffice 已有能力、librsvg/rsvg-convert、Inkscape、cairosvg 等） | **未引入** | 若引入新的 Python 包或新系统工具：**需 C0/运维审批 + license/CVE/冷却期**（`AGENTS.md` §4、`requirements.md` REQ-C4） | 许可各异（LGPL/MPL/GPL/Apache 等），且 SVG 转换涉及 XXE/脚本/外部引用风险；首期不支持，避免为了边缘格式扩大攻击面与依赖面 |
| 图表 OCR 候选（如 Tesseract、云 OCR/VLM 端点等） | **未引入**；仓库无 OCR 依赖 | 本地 Tesseract 或任何 Python OCR 包/模型文件均需单独审批（C0/依赖/隐私）；云 OCR 默认禁止（离线与客户隐私） | Tesseract 为 Apache-2.0（外部程序/模型数据需核对）；云端 OCR 有数据出界与合规风险；首期采用“人工辅助标注/确认”原型，不把 OCR 作为自动化的前置依赖 |

> **C0 判定**：RF-018 自身**不修改** `pyproject.toml`、不新增任何依赖；后续首期卡（IMG-001/002/003）使用现有 Pillow + 现有外部工具，无新 Python 包；IMG-004 原型不引入 OCR 包；任何新增外部工具/包须另走 C0 与 `requirements.md` REQ-C4 的干净 venv/依赖审计。

---

## 3. 方案设计

### 3.1 独立图片输入 → 页面/骨架

#### 3.1.1 输入流程与资产契约（设计建议，未实现）

```text
独立图片文件（本地路径/字节流）
  → [IMG-001] 资产校验/规范化（格式嗅探、大小/像素/帧/路径安全、EXIF 方向、sRGB/PNG、sha256）
  → 资产清单（原文件只读；规范化文件置于隔离临时目录）
  → Page（只含语义/资产路径 → skeleton 选择，不含坐标）
  → Renderer / engine.skeletons 按主题基准画布推导坐标 + _fill_picture 裁剪
  → 静态门 / OOXML 预检 / 真实渲染 / 视觉门 / 逐页回看
```

建议的新增资产模型（纯提议，不落代码）：

- `ImageAssetInfo`：`source_path`（仅内部/脱敏报告使用）、`sha256`（原字节）、`format`、`width_px`、`height_px`、`mode`、`frames`、`exif_orientation`、`normalized_path`（临时隔离目录）、`normalized_sha256`、`warnings`；
- 规范化策略：默认输出 `PNG`（保留 alpha，无损，作为页面骨架输入）；照片型超大图可选 JPEG（需明确策略与质量参数，作为后续产品选项）；原文件永不修改；
- 规范化前拒绝/标记：未知格式、畸形/截断、超像素/超大小/超帧、SVG/EMF/WMF（首期）、外部 URL、越界路径；
- 报告只写逻辑 ID、哈希、格式/尺寸/告警，不把私有图片字节或完整 EXIF/GPS/客户路径写入日志或仓库。

#### 3.1.2 场景到骨架的映射

| 输入场景 | 推荐骨架 | 契约与风险说明 |
| --- | --- | --- |
| 单图主视觉 | **复用 `hero`**（不新增） | `_hero`：图片全幅、底部实色带压标题/副标题/claim（`src/pptforge/engine/skeletons.py:632-662`；`theme.py:86` `hero_band_h=2.60`）；`hero` 不消费 `items`，无条目容量口径（`skeletons.py:34`）。注意 `Page.title` 必填（`models.py:97-98`），单图“无标题”是否允许需产品决策；`hero` 缺图当前渲染深色底（既有测试 `tests/test_picture_skeletons.py:72-78`），独立图片管线应在渲染前校验 fail-closed，不把缺图带到页面 |
| 图文对照 | **复用 `split`**（不新增） | `_split`：左栏宽 `split_col_w=5.05in`（`theme.py:87`）深色面板放标题/条目，右侧剩余宽度由图片满高裁剪；`SKELETON_CAPACITY["split"]=4`（`skeletons.py:39`），`render_skeleton` 要求至少 1 条（`skeletons.py:1090-1094`），即当前实际为 1–4 个 `items`，0 条会抛 `ValueError`（模型层 `Page.validate()` 未专门检查 split 条目数，实现时需在资产/校验层明确）；文案与图片互不压盖 |
| 多图展示（2–6 张） | **建议新增 `gallery` 确定性骨架** | 现有 `Page` 只有单个 `image` 字段，无法表达多图与逐图 alt/图注。建议以**带默认值的可选字段**扩展 `Page`（如 `images: list[ImageAssetRef]`，含 `path`/`alt`/`caption`），保留 `image` 供 `hero`/`split` 兼容。所有单元格坐标由 `engine/skeletons.py` 按基准画布推导，不可由调用方传坐标；默认沿用 `_fill_picture` 的中心裁剪铺满，不拉伸。容量建议：`2–6` 张（最少 2、最多 6；对齐 `flow` 3–5、`matrix` 4–6 的显式容量文化）；按数量选确定性网格（例如 2→1×2、3→1×3 或 2+1、4→2×2、5→2+3 或 2+2+1、6→2×3，具体比例以真实渲染标定）；空图/缺文件/未解码/数量越界都直接 `ValueError`/明确失败，不静默跳过 |
| 全景图 | **首期不新增专用骨架**：复用 `hero`，加宽高比警告/人工确认 | 全景图在 16:9 画布全幅中心裁剪会裁掉两侧；建议校验报告给出原图宽高比与裁剪损失估计，超过阈值（如在 `_fill_picture` 裁剪比例之外另算）标 warning/需确认；专用 `panorama` 骨架（如宽幅留边/分区）延后，避免用留白技巧规避视觉门 |
| 信息图/截图 | 作为**图片素材页**（`hero`/`split`/`gallery` + 图注/`note`），或走 IMG-004 | 信息图里的文字/形状**不会被重建为可编辑原生对象**，必须在 `note`/报告如实标注“图片素材/截图，不可编辑”。产品硬定义要求“原生可编辑，不是整页截图”（`docs/design/product/README.md:24`、`REVIEW.md:13`），因此纯截图交付只能作为明确标注的图片页，不能冒充原生可编辑幻灯片；若用户要可编辑图表，进入 IMG-004 人工确认流程 |
| 图表截图 | 见 §3.3（IMG-004） | 不能静默当作普通图片页处理用户“重建图表”的意图；也不能未经确认直接生成原生 chart |

#### 3.1.3 与现有骨架容量/画布缩放/确定性契约的关系

- **基准画布与缩放**：所有骨架坐标以 `SLIDE_WIDTH_IN=13.333`、`SLIDE_HEIGHT_IN=7.5` 声明（`src/pptforge/theme.py:13-14`）；`Renderer` 用 `_sx/_sy` 映射实际画布（`src/pptforge/engine/renderer.py:39-48`），`_add_slide` 把缩放挂到 `slide._pptforge_scale`（`renderer.py:64`），骨架统一走 `_box`（`skeletons.py:115-122`）。新 `gallery` 必须复用同一 `_box` 与 `fit_font_size`/主题 token；同一份语义在 16:9/4:3 等画布尺寸下均成立，不写死硬编码色值（`AGENTS.md` §6）。
- **容量/最小条目与错误契约**：既有 `SKELETON_CAPACITY` / `SKELETON_MIN_ITEMS`（`skeletons.py:35-48`）与 `render_skeleton`（`1080-1105`）按 `Page.items` 数量校验。**`gallery` 的容量单位是图片数量而非 `items`**，不能直接把 `gallery` 放进现有基于 `len(page.items)` 的表里；实现时应在 `Page.validate()` 校验 `images` 范围，并在 `render_skeleton` 前增加按骨架字段计数的通用 helper（或独立的 `SKELETON_IMAGE_CAPACITY/MIN`），确保空图、少于 2 张、多于 6 张、未知骨架都显式 `ValueError`，不静默降级/截断。
- **注册三处同步**：新骨架必须同时改 `models.SKELETONS`（`models.py:20-30`）、`engine/skeletons.py` 的 `REGISTRY`（`1067-1077`）、补 `tests/test_skeletons.py` 的“生成一页并通过门禁”用例（`AGENTS.md` §3.1）；并按 `docs/design/skeleton-grammar-rf024.md:143-147` 的做法回归旧骨架输出不变（可用 YAML 构建结果校验）。
- **图片骨架的 `note` 要求**：所有骨架页通过 `_notes` 写 `page.note`（`skeletons.py:253-255` 及各骨架调用）；独立图片页必须在 `note` 写来源/授权/裁剪策略/缺口（`AGENTS.md` §3.1），`Reviewer` RV001 也会因 `note` 为空给 critical（`src/pptforge/roles/reviewer.py:101-117`）。
- **路径解析**：现有 `_fill_picture` 直接把 `page.image` 字符串交给 `add_picture`（`skeletons.py:616`），`Reviewer` 用 `Path(page.image).exists()` 相对进程 CWD 检查（`reviewer.py:131`）；没有“相对 spec 文件目录解析”的统一约定（WIP 审计也记录过相对路径解析缺口，见 `docs/design/product/wip-audit.md:31`）。独立图片管线需明确 `asset_root`（建议默认 spec 文件父目录或显式 CLI 参数，且在资产层做边界检查）；是否改变旧 `Page.image` 相对路径语义需兼容性评估，不能静默改变现有行为。
- **视觉门不是充分条件**：`run_visual_gates` 以“最常见颜色为背景”计算墨迹/最大空白块（`gates/visual.py:123-184`），深底满版有豁免（`141-148`）；一张几乎纯色的图片可能被判空页，一张高对比截图也可能通过视觉门但语义/可编辑性不合格。图片页仍需资产校验（可解码/尺寸/格式）、RV003/新检查、真实渲染逐页回看与人工签收。

### 3.2 PPT → PNG / PDF 导出

#### 3.2.1 现状与目标

现有 `preview_pptx`（`src/pptforge/engine/preview.py:28-88`）用于内部预览/视觉门：它**同时**检查 `soffice` 和 `pdftoppm`，在 `out_dir`（或 `tempfile.mkdtemp`）生成 `${stem}.pdf` 与 `slide-*.png`，返回 PNG 路径。当前缺口：

- 没有对外导出 API/CLI：`pptforge build` 只从 YAML 生成 PPTX（`src/pptforge/cli.py:86-96`），`verify` 需要 YAML spec（`cli.py:100-169`）；`refine transform --preview` 只把预览当交付包附属目录（`cli.py:514-531`）；
- 只要 PNG 就必须 `pdftoppm`；如果只想导出 PDF，仍被 `pdftoppm` 缺失阻断；
- `subprocess.run` 没有超时（`preview.py:55-68`、`75-80`）；没有隔离 LibreOffice 用户 profile；输出目录复用只检查 `${stem}.pdf` 是否存在（`preview.py:69-72`），存在旧 PDF 时可能把旧文件当成本次转换成功；
- 未显式清理 `out_dir=None` 时的 `mkdtemp` 目录；没有输出文件清单/工具版本/字体可用性报告；没有校验输出页数是否等于源 PPTX 页数。

#### 3.2.2 API/CLI 设计建议（IMG-003，未实现）

推荐**新模块 `src/pptforge/engine/export.py` + 共享内部转换助手**，让 `preview_pptx` 作为兼容入口复用同一套实现（保持 `tests/test_preview.py:63-187` 的参数、页序、错误语义），避免两套 shell 逻辑漂移。

建议接口（命名/签名待实现卡评审）：

```python
@dataclass
class ExportResult:
    pptx: Path
    pdf: Path | None
    pngs: list[Path]
    dpi: int | None
    pages: int
    manifest: dict[str, object]   # 工具版本、字体状态、告警、哈希、视觉门结果（可选）
    warnings: list[str]
    visual_report: VisualReport | None = None

def export_presentation(
    pptx: str | Path,
    out_dir: str | Path,
    *,
    formats: tuple[str, ...] = ("pdf",),  # 支持 {"pdf"} / {"png"} / {"pdf", "png"}
    dpi: int = 110,
    page_range: tuple[int, int] | None = None,
    verify_visual: bool = False,
    roles: Sequence[str] | None = None,
    timeout: float = 120.0,
) -> ExportResult: ...
```

CLI 建议独立子命令（不与 `verify` 混淆；命令名如 `pptforge export <source.pptx> --out-dir ... --format pdf|png|both [--dpi N] [--verify-visual --roles ...] [--report ...]`，最终命名由产品/实现卡确认）：

- **输入校验**：仅接受常规 `.pptx` 文件，先做 OOXML 包预检（`validate_pptx_package`，`src/pptforge/gates/ooxml.py:87-319` 的 zip 成员/大小/路径/DTD/关系检查），拒绝 `.pptm`、宏/嵌入对象/可疑外部关系（在现有包预检基础上增加导出前置检查；注意现有 `gates/ooxml.py:251-252` 对 `TargetMode="External"` 直接跳过，导出路径需要单独处理）；源文件只读，不允许输出覆盖源文件；`page_range` 若支持需做 1-based 校验和越界错误，首期可先不做（减少范围）。
- **工具依赖语义**：PDF 只需 `soffice`；PNG/同时输出需要 `soffice` + `pdftoppm`。缺工具时显式失败（新增 `ExportUnavailableError` 或复用 `PreviewUnavailableError` 的显式不可用语义，CLI rc=2）；不静默降级成“只导出 PNG”或假成功。
- **隔离与稳定性**：每次转换使用独立临时目录（`TemporaryDirectory`/staging，权限收紧），`soffice` 加 `-env:UserInstallation=file://<隔离 profile>`、`--headless`、`--norestore`（按当前 LibreOffice 7.3.3.2 验证可用参数），`subprocess.run/ Popen` 固定参数列表、不经 shell、带超时并在超时时终止子进程；输出目录先 staging 后原子提交，失败清理临时文件，不留下半成品；避免源文件 basename 相同导致 PDF 冲突（使用隔离目录内生成或显式命名）。本设计验证中并行触发两次 `soffice` 渲染（`verify` 与含真实渲染的 pytest 用例）曾观察到一次转换无输出，单独重跑恢复；这支持每任务隔离 profile/串行渲染，不能依赖共享默认 profile 的并发安全。
- **页数与命名**：通过 `Presentation(str(pptx))` 获取 `len(prs.slides)` 校验 PDF/PNG 页数一致；PNG 按数字页序（沿用 `preview._page_sort_key`，`preview.py:19-25`）；导出命名建议零填充（如 `page-001.png`）并写入 manifest 映射；`preview_pptx` 保持既有 `slide-1.png` 契约以兼容测试与既有调用方。若某页转换缺失/数量不一致，显式失败并列出期望/实际页数。
- **DPI/分辨率**：PDF 是矢量，无 DPI 概念；PNG 用 `pdftoppm -png -r <dpi>`（`preview.py:75-80`）。默认 `110` 与现有视觉门/预览一致（`preview.py:32`、`refine/quality.py:32`、`cli.py:580`）；建议允许整数 `36–600`（非法/非整数直接报错），提供文档建议档位（110 预览/视觉门，150 屏幕，300 打印；16:9 画布 300dpi 约 4000×2250 像素）；若 `verify_visual=True`，建议默认按 110dpi 输出或明确记录实际 dpi，因为视觉门阈值是在真实渲染 110dpi 链路下标定的（`AGENTS.md` §3.2；阈值见 `gates/visual.py:32-49`），不要把 300dpi 指标当作与 110dpi 完全可比的旧标定。
- **视觉门复用**：有 PNG 且 `verify_visual=True` 时调用 `run_visual_gates(pngs, roles=roles)`（`gates/visual.py:187-205`）；`roles` 按页序传入（如生成 `Deck` 时直接 `[p.role for p in deck.pages]`，`verify_deck` 即如此，`src/pptforge/engine/verify.py:86-88`）。未知/缺失 role 会按 content 阈值处理（`gates/visual.py:118-120`），因此不应在缺少 roles 时宣称封面/分隔页分档已正确验证；若调用方未提供 roles，可在报告中写明“按 content 默认阈值”或要求显式传入。视觉门失败返回非 0（对齐 `verify` 的 rc=1），缺工具/输入错误 rc=2（对齐 `cli.py:113-169`、`refine transform` 的 rc=2）。
- **报告与证据**：manifest 写入源/输出哈希、LibreOffice/pdftoppm 版本（通过 `soffice --version` / `pdftoppm -v` 解析或探测，取决于可行性）、DPI、页数、每页路径、字体可用性（参考 `doctor` 的 `fc-match` 逻辑，`cli.py:58-76`）、`render`/`visual` 状态、告警。风格可复用 `VerifyResult.summary`（`verify.py:44-65`）与 `verify_delivery_quality` 的 `render/visual` 结构化结果（`refine/quality.py:41-172`），但导出默认不应暗中把未渲染标成通过。
- **字体与跨端诚实边界**：PDF/PNG 由 LibreOffice 渲染，不等同 Microsoft PowerPoint；当前真实渲染证据环境为 LibreOffice 7.3.3.2 + 本机 Microsoft YaHei/`msyh.ttc`（`docs/design/render-verification.md:8-11`），CI 并未安装 `fonts-noto-cjk`（`docs/status.md:45`），缺字体时字形回退必须写入报告并人工复核。PDF 中嵌入微软雅黑涉及字体许可/嵌入权限，导出前需产品/法务确认（或改用可再分发字体，但这会偏离主题字体，属独立决策）；不承诺 PDF 在 Windows PowerPoint/其他阅读器逐像素一致。
- **确定性/离线**：导出必须离线（不访问网络，不使用远端服务）；同一输入 + 同一工具版本下页数/布局指标应可复现，但 LibreOffice/PDF 可能写入创建时间/文档 ID、Pillow/外部库编码字节可能随版本变化，**不承诺跨环境字节级一致**；报告记录工具版本与哈希即可审计。

### 3.3 图表截图反向重建（IMG-004，受控原型）

#### 3.3.1 范围及与原生 chart 的关系

- 现有原生 chart 能力：`ChartSpec` 仅支持 `kind ∈ {column, bar, line, pie}`（`src/pptforge/models.py:66-73`、`171-217`），骨架 `_chart` 用 `CategoryChartData` + `add_chart` 生成原生可编辑图表（`src/pptforge/engine/skeletons.py:801-881`），限制 categories ≤12、series ≤8、label ≤40 字符、饼图单系列非负（`models.py:42-44`、`199-216`）。
- **本设计不宣称全自动还原**：目标只是对“清晰、简单的静态柱/条形/折线/饼图截图”给出可审阅的 `ChartDraft`，由人工确认后再生成原生 `Page.chart`；原截图可作为参考附件/备注，但最终可编辑对象必须是原生 chart（若人工确认失败，明确保留 `needs_user`/`unsupported`，不偷偷用截图冒充重建成功）。
- **明确不支持/需人工**：3D/透视变形、堆叠/百分比堆叠、组合图、散点/气泡、雷达/热力/仪表盘、双轴/对数轴、错误线、面积/瀑布、复杂多图例、遮挡/旋转/低分辨率/严重压缩、无刻度或无法推断数值的图；超出 `ChartSpec` 容量限制的图直接拒绝。

#### 3.3.2 原型流程与人工确认位

```text
输入图片（经 IMG-001 资产校验）
  → 1. 图像预处理/图表区域定位（确定性、可追溯）
  → 2. 结构识别：候选类型（column/bar/line/pie）与图例/坐标轴区域
  → 3. 文本读取：OCR 适配器 或 人工辅助标签（首期无 OCR 依赖）
  → 4. 几何/数值估计：柱高、饼角、折线点 → 候选值 + 每项置信度/证据
  → 5. 生成 ChartDraft（JSON，含 warnings/unresolved/confidence/source_hash）
  → 6. 结构化校验（Page._validate_chart 规则：类型/数量/有限数/饼图非负等）
  → 7. 人工确认（accept / edit / reject；记录确认人与确认清单；无确认不生成最终 deck）
  → 8. 复用 _chart 生成原生图表 → 真实渲染 → 与截图人工/视觉对比 → 报告
```

- **OCR/坐标识别风险**：中文/英文混排、旋转标签、压缩噪点、重叠图例、字体缺失会降低 OCR；坐标轴刻度可能缺失/截断/非零基线、对数/非均匀刻度，柱/线高度受抗锯齿与透视影响；饼图起始角/扇区标签/3D 与拆分会造成角度误判；多系列颜色相近、图例遮挡会串系列。因此必须输出**置信度 + 未决项 + 证据**，并强制人工确认，不能以“模型/程序已经识别”为由跳过确认。
- **结构化校验与不编造**：`ChartDraft` 进入构建前必须通过 `models.ChartSpec`/`_validate_chart`（`models.py:171-217`）；数值必须有限、饼图非负、分类/系列数量对齐；若 OCR 文本与用户确认不一致或缺失关键刻度，标 `needs_user`，不填猜测值；与 `GEN-002` 的受保护数字/不编造原则一致（`requirements.md` REQ-B3）。建议记录每个数值的来源（OCR/轴推算/人工输入）与置信度。
- **OCR 依赖策略**：仓库当前没有 OCR 引擎（`pyproject.toml:14-18` 仅 python-pptx/PyYAML/Pillow），首期原型**不引入新 OCR 包**：
  - 模式 A（默认、无新依赖）：人工提供/校正标签与刻度文本（JSON/交互式命令行），程序只做几何估计与结构化草稿；
  - 模式 B（可选，需单独审批）：在部署环境检测到本地 Tesseract 等外部工具时可接适配器，但必须离线、受控、输入图片不离开本机，且许可/CVE/冷却期审批；不默认接入云 OCR/VLM；
  - 原型验收以合成图表截图为主（用现有 `_chart` 生成原生图后再 `soffice`/`pdftoppm` 渲染成 PNG，作为可再生成的测试输入；不提交私有截图/客户数据）。
- **与 LLM 关系**：如未来引入视觉/LLM 辅助识别，只允许输出受 schema 约束的候选草稿，仍不得直接写坐标或跳过人工确认；离线 Replay/规则作为默认可测路径，live 评测另卡（对齐 `requirements.md` REQ-B8/GEN-005 的边界）。

### 3.4 统一资产校验、安全、确定性与错误语义

#### 3.4.1 统一资产层（IMG-001，设计建议）

建议新增纯库模块（如 `src/pptforge/io/assets.py`；具体路径由实现卡决定；不要复制 stale main WIP 的 `assets.py`，它不在当前 main，见 `docs/design/product/wip-audit.md:34,48`），供独立图片输入、导出输入预检、Refine 媒体校验复用，纯 Python/标准库 + 现有 Pillow，无网络、无子进程（除显式外部转换器另卡）：

1. **路径与大小**：仅接受本地常规文件（拒绝目录/设备/非普通文件）；配置 `allowed_root` 时可拒绝越界与 symlink 逃逸（`resolve()` 后校验并明确是否允许根内 symlink）；拒绝 URL/外部引用；读前 `stat` 大小上限，读取后再次校验实际字节数（对齐 `ingest._read_source` 的重复大小检查，`src/pptforge/io/ingest.py:360-379`）；读取按上限有界进行。
   - 建议初始上限（**待产品/安全确认，未实现**）：单图文件 ≤20 MiB（与 `ingest.MAX_FILE_BYTES=20 MiB` 对齐，`ingest.py:58`）；像素总数 ≤50,000,000（50MP）；单边 ≤20,000 px；解码后估算内存上限（如 ≤256 MiB，按 `width*height*channels` 估算）；多帧帧数上限（如 >1 帧默认只接受静态首帧策略，或超过阈值标 `unsupported`/需确认）；SVG/未知格式首期直接拒绝。
2. **格式嗅探与解析**：不信任扩展名/Content-Type；用 Pillow 实际解码格式对照允许集合（PNG/JPEG/WebP/GIF/TIFF/BMP），拒绝扩展名与内容不一致或未知格式；`Image.open` 读取头尺寸后先检查像素/尺寸上限再 `.load()`；设置/不依赖 `Image.MAX_IMAGE_PIXELS` 默认值（本机 Pillow 12.0.0 默认 `89478485`，版本可能变化，不能作为唯一防线）；捕获 `DecompressionBombError`/`DecompressionBombWarning`/截断/损坏异常并转为显式错误；`Image.verify()` 与重新打开复核；不启用 `LOAD_TRUNCATED_IMAGES`。
3. **规范化**：独立图片输入：`ImageOps.exif_transpose()` → 必要时 `ImageCms`/转换到 sRGB（记录是否转换）→ 生成规范 PNG（保留 alpha）到隔离临时目录；输出前再次校验格式/尺寸/哈希；原文件只读不变。Refine 既有媒体：默认保持原字节（`_load_media` 路径），只做校验/告警，不做无条件重编码；仅在未来 opt-in 规范化开关与人工确认后处理。
4. **元数据与隐私**：默认剥离派生图片中的 EXIF/GPS/缩略图/设备信息（不要默认保留客户拍摄地等隐私）；报告记录原哈希、方向、是否剥离、规范化哈希；不把原始图片字节或敏感路径写日志；测试/示例只用 Pillow 合成的无敏感图（参考 `tests/test_picture_skeletons.py:16-25`、`tests/test_visual.py:14-20`），私有素材不入库（`AGENTS.md` §4）。
5. **错误类型（建议）**：`AssetPathError`（路径/大小/根边界）、`UnsupportedImageFormatError`（格式/帧/矢量不支持）、`ImageSecurityError`（像素/解压炸弹/畸形/XXE）、`ImageDecodeError`（损坏/截断）；均为可读中文消息并带最小上下文（不含私有元数据）；CLI 层映射：输入/环境错误 rc=2，视觉门失败 rc=1，成功 rc=0（对齐现有 `verify`/`refine` 错误语义，`cli.py:113-169`、`532-547`）。错误路径必须清理临时文件，不产出半成品/假成功产物。

#### 3.4.2 安全边界清单

| 风险 | 具体威胁 | 设计要求/测试 |
| --- | --- | --- |
| 解压炸弹/超大像素 | 小文件声明巨大 `width×height`，解码耗尽内存 | 读头先校验尺寸/像素/内存估算；有界读取；捕获 Pillow bomb 异常；不依赖默认 `MAX_IMAGE_PIXELS`；用构造头/小上限测试 |
| 超大文件/大量帧 | 磁盘/CPU/内存耗尽 | 文件大小上限、帧数/页数上限、超限显式错误；拒绝多帧静默首帧处理（至少 warning/需确认） |
| 路径穿越/符号链接 | 读取任意本地文件、写到源目录或外部根 | `resolve()` + 允许根边界；拒绝非普通文件/越界；临时目录 `0700` 隔离；不原地写源文件；失败清理 |
| EXIF/ICC/隐私 | 泄露拍摄地点、设备、内部文件名；颜色跨端偏差 | 独立规范化默认剥离元数据；报告使用哈希/逻辑 ID；ICC 转换显式记录；Refine 保真保留原字节但报告告警 |
| SVG/XXE/脚本 | `DOCTYPE`/外部实体读取本地文件、`<script>`、事件处理器、`foreignObject`、外部 `href`/CSS URL、数据 URI 炸弹 | 首期直接不支持 SVG；若未来支持：沿用/扩展现有 DTD/ENTITY 拒绝思路（`ingest._parse_xml`，`io/ingest.py:704-728`），白名单化元素/属性，剥离/拒绝脚本与外部引用，外部转换器隔离超时、不联网、只产出栅格图；绝不原样嵌入 SVG |
| EMF/WMF/畸形图片 | 解析器漏洞、内容类型误标（EMF 被 python-pptx 标 WMF）、渲染不确定 | 首期拒绝/隔离转换器；不在主进程信任未验证的元文件；固定工具版本、CVE 跟踪 |
| 宏/嵌入对象/外部关系 | 导出或预览不可信 PPTX 时触发宏/OLE/外链/外部资源 | 导出前做包预检（`gates/ooxml.py:87-319` 已有 zip/XML/路径/关系检查），额外拒绝 `.pptm`/`vbaProject.bin`/OLE/ActiveX 与可疑外部关系；不执行输入中的宏；考虑部署侧无网/容器沙箱；当前进程内不宣称完整沙箱 |
| 临时文件/并发 | 多个转换共用 LibreOffice profile、旧 PDF 误判成功、残留敏感文件 | 每任务独立临时目录 + 独立 `-env:UserInstallation`；staging + 原子发布；超时终止子进程；失败清理；输出目录冲突显式报错；不在共享 `/tmp` 固定名写文件 |
| 私有资产泄漏 | 客户截图/字体/私钥/内部路径进入仓库、日志、PR | 测试只用合成图；禁止提交 `private_assets`、`msyh*`、私钥、业务截图（`AGENTS.md` §4）；报告可脱敏/只存哈希；CI 泄漏扫描路径规则不要自命中 |

#### 3.4.3 确定性与离线语义

- **确定性**：资产校验/规范化在同一输入、同一 Pillow/图像库版本与同一参数下应字节可复现（固定编码参数、不写时间戳/随机名；输出 manifest 排序稳定）；跨 Pillow 版本/系统库不承诺字节一致，但格式/尺寸/内容哈希/告警应按规则稳定。导出链路的 PDF/PNG 受 LibreOffice/pdftoppm 版本与 PDF 元信息影响，不承诺跨版本字节级确定性，验证改为页数、内容/视觉指标与报告记录。
- **离线**：所有校验、规范化、导出、图表原型均不得联网；不下载远程图片/字体/模型；SVG 外部引用拒绝；OCR/VLM 若未来接入须显式配置、默认关闭，离线 Replay/人工确认可独立工作（对齐 `requirements.md` REQ-B5/REQ-C3 与 `docs/status.md:43` 的密钥边界）。
- **错误语义总表（建议）**：输入不存在/坏格式/安全拒绝/缺工具/超时 → 明确异常与 CLI rc=2，无产物；视觉门/人工确认拒绝 → rc=1 或报告 `needs_user`/`blocked`；成功 → rc=0 且产出清单/报告。任何情况下不得把“命令返回 0”或“PPTX 已生成”当作“视觉合格/可交付”（`AGENTS.md` §3/§3.2）。

---

## 4. 拆分建议（后续可执行小卡）

### 4.1 卡片建议

以下卡片均**不属本 RF-018 实现范围**，仅作为后续排期输入；每卡独立 PR、按 `AGENTS.md` 完成验证/评审/干净 venv。建议顺序：**IMG-001 → IMG-002 → IMG-003 → IMG-004**；IMG-005 条件启动。

| 卡片 | 范围（建议路径） | 交付内容 | 验收标准 | 依赖 | 风险/约束 |
| --- | --- | --- | --- | --- | --- |
| **IMG-001 图片资产校验与安全基础层**（推荐先做） | 新增 `src/pptforge/io/assets.py`（或实现卡确认路径）+ `tests/test_image_assets.py`；不碰 CLI、骨架、依赖 | 纯库 `inspect/validate/normalize`：格式白名单（PNG/JPEG/WebP/GIF/TIFF/BMP）、大小/像素/帧上限、路径/符号链接边界、EXIF 方向、sRGB/PNG 规范化、元数据剥离、SHA-256、显式错误类型；SVG/EMF/WMF 明确拒绝 | 正反例全部通过：跨格式合成图、截断/损坏、超大小/超像素（monkeypatch 上限）、路径越界/符号链接、CMYK、EXIF Orientation、GIF/TIFF 多帧、WebP/未知格式拒绝、重复调用确定性、源文件只读、无网络/无私有资产；`ruff`/`mypy`/干净 venv `pytest` 全绿 | 无；使用现有 Pillow/python-pptx，无需 C0 | 中低：图像解码 CVE/版本差异；阈值与错误码命名需评审；不实现任何页面/导出能力 |
| **IMG-002 独立图片页契约与多图 `gallery` 骨架** | `src/pptforge/models.py`、`src/pptforge/engine/skeletons.py`、`src/pptforge/roles/reviewer.py`（新增检查） + 测试（含 `tests/test_picture_skeletons.py`/新测试）；如涉及 `Deck.load` 路径解析则加 YAML 测试 | 可选字段 `Page.images`（含 path/alt/caption 或等价最小结构）+ `gallery` 确定性骨架（2–6 张、按数量固定网格、中心裁剪不拉伸、`_header`/`_claim_band`/`_notes` 复用）；单图明确走既有 `hero`/`split`；校验缺失/不可解码/数量越界/未知骨架报错；`Page.validate`/`render_skeleton` 容量单位按图片计数 | 生成页通过 `validate` + `run_gates` + OOXML；未知骨架/空图/少于 2/多于 6 均 `ValueError`；跨 16:9/4:3 画布输出不越界；旧 `hero`/`split`/其他骨架回归（`tests/test_skeletons.py`、`tests/test_picture_skeletons.py`）输出不回归；真实渲染 + `check-visual` + 逐页回看证据（合成图）；`note` 挂载；AGENTS §3.1 三处注册同 commit | 依赖 IMG-001（资产校验/规范化接口）、现有 `engine` 骨架契约；公共契约变更按 `AGENTS.md` §2 走 PR | 中：`models.py` 公共契约/兼容性；网格布局与视觉阈值需真实渲染标定；路径相对解析语义；不新增单图/全景骨架，不宣称信息图可编辑 |
| **IMG-003 PPT→PNG/PDF 导出 API/CLI** | 新增 `src/pptforge/engine/export.py`；重构 `src/pptforge/engine/preview.py` 共享助手（保持兼容）；`src/pptforge/cli.py` 新导出子命令；`tests/test_export.py` 等；不改依赖 | `export_presentation`（PDF/PNG/both、DPI、隔离临时/profile、超时、页数校验、manifest/报告）；`--verify-visual` 复用 `run_visual_gates`（roles）；PDF-only 不依赖 `pdftoppm`；原子输出；包预检与非 `.pptm`/宏拒绝；缺工具/失败无假产物 | 假 `soffice`/`pdftoppm` 测试参数/页序/DPI/缺工具/超时/失败/旧文件不误判/无残留；真实样例生成 PDF 页数与 PNG 页数一致、`check-visual` 按 roles 通过或显式阻断；缺 `soffice`/`pdftoppm` rc=2；`--verify-visual` 失败非零；源只读；干净 venv 全绿；真实渲染回看记录 | 依赖现有 preview/verify/visual 门；无新依赖/C0 | 中：外部工具/字体/跨端差异；PDF 字体许可需确认；异步子进程与临时清理；不改变 `preview_pptx` 旧契约 |
| **IMG-004 图表截图反向重建原型 + 人工确认流程** | 新增原型模块（如 `src/pptforge/io/chart_reverse.py` 或 `src/pptforge/chart_reverse/`）+ 合成图表 fixture 测试；可选 CLI（只产草稿/报告，不直接写 deck 除非确认）；不新增依赖 | `ChartDraft` schema（kind/categories/series/values/confidence/evidence/warnings/unresolved）；输入校验复用 IMG-001；限定 column/bar/line/pie 简单静态图；首期人工辅助标签/确认模式（OCR 适配器接口预留但不默认启用）；结构化校验 `Page._validate_chart`；确认文件/人工步骤强制；不支持类型/低置信度输出 `needs_user`/`unsupported`；最终如确认通过再走现有 `_chart` 生成原生图表并渲染对比 | 合成图表（由现有 `_chart` 渲染）覆盖 4 种类型；不支持类型（3D/堆叠/散点等）明确拒绝；任何草稿未经确认不产 deck；`ChartDraft` JSON 可复现、通过 schema 校验；人工确认测试；评测记录类型/标签/数值误差与人工接受情况；不宣称全自动；无私有截图入库；干净 venv 全绿 | 依赖现有 `ChartSpec`/`_chart`/IMG-001；OCR/视觉新工具需另走 C0（不进本卡默认依赖）；产品确认 REQ-D3 与范围 | 高风险：识别准确率/幻觉/隐私/范围蔓延；必须人工确认位；首期无 OCR 依赖时只验证几何+结构化+确认流程；实际还原质量需另行评测 |
| **IMG-005（条件/延后）SVG/EMF/WMF 适配或 OCR 适配** | 视产品需求另开：外部转换器适配/净化器/OCR 适配器 + 测试；不改首期核心 | SVG/EMF/WMF 经净化与外部转换器栅格化并标注“非可编辑/已栅格化”；或 OCR 适配器（本地工具） | 安全/许可/CVE/冷却期审计通过；XXE/脚本/外链/炸弹拒绝；转换失败显式；真实渲染复核；不引入未经批准依赖 | 需 C0/运维/产品决策；依赖 IMG-001/003/004 的资产与确认框架 | 高：供应链/攻击面/许可/跨端，非首期阻塞项；默认不做 |

### 4.2 需求映射与建议新增编号（供产品确认，不擅改 `requirements.md`）

现有 `docs/design/product/requirements.md` 的需求编号为 `REQ-A1..A7`（行 32-38）、`REQ-B1..B8`（行 44-51）、`REQ-C1..C5`（行 57-61），**没有**独立图片页/导出/截图反向重建的专用需求。建议映射如下（新增编号仅为提案，需产品确认后由产品文档卡纳入，RF-018 不修改 `requirements.md`）：

| 卡片 | 现有需求映射 | 建议新增需求（待产品确认） |
| --- | --- | --- |
| IMG-001 | `REQ-B4`（图片校验与裁剪/缺图报错，行 47）、`REQ-C2`（渲染验证贯穿链路，行 58）、`REQ-C3`（安全与隐私，行 59）、`REQ-C4`（依赖治理，行 60）、`REQ-A1`/`REQ-A4`（Refine 媒体/图片保真边界，行 32/35） | **REQ-D1（建议）独立图片素材输入与资产安全**：非 PPT 独立图片格式白名单、资产校验/规范化、安全/隐私边界、页面骨架映射与显式错误语义 |
| IMG-002 | `REQ-B4`（确定性引擎出片/图片校验裁剪/缺图报错，行 47）、`REQ-B2`（骨架封闭集合/未知报错，行 45）、`REQ-C2`、`REQ-A3`（骨架重排能力可复用，行 34） | 归入 **REQ-D1**（独立图片→页面骨架/多图契约） |
| IMG-003 | `REQ-C2`（质量门与真实渲染，行 58）、`REQ-A4`/`REQ-A5`（交付包与交付级质量门，行 35/36）、`REQ-B5`/`REQ-B6`（交付包与生成后验证，行 48/49）、`REQ-A7`（真实渲染回归，行 38） | **REQ-D2（建议）PPT→PNG/PDF 导出**：导出 API/CLI、DPI/分辨率、字体与外部工具环境、视觉门复用、原子输出与错误语义 |
| IMG-004 | `REQ-B3`（证据/数字保真、不编造，行 46）、`REQ-B4`（原生图表输出，行 47）、`REQ-B6`（验证，行 49）、`REQ-C3`（隐私，行 59） | **REQ-D3（建议）图表截图反向重建（人工确认、非全自动）**：限定 chart 类型、候选草稿/置信度/证据、强制人工确认、结构化校验与明确不支持 |
| IMG-005（条件） | `REQ-C4`（依赖/C0，行 60）、`REQ-C3`（行 59） | 暂无新增；先走产品范围与 C0/许可评估 |

---

## 5. 验收/测试策略与未决问题

### 5.1 验收与测试矩阵（后续实现卡适用）

| 层级 | 检查内容 | 方法/证据 | 通过标准 |
| --- | --- | --- | --- |
| 单元/契约（IMG-001） | PNG/JPEG/WebP（静态+动图）/GIF（静/动）/TIFF（单页+多页）/BMP 正例；SVG/EMF/WMF/未知格式、损坏/截断、超文件大小、超像素/解压炸弹、多帧超限、路径越界/符号链接、EXIF 方向、CMYK、元数据剥离、确定性重复运行 | `pytest` + Pillow 合成图/构造头/monkeypatch 上限；不提交图片二进制；错误类型断言 | 全部断言通过；错误可读且无残留文件；源文件只读；无网络调用；干净 venv 全绿 |
| 骨架/模型（IMG-002） | `Page.images` 解析/校验；`gallery` 2–6 张确定性格网、中心裁剪、跨 16:9/4:3；空/1 张/7 张/缺图/不可解码/未知骨架报错；旧 9 骨架回归；`note`、alt、图注；静态门/OOXML/视觉门 | `tests/test_skeletons.py`/新测试；真实渲染 + `check-visual` + 逐页回看（合成图）；对照旧骨架输出不回归 | 未知骨架/越界/缺图 `ValueError` 不静默；跨画布不越界；真实渲染视觉门按角色通过并完成人工回看；AGENTS §3.1 三处注册同 commit |
| 导出（IMG-003） | PDF-only/PNG-only/both；DPI 参数校验；页数与页序；`soffice`/`pdftoppm` 缺失/失败/超时/无输出/旧文件隔离；隔离 profile；临时目录清理；包预检拒绝坏包/宏；`--verify-visual` 与 roles；原子输出/失败无假产物 | 假可执行文件测试（沿用 `tests/test_preview.py:16-83` 模式）+ 真实样例渲染 + `verify`/`check-visual` 对比 + 报告检查 | 缺工具 rc=2 且不假装成功；视觉门失败非零；PDF/PNG 页数一致；失败不留半成品；真实渲染与逐页回看记录；无新依赖 |
| 图表截图原型（IMG-004） | 合成柱/条/折/饼图；不支持类型拒绝；人工辅助标签/OCR 适配器接口；结构化校验；低置信度/未确认阻断；不编造数值；确定性/可追溯 | 合成图由原生 `_chart` + `soffice`/`pdftoppm` 生成（可重建）；mock OCR 适配器；人工确认流程测试；评测指标记录 | 未经确认不产出 deck；不支持/低置信度进入 `needs_user`/`unsupported`；schema 校验通过；人工确认记录完整；不提交私有截图 |
| 安全/隐私（全卡） | 私有资产不入库；日志/报告不泄隐私元数据/完整路径；路径边界；SVG/EMF/WMF 拒绝；导出输入拒绝宏/外部关系；临时目录权限/清理 | 单元测试 + 仓库审计（合成 fixture only）+ 评审 | 无私有二进制/密钥/字体入仓；风险项均有测试或明确失败闭合 |
| 静态/类型/干净环境 | `ruff check src tests`、`mypy src`、`pytest -q`、`pptforge doctor` | 干净独立 venv（`uv venv /home/10053917/civenv-rf018`… `uv pip install -e '.[dev]'`） | 全绿；注意核对导入路径指向本工作树，避免别的 editable 安装污染（`AGENTS.md` §3 教训） |
| 真实渲染与视觉门 | `build`→`run_gates`/OOXML→`soffice`→PDF→`pdftoppm`→`check-visual`→逐页多模态/人工回看；新骨架阈值必须真实渲染标定 | 记录环境（soffice 版本、字体命中 `fc-match`、DPI）、指标、回看结论；不可用显式标注 | 不把命令成功等同视觉合格；缺字体/字体回退/LO vs PowerPoint 差异如实记录；人工保留最终审美签收位 |

平台依赖说明：当前已记录证据环境为 LibreOffice **7.3.3.2** + 本机 `msyh.ttc`（`docs/design/render-verification.md:8-11`），CI 只有 `libreoffice-impress poppler-utils` 且未装 `fonts-noto-cjk`（`docs/status.md:45`）；含真实渲染的测试/命令应与其它 `soffice` 转换串行或各用独立 profile，避免共享默认 profile 造成并发失败；新卡真实渲染证据必须写明工具/字体版本，CI 无字体时不能把视觉门结果当成 PowerPoint 字体一致证据。现有 `doctor`（`cli.py:30-83`）不检查 Pillow 版本和 `pdftoppm`，若要在导出/图片卡前提高可诊断性，可在该卡范围内补 doctor 文案/检查（需兼容旧测试）。

### 5.2 未决问题（需产品/实现前确认）

1. **需求编号与优先级**：是否确认新增 `REQ-D1/REQ-D2/REQ-D3`（见 §4.2），以及 IMG-001..004 的排期；产品是否愿意为 SVG/EMF/WMF/OCR 额外走 C0/运维审批？RF-018 文档不改 `requirements.md`/`delivery-plan.md`。
2. **独立图片输入的用户入口**：是库 API、YAML `Page.images` + 现有 `pptforge build`，还是新增 `pptforge image`/`generate --image` CLI？`asset_root` 如何定义（建议相对 spec 文件/显式参数，但会触及旧 `Page.image` 相对 CWD 的兼容性）。单图页是否必须允许无标题/无文字（`Page.title` 当前必填，`models.py:97-98`）。
3. **多图与全景/信息图契约**：`Page.images` 字段结构与命名（`path`/`alt`/`caption`）、`gallery` 是否作为新骨架名及精确网格规则/容量 2–6 是否确认；全景是否真的需要专用骨架；信息图/截图页是否允许进入交付稿（必须在 `note` 标注不可编辑，是否触发 `needs_user` 由产品定）。
4. **导出语义**：新 CLI 命令名/输出命名（`slide-1.png` 兼容 vs `page-001.png`）、是否支持页码范围、DPI 默认/上限/预设、PDF/PNG 是否默认强制视觉门或 opt-in、roles 未提供时行为、PDF 作为交付物时的微软雅黑嵌入许可、是否要求 PDF/A 等（当前不做）。
5. **图表截图范围与 OCR**：支持图表类型/复杂度边界（是否只限 column/bar/line/pie 简单静态图）、首期是否真的完全不做 OCR（只做人工辅助几何原型）还是批准某个本地 OCR 外部工具、人工确认的 CLI/JSON 协议与操作留痕、评估数据/指标门槛（精度/人工接受率）和隐私隔离方案。
6. **安全阈值与策略**：文件 20 MiB/像素 50MP/单边 20k/内存 256MiB/帧数上限等具体数值需安全与产品确认；独立输入默认剥离 EXIF 是否影响用户期望（是否需要 opt-in 保留）；是否允许 Python API 传任意本地路径或必须根目录白名单；导出是否强制拒绝含外部关系的 PPTX；部署侧是否有无网/容器沙箱。
7. **跨端与字体**：LibreOffice 版本（当前证据 7.3.3.2）是否在 CI/部署固定；是否安装/替换 CJK 字体（`fonts-noto-cjk` 待 root/C0 授权）；LibreOffice 与 Microsoft PowerPoint 排版/字体差异如何记录为已知边界；是否接受“只经 LO 渲染证据 + 人工复核”而不做 Windows PowerPoint 自动化验证。
8. **文档状态漂移**：当前 `docs/status.md`/`delivery-plan.md` 仍把已进入 main 的 GEN-001/GEN-002/RF-024 记为未合入/open，且写“七骨架”；建议另行开 docs 状态同步卡更新（不混入 RF-018）。
9. **私有资产与测试边界**：真实客户截图/信息图/图表截图只允许本地人工确认与临时测试，禁止入库；是否需要提供 `.gitignore`/泄漏扫描规则覆盖图片扩展名与临时目录（属治理/C0 变更另卡）。

---

## 6. 参考文件索引（只读依据）

- 产品与治理：`docs/design/product/requirements.md`、`solution-design.md`、`delivery-plan.md:48`、`docs/status.md`、`AGENTS.md`、`docs/design/render-verification.md`
- 模型/引擎：`src/pptforge/models.py`、`src/pptforge/theme.py`、`src/pptforge/engine/skeletons.py`、`renderer.py`、`shapes.py`
- 渲染/导出/质量门：`src/pptforge/engine/preview.py`、`verify.py`、`src/pptforge/gates/visual.py`、`gates/ooxml.py`、`src/pptforge/refine/quality.py`、`src/pptforge/cli.py`
- 摄取/Refine/角色：`src/pptforge/io/ingest.py`、`src/pptforge/refine/{ir,extract,transform}.py`、`src/pptforge/roles/{reviewer,designer,planning,schemas}.py`
- 依赖与测试：`pyproject.toml`、`tests/test_picture_skeletons.py`、`tests/test_preview.py`、`tests/test_refine_fidelity.py`、`tests/test_visual.py`、`tests/test_document_ingest.py`
- 相关设计：`docs/design/skeleton-grammar-rf024.md`、`docs/design/gen-002-planning-provenance.md`、`docs/design/refine-r3-plan.md`、`docs/design/refine-v1-architecture.md`、`docs/design/product/wip-audit.md`
