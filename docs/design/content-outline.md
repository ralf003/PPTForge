# AESTH-007a 内容抽取大纲映射（旧 PPT / 文档 → STYLE-002 DeckOutline）

状态：v1（2026-12-26，基线 `origin/main` `cd8b7c1`，含 STYLE-002 `html_template.py`、AESTH-005a/b、GEN-001 `io.ingest` 与 Refine `extract_deck`）。实现：`src/pptforge/design/content_outline.py`；测试：`tests/test_aesth007a_content_outline.py`。不改 STYLE-002 契约、不改 CLI/依赖/C0 路径，不接浏览器（浏览器转换由 AESTH-007b 承担）。

## 1. 接口

| 接口 | 行为 |
| --- | --- |
| `outline_from_pptx(path, *, asset_dir=None, asset_prefix="assets", semantic_refine=False, llm_backend=None) -> ContentOutlineResult` | 只读源 PPTX（经 `refine.extract.extract_deck` 提取 IR + python-pptx 只读读取核心属性），映射为 STYLE-002 合法 `DeckOutline`；可选把源图片资产导出到 `asset_dir` 并以相对路径 `asset_prefix/filename` 引用；默认离线，`semantic_refine=True` + 注入 `llm_backend` 才启用可选精炼；`semantic_llm=True` 仅旧占位兼容（忽略并告警 AESTH-010b），同时 True 时 `semantic_refine` 优先 |
| `outline_from_document(path, *, title=None, author=None, max_items_per_page=5) -> ContentOutlineResult` | 经 `io.ingest.ingest_document` 离线解析 md/txt/docx/pdf，映射为 `cover → agenda? → section/content/key-points → summary` 的合法 `DeckOutline`；无 LLM/网络 |
| `ContentOutlineResult(outline, provenance, warnings, unsupported)` | 结果载体：`.outline` 为 STYLE-002 `DeckOutline`；`.provenance`、`.warnings`、`.unsupported` 为脱敏报告；提供 `to_dict()` / `to_json(indent=2)`（`sort_keys=True`，无时间戳） |
| `UnsupportedElement(slide, element_id, source_kind, reason, detail="")` | 单个未支持元素/属性的结构化记录；`to_dict()` 省略空 `detail` |
| 常量 | `CONTENT_OUTLINE_SCHEMA_VERSION=1`、`CONTENT_OUTLINE_ENGINE_VERSION="1.0.0"`、`DEFAULT_ASSET_PREFIX="assets"`、`DEFAULT_DOCUMENT_ITEMS_PER_PAGE=5` |

结果契约：

- `.outline` 构造时即通过 `DeckOutline`/`SlideSpec`/`SlideElement`/`ChartSeries` 严格校验（`DesignValidationError` 显式失败，不产出假大纲）。
- `.provenance` 结构：`schema_version`、`generator`（name/version/mode=`deterministic_offline`）、`source`（format/sha256/bytes 及计数）、`slide_map`、`media`；不含源文件绝对路径、源文件名、源正文。
- `.warnings` / `.unsupported` 只含结构信息（页号/章节序号、元素 id、kind、固定 reason 码、计数、结构 locator、相对占位路径等），所有字符串（含 `UnsupportedElement.to_dict()`）经 `redact_report_text` + 控制字符清理；不插值源派生标题或异常原文（异常仅记录类型名/固定码），绝不含绝对路径或源内容。
- 同一输入重复调用得到相同 `to_dict()` / `to_json()`（按内容确定性；未使用时间戳、随机量、并发）。
- 源文件始终只读（除显式传入 `asset_dir` 时导出图片外不写盘、不写源目录）。

## 2. 错误语义（显式失败）

| 场景 | 异常 |
| --- | --- |
| 源文件不存在 | `FileNotFoundError`（不携带绝对路径） |
| 路径不是常规文件 / 0 字节 / 空文档 / 仅标题无正文且无图片 | `ValueError`（明确说明原因） |
| PPTX 损坏、非 PPTX 包、不含幻灯片、无可映射内容 | `ValueError("无法解析源 PPTX：…")` / `ValueError("源 PPTX 没有可映射的内容")` |
| 文档格式不支持 / 损坏 docx / 空 md/txt / 空 PDF | `ValueError("文档无法解析：…")` |
| PDF 缺少 `pdftotext` | `FileNotFoundError("PDF 解析依赖缺失…")` |
| 参数非法（`asset_prefix` 非 `[A-Za-z0-9._-]+` 路径段/绝对路径/URL/`.`/`..`/空白/引号/尖括号/控制字符、`title`/`author` 空串、`max_items_per_page` 非 1..50 整数） | `ValueError` |
| 映射后违反 STYLE-002 契约 | `DesignValidationError`（`ValueError` 子类） |

## 3. PPTX → DeckOutline 映射规则

### 3.1 源提取与元素遍历

- 调用 `refine.extract.extract_deck(source)`（默认 `preserve_theme_shapes=False`，源文件只读；IR `validate()` 先过）。
- 递归展开 `group` 子元素（按源顺序）；`group` 自身记 unsupported（`group_flattened`，组合关系不保留），子元素文本继续映射。
- 识别：`text` / `autoshape`（段落为文本单元，记录 run 字号）、`table`、`chart`、`picture`、`other`。
- `other`（如无文本装饰形状）→ `unsupported`（固定 reason `unsupported_shape`）；`autoshape` 记 `shape_geometry_not_supported`（文本仍保留）；`degradation_note` 记 `decoration_not_preserved`（固定说明，不透传提取器/异常原文）。

### 3.2 文本与角色启发式

- **标题**：先在全部文本段落中排除纯数字指标串（如 `99.95%`）得到候选池，再在候选池中取字号最大者（字号相同取最上/最左/源顺序；仅当全部段落都是指标串时才回退到指标串）；无字号信息（最大字号为 0）时直接取候选池按源顺序的第一个文本段落，不做左上排序。标题之前的短段落（≤40 字符且无换行）作为 `kicker`（仍保留原文）。
- **正文**：除标题/kicker 外所有段落按源顺序进入正文池。
  - 全部行匹配 `标签：值` / `标签: 值`（标签 ≤40 字、非句末标点、非 URL scheme）→ `cards`（`LabelValue(label, value)`，不编造值）；
  - 单段正文 → `text`；多段正文 → `bullets`（原文逐条保留）。
- **封面**（第 1 页且 `role_hint=cover`，且无表格/图表）：
  - 首个非 `标签：值` 正文行 → `subtitle`；
  - 其余若全部是 `标签：值` → `kv` 元素；混合/普通行 → `text`（1 行）或 `bullets`（多行）元素，原文不丢；
  - 作者线索（标签含 汇报人/作者/author/prepared by）仅用于补全 `DeckOutline.author`（核心属性优先）。
- **章节/分隔页**：`role_hint=section` 且正文池 ≤1 行、无表格/图表/图片时映射 `role=section`，该行作为 `subtitle`；若正文多于一行为避免内容不可见改按内容页映射。
- **普通页角色**：
  - `role_hint=summary`，或末页标题含 总结/结论/摘要/下一步/行动，且有元素 → `summary`；
  - 角色按**实际成功映射后的元素 kinds** 计算：同时有 `table` 与 `chart` → `data`；仅 `chart` → `chart`；仅 `table` → `table`；图表降级为 `table` 时按 `table` 定角色，单行表格降级为 `bullets` 后按 `bullets`/`cards` 规则定角色，避免 role 与元素契约错配；
  - 单 `cards` 元素 → `cards`；单 `bullets` 且 ≥2 条 → `key-points`；其余 → `content`；
  - 只有标题没有可用元素 → `section`（合法空元素页，标题不丢）。
- 无标题文本时：依次尝试从表格首行单元格、图表标题/分类、图片 alt 派生标题并记 warning；仍无则结构标题占位（`封面`/`内容页` 等）并记 warning。无任何可映射内容的页跳过并记 warning；全部页均无可映射内容则报错。
- 文本统一经 `io.ingest.sanitize_text` 清理控制字符/换行归一；不截断、不改写数字/术语/引用。

### 3.3 表格映射

- 源表格 `table_rows` 首行**始终** → `headers`（即使首行全空也不提升数据行），仅对数据行过滤全空行后 → `rows`（真实单元格文本原样保留，含数字/单位/换行）；无数据行时沿用单行表格/全空表格既有 fallback。
- `SlideElement(table)` 要求表头非空：空表头单元用双射 26 进制结构列标签 `列A…列Z/列AA…` 补齐并记 warning（不改数据；分类/系列标签同规则）。
- 合并单元格：按网格展开（提取器对被合并格给空串），记 unsupported `table_merged_cells`；合并关系不保留但文本仍在。
- 单行表格无法满足 `headers + rows` 结构：降级为 `bullets`（保留全部非空单元文本）并记 warning。
- 全空表格 → `unsupported`（`empty_table`），不静默忽略；构造校验异常时回退 `bullets`（按行 ` | ` 连接）并记 `table_mapping_failed`。

### 3.4 图表映射

- 直接映射 `chart` 条件（与 STYLE-002 校验一致）：分类非空、系列非空、每个系列数值数等于分类数、全部数值有限且 `0 ≤ v ≤ 1e12`。
- 图表数值逐值转换：合法数值转 float；非法/非数值保留原始字符串不丢弃，并在原因码记 `non_numeric_values`/`non_finite_values`；不会因单个坏值清空整条系列。
- 满足条件 → `SlideElement(kind="chart", title=图表标题, categories=..., series=ChartSeries(...))`，分类/系列名/数值与源完全一致；空分类/系列名以结构标签 `类目A`/`系列A`（双射 26 进制）补齐（不改数值）并记 warning。
- 不满足条件（负值、长度不一致、空系列、非有限/非数值等）→ 显式 `unsupported` `chart_fallback_table`，并降级为 `table`：表头 `类别 + 各系列名`，逐行保留分类与真实数值/原始非法字符串；数值格式化用 `repr(float)` 最短往返，仅精确整数输出 int（禁止容差取整/截断有效位）；无分类时降级 `系列/数值` 两列表格；无任何系列时降级为 `bullets`（分类）或 `text`（仅标题）。
- 图表类型（如柱/线/饼）不进入 `SlideElement` 字段（STYLE-002 统一版式呈现），记录在 `provenance.slide_map[].mappings[].extra.chart_type`，不视为数据丢失。

### 3.5 图片映射

- 有 `media_part`：文件名确定性生成 `slide-<页>-<sanitize(元素id)>-<sanitize(sha前8)>.<ext>`（摘要只保留 `[A-Za-z0-9]`，防止路径穿越），引用路径为 `<asset_prefix>/<filename>`（`asset_prefix` 每段仅允许 `[A-Za-z0-9._-]+`，禁止 `.`/`..`/绝对路径/盘符/URL/反斜杠/空白/引号/尖括号/控制字符）：
  - 提供 `asset_dir`：从源 PPTX zip 读取媒体字节写入 `asset_dir`（`mkdir -p`），`provenance.media[].exported=true`；写入失败记 unsupported `image_export_failed`；
  - 未提供 `asset_dir`：仍生成 `image` 占位元素（保留 `alt`），记 warning「图片资产未导出…仅保留相对占位引用」，`exported=false`。
- 无 `media_part`：记 unsupported `missing_media_part`；若存在 alt 文本则追加到该页 `notes`（保留源文本），不丢字。

### 3.6 notes / 元数据

- 源页 `notes` 原样（控制字符清理后）进入 `SlideSpec.notes`，渲染时写入 `data-notes`。
- `DeckOutline.title` 取 PPTX 核心属性 `title` → 封面页标题 → 首个映射页标题；`subtitle` 取封面 subtitle → 核心属性 `subject`；`author` 取核心属性 `author`/`last_modified_by` → 封面 meta 作者线索。

## 4. 文档（md/txt/docx/pdf）→ DeckOutline 映射规则

- 入口：`io.ingest.ingest_document`（标准库解析 md/txt，docx 内存 zip/XML，pdf 调 `pdftotext -layout`）；脱敏/长度上限/预算沿用 GEN-001；ingest `warnings` 透传并脱敏。
- 标题解析（确定性优先级）：显式 `title` → `metadata.title`（docx 核心标题）→ 首个非空章节标题 → 首个段落首行（≤80 字符）→ `未命名文档`（记 warning）。
- 章节/块：
  - 带标题章节：每个标题一个主题块；若该标题即 deck 标题来源，正文页标题显示 `核心摘要`（原标题保留在 `DeckOutline.title`/封面）。
  - 无标题章节（txt / 前导正文）：逐行识别 `一、`/`1.`/`第X章`/`（一）` 等标题行并切分主题块（多行段落中任意后续行命中标题模式也会 flush 当前块并开新块，不只检查段首）；其余行按顺序成为要点项；表格/图片挂到当前块。
  - 列表项/段落文本原样保留（Markdown 列表标记已由 ingest 去除）；关键数字、引用 `[1]`、术语与日期不改写。
- 结构生成：
  - `cover`：`DeckOutline.title` + `subtitle=metadata.subject` + 可选 `kv`（docx 作者/修改者/创建/修改日期/主题/说明）+ 来源摘要 notes（格式、sha256 前 12 位、章节数、规则抽取标记）。
  - `agenda`：内容主题块 ≥2 时生成，标题 `目录`，要点为各主题标题（去重保序）。
  - `section`：内容主题块 ≥2 时，每个非标题来源主题前插入 `section` 分隔页（标题/notes 来源 locator）；纯标题章节也保留为分隔页。
  - `content` / `key-points`：每块按 `max_items_per_page`（默认 5）顺序分页，续页标题加 `（续二）` 等中文序号；单项且无表格 → `text`，多项 → `bullets`；连续 ≥3 条短项（≤80 字符且无换行）且无表格 → `key-points`，否则 `content`。表格按 3.3 规则映射为 `table` 元素附在末页；表格数据完整保留。
  - `summary`：存在内容主题块时在末尾生成，标题优先取源中含 总结/结论/摘要/下一步/行动 的章节标题，否则 `总结`；要点为各内容主题标题或首句/表头原样子串（不新增外部事实、不编造数字）；notes 记录汇总主题数与来源 locator。
- 来源 locator：`line:N` / `p:N` / `table:N` / `page:N` 写入每个内容页 `notes`（`来源：…；规则抽取（离线确定性）`）及 `provenance.slide_map[].source_locators`。
- 文档图片：ingest 仅提供元数据（不解包图片）；记 unsupported `document_image_not_extracted`，不静默忽略。无标题纯图片块/纯图片章节不跳过，逐张上报；含图片但只有空/不可映射表格而被跳过的页也在提前 continue 前逐张上报（`slide=null` 结构记录）；若文档仅有图片而无文本/表格，则输出封面（无伪造正文/总结）+ 全部图片 unsupported + warning，仍不视为空文档错误。
- 分页/跳过 warning 只使用章节序号与计数，不插值源派生标题；异常只写类型名/固定码。
- 规则抽取是确定性启发式，不做开放式语义推理；无 LLM/网络。

## 5. 与 STYLE-002 / AESTH-005b / AESTH-007 衔接

- 输出 `.outline` 可直接传入 `html_template.render_html_deck(outline, style_id="editorial"|"swiss"|"technical")`，生成 1920×1080 standalone HTML（无外链/脚本，备注在 `data-notes`）；无需浏览器即可集成验证。
- 也可传 `outline_to_snapshot(outline, style_id=...)` 走 AESTH-005b `html_native.convert_html_to_native` 离线链路。
- 在 AESTH-007 重设计流水线中作为内容层：`旧 PPT/文档 → outline_from_pptx/outline_from_document →（可选人工/样式选择）→ render_html_deck → AESTH-007b 浏览器 DOM snapshot → html_native 原生 PPTX`。本模块不启动浏览器、不调用 CLI、不落盘 HTML。
- 与 GEN-002 `roles.planning` 的关系：独立实现，不引入 LLM/Replay 依赖；沿用相同的离线确定性、受保护字段不改写与来源 locator 语义，供文档痛点 B 直接产出 STYLE-002 大纲。

## 6. 局限与口径

1. **启发式角色/标题**：字号/位置/冒号配对/标题正则是确定性规则，不是语义理解；无字号信息的封面/内容页依赖源形状顺序与文本模式。所有源文本仍保留，仅角色/层级可能需人工在 outline 层微调。
2. **模板不表达的元素**：组合关系、装饰形状几何/填充/线条、阴影、图表类型、表格合并、文档图片资产均不进入 STYLE-002 元素字段，显式记入 `unsupported`/`warnings`；不会声称视觉等比还原。
3. **图表负值/不一致/非数值**：STYLE-002 `ChartSeries` 仅接受非负有限值且分类/系列等长，因此负值、坏长度、非有限或非数值图表降级为 `table` 保留真实数值（非法值保留原字符串）并显式记录原因码，由重设计版式重新表达。
4. **图片占位**：STYLE-002 的 `image` 元素渲染为带 `data-image-path` 的占位框；未传 `asset_dir` 时只保留相对路径引用并告警，实际资产导出由调用方指定目录。
5. **文档分页/摘要**：按固定条数分页并派生主题/总结文本（来自源标题/首句/表头子串），不添加外部事实；超长文档的版式适配与视觉门由 STYLE-002 与 AESTH-006/007 下游检查，不在此模块判定。
6. **PDF**：依赖系统 `pdftotext`（poppler-utils）；缺失时显式报错，不做 OCR 回退。
7. **私有资产**：不读取/写入私有稿目录；报告仅含结构字段与相对占位路径，可安全落盘为诊断材料。
