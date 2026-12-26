# AESTH-010 内容层语义重构（PPTX 去噪 / 聚合 / 容量 / 可选 LLM）

状态：v1.6（2026-12-26，基线 `origin/main` `b27e110`，修复对抗评审 heading 重复 + 覆盖 section 早返归档回归 + 去除可见机械省略号）。实现：`src/pptforge/design/content_outline.py` + 新增 `src/pptforge/design/content_semantics.py`；测试：`tests/test_aesth010_content_reconstruction.py`。不改 STYLE-002 契约、`html_template.py`、CLI、adapters/editability/critics/C0 与依赖。旧 `outline_from_document`（md/txt/docx/pdf）路径保持不变。

## 1. 目标与边界

旧 PPTX 常把每个散落文本框/段落（页码、页脚、孤立编号、单词碎片、卡片标题与说明）原样变成 numbered bullets，导致一页 20–34 条“文本倾倒”。本层在**内容层**完成：

- 去噪清污：页码、页眉/页脚、重复标题、孤立编号、装饰符号；
- 语义聚合：按源形状几何/字号层级/列表标记/空间邻近聚类为卡片、要点、统计、时间线、结论带，碎片句子合并，列表标记归一；
- 容量控制：每页主语义块 ≤6，单条长度有上限，超量完整归档到 `SlideSpec.notes`；
- 可追溯：保留数字/术语/引用/源 notes，输出脱敏的 `semantic_warnings` 与 `semantic_stats`；
- 可选 LLM 语义重构：仅在显式开启时联网，严格校验/保真，失败回退离线确定性结果。

不做的：不做视觉排版（仍由 STYLE-002 三风格负责）、不改写表格/图表真实数值、不删除实质正文/数字、不新增依赖、不把源正文写入报告。

## 2. 去噪与清污（固定 code + 计数）

去噪作用于 `outline_from_pptx` 的文本单元（标题/正文选择之前），所有跳过只记录页号、固定 code 与计数，**不记录源文本或路径**：

| code | 判定规则（确定性） |
| --- | --- |
| `repeated_header_footer` | 跨页重复文本：同一规范化文本出现在 ≥max(2, ceil(页数×0.5)) 页的**严格边缘带**：必须同时满足小高度（`0<height<=0.45in`）与小字号（`0<size<=12pt`），且位于顶部/底部带（`top/slide_height<=0.13`、`bottom/slide_height>=0.87` 或 `top/slide_height>=0.82`）；几何缺失（`top>=1e8`）或正常高正文框（如 top=0.8in,height=5in）不视作边缘带；任何 skipped unit 原文无条件追加 `raw_lines` 归档 notes |
| `page_number` | `NN`、`NN/14`、`第N页`、`page N`/`p.N` 及短数字仅在**严格边缘带**（小 height+小 font，`_is_edge_band`）时按页码丢弃；页面中部独立 `12/14`、顶部/底部大字号/高框 KPI（如 `36`）均保留；被丢弃的页码文本追加 `raw_lines` 归档 notes |
| `isolated_number` | 孤立纯数字仅在严格边缘带、前导零（如 `03`）时跳过；等于源页序号也仅在严格边缘带（小 font/height）时生效；不再按 `size<=14pt` blanket 删除（小号独立 KPI 如 12pt `8`、页序等值 KPI 保留）；被丢弃数字文本无条件追加 `raw_lines` 归档 notes |
| `decorative_symbol` | 仅符号/箭头/圆点（无可读字母/数字/CJK，且不含代码括号/分号等结构符号）或归一列表标记后为空的文本；代码闭合括号行保留 |
| `duplicate_units` | 仅**同一源 shape 内**归一后完全重复的段落（保留首次出现，重复文本仍进入 `raw_lines` 归档）；跨 shape 的相同标签/数值（KPI 网格 6 个“指标”卡）全部保留，不破坏形状分组 |

- 列表标记归一：`·`、`•`、`●`、`- ` 等行首标记剥离后归入所属标题/卡片，不再产生 `“· Session 事件日志”` 式碎片要点；`· Memory` 等合并为卡片值。
- 原始层级：字号最大者仍为标题（排除纯指标串，含 `424 MB`/`3.5 MB`/`毫秒级` 等指标值，避免指标卡抢标题）；标题前短文本仍为 kicker。
- 旧有 `unsupported`/`warnings` 语义（表格/图表/图片/分组/装饰样式）保持不变。

## 3. 阅读顺序与语义聚合

以源形状（`element_id`）为最小聚合单元，再按几何与语义合并：

1. **形状分类**（确定性启发式）
   - `card`：多段混排且首段为标题（字号更大 / 编号或日期标签 / 短标签）、或行首列表标记归组、或严格 `标签：值`（值短或含数字，避免把带冒号的正文句子误判为卡片）；
   - `stat`：段内含显著指标（≥24pt 或主导字号且指标串）与其他说明 → `LabelValue(label=说明, value=指标, note=补充)`；
   - `code`：≥2 行且首行/过半行呈代码/配置结构（`//`、`#`、`pub trait`、JSON/YAML 键值、括号/分号等），保留全部行，附近上方单行标题可作其 label；
   - `plain`：其余多行/单行正文，保持完整句子条目。
2. **碎片句子合并**：同排或紧邻上下、字号相近、前框以 `：`/`，` 结尾或后框以标点开头的文本框合并为一个完整句；不因小写英文开头误合并相邻格阵标签。
3. **空间关系**
   - 包含关系：大卡片/容器框内的标签/子卡片归入该卡片 value（例如 `外置状态（可换）` + `Session 事件日志/Memory/观测`；`AgentCore` 容器 + `Kernel/Agent Loop/Services`）；按面积降序遍历时跳过已 consumed 的 outer，所有 children 仅在 parent 仍 active 时消费，嵌套容器（大包中、中包小）不丢最内层内容；
   - 紧邻下方说明：日期/阶段卡下方的说明框追加到卡 value（时间线日期 + 阶段 + 说明）；
   - 标题归属：卡片行上方单行标题/窄标题卡（宽 ≤20% 页宽且明显窄于同行卡片）作为该行/组 label，子卡片合并进该组 value；
   - 结论带：位于页面下半部、宽度 ≥72% 页宽、单行小字号结论句合并为唯一 `callout` 元素（STYLE-002 底部结论带），不占主要点计数；
   - 同列堆叠的短步骤框合并为一个完整条目。
4. **标题归属细节**：`_attach_headings` 以 identity 从 targets 排除全部 heading atoms 且跳过已 consumed heading（堆叠短标题不会被更早标题消费后再次消费，避免标题重复）；`_apply_heading` 对 plain 任意段数转为 card（`value=_join_parts(items,"；")`），stat 原 label 并入 note（`_join_parts([old_label, note],"；")`），不静默丢内容；无法应用时不 consume heading。
5. **语义块输出**
   - 主元素优先 `cards` / `stat` / `timeline` / `bullets` / `text`，可按需附一个 `callout`；
   - role 采用规则：仅当 `semantic_result.role_hint` 为具体角色（`cards` / `key-points` / `timeline`）时采用；泛化 `content` 落回既有 role 分类分支（例如单卡片页保持 `role=cards`，不降为 `content`）；
   - 时间线：同一行 ≥3 个日期/阶段标签卡片 → `timeline` 元素（role=`timeline`）；
   - 统计占优页 → `stat` 元素（5 个指标 + 说明 `text`），非主统计说明并入 `text` 或 notes；
   - 无法可靠合并或混合/超量的页 → 合并为 ≤6 条完整 `bullets`（按空间行带合并，不保留单词碎片）。

## 4. 容量与溢出

常量（`content_semantics.py`）：`MAX_PAGE_BLOCKS=6`、`MAX_CARDS=6`、`MAX_BULLETS=4`（≤6 契约内，避免 Swiss 5 条行高触发多列回退）、`MAX_ITEM_CHARS=300`、`MAX_CALLOUT_CHARS=360`、`MAX_TITLE_CHARS=120`；另按显示宽度（CJK/全角=2，ASCII=1）控制可见长度：卡片值每行 ≤26（≥5 卡可排 2 行完整分句；≤4 卡可排 3 行），卡片 label ≤18，要点条按数量 ≤52–86，时间线值 ≤60，统计 label ≤70 / text ≤80 / note >24 用 `_trim_to_width` 保留 ≤24 前缀可见、尾入 notes 归档（不整条清空），结论带 ≤60 且保留完整分句；不生成机械省略号，超预算只保留完整分句/短语，余下进 notes。

- 主语义块（cards pairs / bullets items / stat pairs / timeline pairs）每页 ≤6；条数安全上限：`MAX_BULLETS=4`（仍在 ≤6 契约内，避免 Swiss 5 条要点触发行高不足回退多列并溢出）；`callout` 为独立结论带，不计入主块。
- stat / timeline / mixed cards 的 STYLE-002 校验失败或降级均转完整 `bullets`：fallback 序列化通过 `_pair_bullet_text`/`_atom_bullet_text` 保留 `label/value/note`（`_fallback_bullet_items` 同），stat fallback 额外包含 context `element_text` 于可见 bullets，并强制 `compressed=True`/`needs_archive=True`，原 note 与原文进 notes 归档；containment 子 atom note 与 narrow-row 合并成员 note 汇总保留；不产生空主元素/role=section。可见卡片/要点保持原前缀阅读顺序，绝不以后续更长 clause 替换已选前缀（`_fit_card_value` 无 reorder 分支）。
- 不可断超长单元（无分句/逗号分隔）由 `_bounded_grapheme_prefix` 取有界字符/grapheme 前缀（≤宽度预算，余下进 archive），不生成机械省略号，不突破 label/card/bullet 宽度预算；行尾 `/` 仅在下行前插后仍 ≤limit 才迁移，否则保留原行。
- 有界前缀余文归档：`_trim_items_budget`/`_fallback_bullet_items`/callout tail/stat context tail 均把 tail 追加 `overflow_notes`，计入 `trimmed_units`/`overflow_units`；`_extract_archive_lines` 先保留 extra 再补 raw_lines（行/字符预算内优先保留被裁内容），避免 raw_lines 接近上限挤掉 extra。
- 三卡页的版式密度适配：窄标题行若含 ≥3 个源卡，末位子卡独立成卡（如架构页 6 卡）；仅有 3 卡且源文件有多条底部结论条时，把额外结论条转为第 4 张卡；避免 Swiss 3 列单行卡片留下大片空白，同时保留语义。
- 超长条目按句子/行边界切分（`（续二）` 等后缀）并计入块数；cards 分支在 `_split_pairs` 后先按 `MAX_CARDS=6` cap 并用 split 后 pair 数计算行预算，超出的 pairs 完整写入 notes 归档（不因 >6 跳过 cards 误降 bullets）；仍超 6 条时保留阅读顺序前 6 条可见，其余完整移入 `SlideSpec.notes`。
- 可见文本超显示宽度预算时，只取完整分句/短语（括号/引号内不切分，不在词中断开、**不生成机械 `…` 省略号**；代码 comment 派生 label 也用 `_complete_prefix` 截取而非 `…`；卡片值可排 1–3 行完整分句，每行 ≤26 显示宽度，label ≤18），余下部分计入 `trimmed_units`；完整原文保留在 notes 原文归档。代码/配置块可见侧只保留关键 1–2 行（优先含 URL/端口/数字/关键标识符），整段代码完整入 notes。
- `SlideSpec.notes` 归档：源 notes 原样开头保留；发生去噪/聚合/溢出/截断/LLM 改写时追加结构化说明（去噪计数、合并/溢出计数、来源页号）与 `原文：` 逐行完整原文（上限 120 行/6000 字防止极端膨胀），保证内容可追溯；所有 slide 路径（含无 body 页与 cover/section 早返）只要 cleaning 移除/去重 units 即持久化 `cleaned_slide.raw_lines` 归档，不依赖语义 body 重建。
- provenance：body units 的 targets 始终赋值；semantic elements 为空时 fallback `elements[0:bullets]`，不丢映射。
- `semantic_stats` / `provenance.semantic` 记录：逐页 `source_units`（pre-clean 真实源文本单元数）与 `kept_units`（post-clean 保留数）的合计（aggregate 含两项总和，per-slide 见 `slide_map[].semantic`）、`noise_skipped` 分 code 计数、`duplicate_units`、`merged_units`、`overflow_units`、`trimmed_units`、`blocks` 分类型计数、`llm` 状态计数；`semantic_warnings` 仅含页号/固定 code/计数（如 `P2: noise_skipped[page_number=1,repeated_header_footer=1]`、`P2: trimmed_to_notes=3`），绝不含源正文/路径。
- `ContentOutlineResult.to_dict()/to_json()` **始终输出** `semantic_warnings`（list）与 `semantic_stats`（dict），文档 outline 也输出空值以保持 schema v1 形状稳定（engine 版本 `1.2.0`）。
- IR 几何字段（`ContentIR.slide_width_in/slide_height_in`、`SourceElement.width_in/height_in`）读取均带 `getattr(..., None)` 安全回退；缺失时使用 13.333×7.5 与 0 尺寸，不崩溃。

## 5. 保真与降级口径

- 所有实质正文/数字/术语/引用不删除、不改写：可见块保留优先；被聚合/压缩/超量的内容完整进入 notes 原文归档。
- 表格/图表真实数值、分类/系列、源 notes 与旧映射规则不变；`outline_from_document` 输出结构不变（`semantic_warnings`/`semantic_stats` 为空，不写入 `to_dict()`）。
- 无法可靠合并为一个句子的碎片不会被硬塞成卡片：保留原文进入 notes/unsupported 结构报告，或按行带合成完整要点并标注溢出计数。
- 结果确定性：相同输入重复调用 `to_dict()`/`to_json()` 完全一致；无时间戳/随机量/并发。
- 错误语义、脱敏、STYLE-002 校验、三风格 `render_html_deck` 兼容性保持不变。

## 6. 可选 LLM 语义重构路径（默认关闭）

- 开启方式：**必须显式** `outline_from_pptx(..., semantic_llm=True, llm_backend=...)`（或调用方 CLI flag）；环境变量 `PPTFORGE_OUTLINE_LLM` **不再自动开启**（避免 CI/宿主继承环境误把全稿正文发到外部端点）；显式启用后才复用 `pptforge.roles.llm.OpenAICompatibleBackend`（`PPTFORGE_LLM_BASE_URL`/`PPTFORGE_LLM_API_KEY`/`PPTFORGE_LLM_MODEL`），不落密钥、不写 prompt/正文到报告。
- 默认离线：未显式传 `semantic_llm=True`（即使环境存在 `PPTFORGE_OUTLINE_LLM=1` 与 `PPTFORGE_LLM_*`）也完全不导入/不调用网络；显式要求但未配置端点时记 `llm_unavailable` 并回退离线确定性结果，不联网重试。
- 输出契约：仅接受严格 JSON `{title, kicker, elements, notes}`；主元素恰好 1 个（`cards` 或 `bullets`），可选 1 个 `callout`，且 **primary 必须在 callout 之前**（callout-first 按 `element_order_invalid` 拒绝）；按 kind 严格限定字段：cards `{kind,pairs,title}`、bullets `{kind,items,title}`、callout `{kind,text}`（跨 kind 多余字段 `schema_invalid`）；主块 1–6（cards pairs 1–6、bullets items 1–4，与 prompt 及 `MAX_BULLETS=4` 一致）；per-item 长度与确定性显示宽度预算一致：label ≤18、card value ≤78、note ≤24、bullet item ≤82、callout ≤60 显示宽度；拒绝未知 kind/字段/超容量/空项/越界项。
- 保真校验：`source_text` 覆盖源 title/kicker + 正文；`visible_text` 覆盖 LLM title/kicker、cards/bullets 的 element-level title 与全部 pair/item；抽取数字（含单位/百分比/年份）、引用 `[n]` 与英文术语/路径 token 要求输出全部保留；数字 token 与非数字术语/路径 token 均采用规范化集合精确成员比较（源 `2026`/`99.95%` 不会被输出 `20`/`95%` 子串绕过；源 `API` 不会被输出 `capital` 误判保留；缺失/改写或新增数字/术语分别报 `facts_missing`/`facts_invented`）。source/element title 均限长 `MAX_TITLE_CHARS=120`，超限按 `title_invalid` 拒绝。任一违规即拒绝并回退确定性结果，记录固定原因码（如 `llm_rejected(facts_missing)`、`llm_rejected(capacity_exceeded)`、`llm_rejected(title_invalid)`、`llm_fallback(json_invalid)`、`llm_fallback(request_error_...)`）。
- 预算与溯源：构造 `SlideElement` 前对已验证 LLM pairs/items 跑 `_fit_card_pairs`/`_trim_items_budget`（及 callout 完整前缀裁剪），被裁尾巴写入 notes 归档；LLM 生效时始终在 `SlideSpec.notes` 归档完整原文与“LLM 语义改写已应用（原文保留于备注）”，`provenance.semantic.stats.llm` 记录 applied/fallback/rejected 计数；LLM 输出的 `notes` 字段仅做长度/类型校验，不覆盖原文归档。

## 7. 已知局限

1. 空间聚类/字号层级是确定性启发式，不替代语义理解：
   - 极端非网格/重叠/旋转文本框可能合并粒度不理想；
   - 代码块/配置块在重设计版式中仍以要点/卡片文本呈现（长代码会被切分或进入 notes）；
   - 多行含冒号自然句与卡片标签的区分依赖长度/数字/标点启发式；
   - `stat` 与 `cards` 的混排页在超过 6 块时统一降级为完整 `bullets`。
2. notes 原文归档有上限（120 行/6000 字）；超长源稿的极长页需调用方另行分页或提高上限。
3. 去噪的重复页眉/页脚阈值按整稿页数动态计算；仅 2 页且恰好在真实边缘带重复的正文短句可能被视作页眉/页脚（可通过调整阈值或源文本位置规避）。
4. 可选 LLM 路径的效果依赖本地文本端点与 prompt；默认离线确定性路径保证可复现但不做开放式语义改写（标题保留源标题/行动式原文），私有稿 v3 可本地开启 LLM 进一步压缩美化。
5. 仍无法自动解决：纯视觉审美/版式取舍需人工或 VLM 终审；代码/架构图的图形语义（箭头、连线、分组容器关系）不重建，仅重建文本语义；STYLE-002 Swiss 3 列窄卡片/多列要点对长文本的自动换行测量偏差由内容层按最窄布局预算规避，封面色块与长标题的相对叠放属于 STYLE-002 排版层（不在本卡修改 html_template），本卡仅确认标题字符未被裁切/遮挡（全部字形可见）；卡片格阵与架构图另卡 AESTH-011。


## 8. 验收与可重复语义断言

- 回归套件 `tests/test_aesth010_content_reconstruction.py` 覆盖：噪声跳过 code+计数、真实边缘带不误删高正文框、数值 KPI 保留与跳过数字归档、同 shape 去重/跨 shape KPI 网格保留、plain/stat 标题归属不丢文本、碎裂句合并、列表标记归一、容量 ≤6/要点 ≤4、超量/裁剪入 notes、fallback 保留 note/context、LLM primary-first/严格字段/宽度预算/事实精确数字集合/回退、三风格 `render_html_deck` 兼容与 `to_dict()` 稳定 schema。
- 端到端语义保真不变量（合成 PPTX 回归）：可见 deck JSON 不含 `…`；源实质数字 token 全部出现在可见元素或 `SlideSpec.notes` 原文归档中；所有非封面页均有 notes + `原文：`；封面标题与 role 保持不变。
- 本地私有稿 v3 smoke（只本地、不入库，2026-12-26）：14 页；每页主块最大 6（v2 最大 34、总 292→62）；三风格 `static/ooxml/semantic/policy/editability/visual` 全 true、0 issues；可见 `…` 计数 0；297/297 源实质行、38/38 数字、193/193 术语在可见+notes；notes 13/14 页（约 7.3KB），`trimmed_units=57`、`overflow_units=1`、`merged_units=53`、`page_number=13`、`repeated_header_footer=13`。
- 归档路径回归：cover/section early-return 与无 body 内容页在 cleaning 移除/跳过 units 时同样把 `cleaned_slide.raw_lines` 写入 `SlideSpec.notes`（`原文：`），section 早返页跳过页码也保留归档。
- 限制：确定性启发式不重建图形连线；最窄 STYLE-002 布局下可见文本按完整分句/短语预算显示，详细内容归档 notes；封面标题和色块叠放属 STYLE-002 排版层；LLM 仅在显式 `semantic_llm=True` 时启用，本地无端点时未对私有稿实际调用。
