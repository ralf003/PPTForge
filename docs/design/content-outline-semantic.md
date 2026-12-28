# AESTH-010a 内容层语义重构：Part A 原语 + Part B（B1 重建核心 / B2 集成）

状态：2026-12-28，基于 `agent/aesth010a-primitives-2-20261228`（c38c4f3f）顺序拆分：A1/A2 已铺垫清洗/宽度/拟合/预算/归档；B1 扩展 `content_semantics.py` 增补确定性空间聚类与 `reconstruct_slide_body`；B2 叠加在 B1 上接入 `content_outline.py`（不改旧 tests/C0/依赖/CLI/html_template；纯离线，不导入 `roles.llm`/不读端点 env/不发网络）；LLM 另 PR。

## 1. 本步内容

- 数据模型：`SemanticUnit`、`NoiseProfile`（`repeated_counts` 为 `MappingProxyType` 只读、实例不可哈希）、`CleanedSlide`。
- 去噪清洗 `build_noise_profile` / `clean_slide_units`：
  - 严格边缘带：`0<height<=0.45in`、`0<size<=12pt` 且 `top/H<=0.13`/`bottom/H>=0.87`/`top/H>=0.82`；缺失几何/高正文框不算。
  - 共享 `_strip_list_markers`：bullet 符号与安全 ASCII `-/*` 列表标记剥离；`—`/`–` 及数字/百分比开头 dash 作为叙事破折号保留；先 strip marker 再做 repeated/page/isolated/decorative 判定。
  - 跨页重复与 lookup 统一 `_compact`（NFKC+casefold+去空白）；`page_number`（含 40–99 短数字）仅严格边缘带丢弃；`isolated_number` 仅严格边缘带/前导零；同 shape 去重（跨 shape KPI 保留）；仅 skipped 原文入 `raw_lines`（kept 不入）。
- 文本宽度 `_grapheme_clusters` / `_cluster_width` / `_display_width`：按 grapheme cluster 计宽（换行 `_NEWLINE_DISPLAY_WIDTH=2`；CJK=2、ASCII=1；combining/format/VS/skin-tone=0；RI/emoji/keycap(含 U+20E3)/VS16/ZWJ cluster=2）。
- 前缀/切分 `_split_long_text`（单次 cluster 扫描 O(N)，keycap/ZWJ/组合 mark 不拆散）、`_split_top_level`（括号/成对引号保护；未成对 ASCII/弯开引号按字面；apostrophe contraction 保护）、`_bounded_grapheme_prefix`（char_mode 原子保留超限首 cluster）、`_complete_prefix` / `_trim_to_width`（完整分句/短语优先、无机械 `…`、`limit<=0` 返回 `('',text)`、剥离分隔符/边界空白并入 remainder、`visible+remainder` 保守恒、前缀顺序不重排）。
- 归档 `_extract_archive_lines`（先 extra 后 raw_lines；行≤120/字符≤6000；超长行按 grapheme 前缀入剩余预算）、`_semantic_warning_lines`（安全计数与 code 清洗，不含源正文/路径）。
- A2：`_expand_complete_units`/`_split_ws_chunks` 保换行/空格与 span，URL placeholder 保长唯一；`_fit_card_value` 行数≤max_lines（含 hard `\n`/0）、行宽≤limit、守恒、span 两侧平衡、slash 软换行保空格；卡片/预算/fallback 记账 one-sided/tail/空白条目，`LabelValue` 延迟导入不吞校验错误。

## 2. Part B1：确定性内容重建核心

- 模型：`SemanticSlide`、`MAX_PAGE_BLOCKS=6`、`MAX_CARDS=6`、`MAX_TITLE_CHARS=120`、`_Paragraph`/`_Atom`；`LabelValue`/`SlideElement` 保持延迟导入（无 module-level `html_template` 依赖）。
- 解析/分类：`_parse_pair_strict`（label≤18/value≤80、无句读、排除 URL/协议误判）；card/stat/code/plain/heading 分类；代码行启发式 `_strong_code_line`/`_looks_like_code`；`_is_metric_paragraph` 识别主导指标；多段 plain 可转 card。
- 聚类/保真：合并碎片句（含行尾/续接标点与阅读顺序）；全宽低位结论带 callout；包含关系按面积降序仅 active parent 消费 children（嵌套不丢内容）；plain 垂直堆叠合并；标题按 identity 排除 heading atoms 并跳过 consumed heading（堆叠不重复）；标题归属 card/stat/code/plain（stat 旧 label 并入 note）；下方说明/日期卡归属；按行分组（窄标题行、heading group）；时间线判定（3–6 卡同值日期行）。
- 容量/降级/归档：stats dominant/时间线/cards/plain/mixed 分支；cards 按 `_split_pairs` 后 cap 6、溢出进 notes；`DesignValidationError` 时降级 bullets 并保留 label/value/note/context；超量 mixed 按行带压缩为 ≤6 条完整要点；所有 trimmed/overflow tail 追加 `overflow_notes` 并计入 `trimmed_units`/`overflow_units`；`archive_lines` 先 extra 后 raw_lines（行≤120/字符≤6000，raw 接近预算时 extra 仍保留）；`stats`/`warnings` 仅页号/固定码/计数，脱敏不含源正文/路径。

## 3. Part B2：content_outline 集成

- 抽取/去噪：`_iter_leaf_elements` 展平 group，`_prescan_units` 保留段落 geometry/size/bullet，构造跨页 `NoiseProfile`；正文经 `clean_slide_units` 清洗后再选标题/kicker；`_TextUnit` 携带 width/height/bullet_marked/paragraph_index。
- 映射/保真：`reconstruct_slide_body` 驱动正文 elements（cards/stat/timeline/bullets/text/callout）；body provenance targets 始终赋值（semantic elements 为空时回退 `elements[0:bullets]`）；role_hint 仅具体角色 cards/key-points/timeline 且无媒体/单主语义元素时生效；标题/kicker 支持上游 override；data 元素偏移在语义元素之后。
- 归档/统计：`SlideSpec.notes` 保留源 notes 并追加 `语义重构：...原文：`（skipped/duplicate 用 `_append_clean_archive_note`，overflow/trimmed tail 走 `SemanticSlide.archive_lines`，extra 优先且行≤120/字符≤6000）；`ContentOutlineResult` 新增 `semantic_warnings`/`semantic_stats` 且 `to_dict` 恒输出；provenance `slide_map[].semantic` 与顶层 `provenance.semantic` 聚合 source/kept/noise/duplicate/merged/overflow/trimmed/blocks，schema v1 / engine 1.2.0，脱敏不含源正文/路径。
- LLM 占位：`outline_from_pptx(..., semantic_llm=True, llm_backend=...)` 不调用后端、`llm` stats 全 0、记录固定 warning；无网络/LLM 依赖。

## 4. 验证

- `ruff check src tests`、`mypy src`、`pytest` 全绿：旧测试 1019 + 本步基础单元测试 6（`tests/test_aesth010_content_cleaning.py`，无 skip）= 1025。
- 覆盖：严格边缘带/重复页脚/高正文保留/skipped 原文 `raw_lines`；同 shape 去重与 KPI；数字 KPI/页码规则；列表标记/叙事 dash/大小写归一卷页重复；grapheme/ZWJ/keycap/flag/组合 mark 宽度与切分；换行宽度与 prefix/remainder 守恒；归档 extra 优先与行/字符预算。
- A2：追加 8 项单测（A1 6 + A2 8 = 14，合计 1033，无 skip）；另过 `pptforge doctor` 与 sample build，覆盖换行/span/slash/RI/URL/空白性质回归。
- B1：新增 11 项重建核心单测（`tests/test_aesth010_content_reconstruction.py`，无 skip，合计 1044），覆盖标题归属/stat note 前缀、stat+timeline 校验失败降级 bullets、mixed fallback note、嵌套 containment、cards split cap+溢出、堆叠标题、bullet/callout/stat context tail 归档、mixed/containment/row merge note 保留、归档预算 extra 优先与 `raw_lines` 近上限回归。
- B2：新增 5 项集成测试（`tests/test_aesth010_content_outline_semantics.py`，无 skip，合计 1049），覆盖合成 PPTX 去噪/聚合/cap/timeline/三风格渲染/脱敏/确定性、同 shape 去重+KPI 网格、小号 KPI 保留与数字归档、LLM 占位不调后端、provenance 回退 `elements[0:bullets]`；`ruff check`、`mypy src`、全量 `pytest`、`pptforge doctor`、sample build 与渲染回看通过。
