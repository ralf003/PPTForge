# AESTH-010a 内容层语义重构 — Part A：清洗 / 文本宽度 / 归档基础原语

状态：2026-12-28，基于 `main` `884ee9d7`（AESTH-010a 确定性核心拆分第 1 步；仅新增独立基础模块与单元测试，不改 `content_outline.py`、旧 tests、C0/依赖/CLI/html_template）。后续拆分：B 在该模块增加空间聚类/重建（`reconstruct_slide_body`），C 将 `content_outline.py` 集成与集成回归接入；LLM opt-in 路径仍保留在 Part 2 分支单独 PR。本模块完全离线，不导入 `roles.llm`、不读端点 env、不发网络。

## 1. 模块边界与公共原语

- 数据模型：`SemanticUnit`（逐段落文本 + 源 shape 几何/字号/bullet 标记）、`NoiseProfile`（跨页重复边缘文本集合）、`CleanedSlide`（kept/skipped_counts/duplicate_count/raw_lines）。
- 去噪清洗 `build_noise_profile` / `clean_slide_units`：
  - 严格边缘带：`0<height<=0.45in` 且 `0<size<=12pt` 且 `top/H<=0.13`、`bottom/H>=0.87` 或 `top/H>=0.82`；几何缺失（`top>=1e8`）或正常高正文框不算。
  - `repeated_header_footer` 需跨 ≥max(2,ceil(N×0.5)) 页严格边缘带；`page_number`（`NN`、`NN/N`、`第N页`、`page N`、任意 1–3 位短数字如 45）仅严格边缘带丢弃；`isolated_number` 仅严格边缘带/前导零跳过（不按 `size<=14pt` blanket 删除）；`decorative_symbol` 仅无字词/代码符号。跨 shape 重复 KPI 保留，同 shape 归一重复去重并计数。
  - 先归一剥离列表标记（如 `• 12`/`· 03` 再判页码/孤立数字，跳过原文入 `raw_lines`）；跨页重复与 lookup 共享 `_strip_list_markers` + `_compact`（NFKC+casefold+去空白）规范化；`NoiseProfile.repeated_counts` 为 MappingProxyType 只读（实例不可哈希）；叙事破折号 `—`/`–` 及数字开头 dash 保留不剥离；任何 skipped/trimmed/overflow 原文入 `raw_lines`（kept units 不入 `raw_lines`，避免后续 notes 重复归档/耗预算）。
- 文本宽度/预算 `_display_width` / `_complete_prefix` / `_fit_card_value` / `_fit_card_pairs` / `_trim_pair_budget` / `_trim_items_budget`：
  - 按 grapheme cluster 计宽（换行固定 `_NEWLINE_DISPLAY_WIDTH=2`；CJK/全角=2、ASCII=1，combining/format/VS/skin-tone 宽 0，emoji/flag/keycap/ZWJ cluster 宽 2；`_grapheme_clusters` 合并 Mn/Me marks 含 U+20E3）；完整分句/短语优先，括号/合理成对引号内不切分（ASCII apostrophe contraction 如 Don't 不作引号起始；未成对 ASCII/弯开引号按字面不抑制分句切分）；内容符号 `+＋&·` 永远保留，真正分句分隔符剥离时并入 remainder，`visible+remainder` 内容守恒（保留边界换行/空白/分隔符并入 remainder）；行尾 `/` 仅当下一行前插后 ≤limit 才迁移；不可断超长单元用 `_bounded_grapheme_prefix` 有界前缀（余下返回归档，不生成机械 `…`）；保持前缀顺序，不用后续 clause 替换已选前缀。
  - 常量：`MAX_BULLETS=4`、`MAX_ITEM_CHARS=300`、`MAX_CALLOUT_CHARS=360`；卡片值每行 ≤26（≥5 卡 2 行、≤4 卡 3 行）、label ≤18、要点按数量 ≤52–86（单要点例外 ≤150）、时间线值 ≤60、stat label ≤70/text ≤80/note >24 用 `_trim_to_width` 保留 ≤24 前缀可见、尾入归档、callout ≤60；超长单元优先填满当前行剩余宽度（有界 grapheme 前缀），产生 tail 即停止后续可见追加并保持前缀阅读顺序。
  - 所有 tail（note/value/label/item）与 `_fallback_bullet_items` 均通过 `trimmed_notes`/`overflow_notes` 返回，便于后续 notes 归档。
- 归档 `_extract_archive_lines` / `archive_lines_from_raw`：先消费 `extra`（溢出/截断 tail）再补 `raw_lines`，行数 ≤120、字符 ≤6000，避免 raw_lines 接近上限时挤掉最该保留的 extra；`_semantic_warning_lines` 只输出页号/固定 code/计数（无源正文/路径）。

## 2. 本步验证（干净 venv `civenv-aesth010`）

- `ruff check src tests`、`mypy src`、`pytest` 全绿：旧测试 1019 + 新增基础单元测试 12（`tests/test_aesth010_content_cleaning.py`，无 skip）= 1031。
- 覆盖：严格边缘带/重复页脚/高正文保留/仅 skipped 原文入 `raw_lines`；同 shape 去重与跨 shape KPI；小号 KPI/页序等值/边带高框/40–99 页码数字规则与真页码归档；显示宽度有界前缀（无 `…`，纯标点前缀也受 limit 约束）、卡片行宽/斜杠迁移/前缀顺序/超长值填满当前行剩余宽度且 tail 即 stop；grapheme/ZWJ/组合 mark 安全切分，flag/keycap/VS16/ZWJ emoji 宽 2；归档超长行按 grapheme 前缀入剩余预算；pair 丢弃时存活侧进 trimmed_notes；warning code sanitize + 安全计数；`• 12`/`· 03` 先去列表标记再判页码/孤立数字；跨页重复大小写/NFKC 归一；预算不复活超长原文。note 前缀与 tail 归档、bullet/兜底 tail 归档；归档行/字符预算下 extra 优先。
- 后续 PR B/C 将保持本原语行为不变，仅增补聚类重建与 `content_outline.py` 集成；完整行为与 1036 tests 覆盖由 A+B+C 合计等价承接（本步 Part A 单独 1031 tests）。
