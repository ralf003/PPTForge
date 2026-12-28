# AESTH-010a Part A：内容清洗 / 文本宽度 / 拟合预算 / 归档

状态：2026-12-28，基于 `main` `61f7cf91`（A1 清洗/宽度/归档已合；A2 追加拟合/卡片/预算/fallback 与回归；不改 `content_outline.py`/旧 tests/C0/依赖/CLI/html_template；纯离线，Part B/C 与 LLM 另 PR）。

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

## 2. 验证

- `ruff check src tests`、`mypy src`、`pytest` 全绿：旧测试 1019 + 本步基础单元测试 6（`tests/test_aesth010_content_cleaning.py`，无 skip）= 1025。
- 覆盖：严格边缘带/重复页脚/高正文保留/skipped 原文 `raw_lines`；同 shape 去重与 KPI；数字 KPI/页码规则；列表标记/叙事 dash/大小写归一卷页重复；grapheme/ZWJ/keycap/flag/组合 mark 宽度与切分；换行宽度与 prefix/remainder 守恒；归档 extra 优先与行/字符预算。
- A2：追加 8 项单测（A1 6 + A2 8 = 14，合计 1033，无 skip）；另过 `pptforge doctor` 与 sample build，覆盖换行/span/slash/RI/URL/空白性质回归。
