# AESTH-010a 内容层语义重构 Part A：清洗 / 文本宽度 / 拟合预算 / 归档

状态：2026-12-28，基于 `main` `61f7cf91`（A1 已合清洗/宽度/归档；A2 追加拟合/卡片/预算/fallback helpers 与回归；不改 `content_outline.py`/旧 tests/C0/依赖/CLI/html_template）。完全离线，后续 Part B/C 做聚类重建与集成，LLM 另 PR。

## 1. 本步内容

- 清洗：严格边缘带（height≤0.45in、size≤12pt、顶/底带）重复页眉页脚；共享 `_strip_list_markers` 先剥列表标记再判 repeated/page/isolated/decorative（叙事 `—/–` 与数字开头 dash 保留）；`_compact` 统一归一；`page_number` 含 40–99 仅严格边缘带；同 shape 去重、跨 shape KPI 保留；仅 skipped 原文入 `raw_lines`。
- 宽度：按 grapheme cluster 计宽（换行 `_NEWLINE_DISPLAY_WIDTH=2`；CJK=2、ASCII=1；combining/format/VS/skin-tone=0；RI/emoji/keycap/VS16/ZWJ=2，Mn/Me marks 并入 cluster）。
- 切分/前缀：`_split_long_text` O(N) 单簇扫描、纯空白返回 `[]`；`_split_top_level` 括号/成对引号保护（未成对引号按字面、apostrophe 保护）；`_bounded_grapheme_prefix` char_mode 原子保留首 cluster；`_complete_prefix` 完整分句优先、无 `…`、`limit<=0` 返回 `('',text)`、边界空白/分隔符并入 remainder、守恒且前缀不重排。
- 拟合/预算（A2）：`_expand_complete_units`/`_split_ws_chunks` 守恒 `\n`/空格 boundary；`_fit_card_value` 每行≤limit、超长单元先填当前行、tail 即 stop、不合成空格、引号/括号 span 平衡才移句末 tail、remainder 不 blanket strip、`max_lines<=0` 返回 `('',text)`；`_fit_card_pairs`/`_trim_pair_budget`/`_trim_items_budget` 尾部与裁剪余文入 trimmed_notes、one-sided 输入不变时保留原对象、仍单侧则 drop+计 trimmed+存活侧归档；`_fallback_bullet_items`/`_pair_bullet_text` 保 label/value/note；`LabelValue` 延迟导入且 `_new_label_value` 直接返回合法 LabelValue 不吞校验错误。
- 归档/警告：`_extract_archive_lines` 先 extra 后 raw（行≤120/字符≤6000；超长行 grapheme 前缀入预算；remaining≤0 break 返回 tuple；截断后 key 去重）；`_safe_int` 捕 TypeError/ValueError/OverflowError；`_semantic_warning_lines` 清洗 code/安全计数/无源正文；公开 `archive_lines_from_raw`/`semantic_warning_lines`。

## 2. 验证

- `ruff check src tests`、`mypy src`、`pytest` 全绿：旧测试 1019 + 基础单元测试 13（`tests/test_aesth010_content_cleaning.py`，无 skip）= 1032（A1 6 + A2 7）。
- 覆盖：清洗/edge/噪声/去重/数字/标记/dash/compact/warnings；grapheme/flag/keycap/newline/守恒/引号/长切分；卡片/预算/one-sided/tail/fallback/边界；归档预算/extra/超长前缀/early-exit；默认常量。
