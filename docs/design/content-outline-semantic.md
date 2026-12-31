# AESTH-010a Part A1：内容清洗 / 文本宽度 / 归档原语

状态：2026-12-28，基于 `main` `a5e284a6`（确定性核心拆分 A1；仅新增独立基础模块与单测，不改 `content_outline.py`/旧 tests/C0/依赖/CLI/html_template）。A2 将在本模块追加卡片拟合/预算/fallback helper；Part B/C 再做聚类重建与 `content_outline.py` 集成；LLM 路径仍留待单独 PR。本模块完全离线，不导入 `roles.llm`、不读端点 env、不发网络。

## 1. 本步内容

- 数据模型：`SemanticUnit`、`NoiseProfile`（`repeated_counts` 为 `MappingProxyType` 只读、实例不可哈希）、`CleanedSlide`。
- 去噪清洗 `build_noise_profile` / `clean_slide_units`：
  - 严格边缘带：`0<height<=0.45in`、`0<size<=12pt` 且 `top/H<=0.13`/`bottom/H>=0.87`/`top/H>=0.82`；缺失几何/高正文框不算。
  - 共享 `_strip_list_markers`：bullet 符号与安全 ASCII `-/*` 列表标记剥离；`—`/`–` 及数字/百分比开头 dash 作为叙事破折号保留；先 strip marker 再做 repeated/page/isolated/decorative 判定。
  - 跨页重复与 lookup 统一 `_compact`（NFKC+casefold+去空白）；`page_number`（含 40–99 短数字）仅严格边缘带丢弃；`isolated_number` 仅严格边缘带/前导零；同 shape 去重（跨 shape KPI 保留）；仅 skipped 原文入 `raw_lines`（kept 不入）。
- 文本宽度 `_grapheme_clusters` / `_cluster_width` / `_display_width`：按 grapheme cluster 计宽（换行 `_NEWLINE_DISPLAY_WIDTH=2`；CJK=2、ASCII=1；combining/format/VS/skin-tone=0；RI/emoji/keycap(含 U+20E3)/VS16/ZWJ cluster=2）。
- 前缀/切分 `_split_long_text`（单次 cluster 扫描 O(N)，keycap/ZWJ/组合 mark 不拆散）、`_split_top_level`（括号/成对引号保护；未成对 ASCII/弯开引号按字面；apostrophe contraction 保护）、`_bounded_grapheme_prefix`（char_mode 原子保留超限首 cluster）、`_complete_prefix` / `_trim_to_width`（完整分句/短语优先、无机械 `…`、`limit<=0` 返回 `('',text)`、剥离分隔符/边界空白并入 remainder、`visible+remainder` 保守恒、前缀顺序不重排）。
- 归档 `_extract_archive_lines`（先 extra 后 raw_lines；行≤120/字符≤6000；超长行按 grapheme 前缀入剩余预算）、`_semantic_warning_lines`（安全计数与 code 清洗，不含源正文/路径）。

## 2. 验证

- `ruff check src tests`、`mypy src`、`pytest` 全绿：旧测试 1019 + 本步基础单元测试 6（`tests/test_aesth010_content_cleaning.py`，无 skip）= 1025。
- 覆盖：严格边缘带/重复页脚/高正文保留/skipped 原文 `raw_lines`；同 shape 去重与 KPI；数字 KPI/页码规则；列表标记/叙事 dash/大小写归一卷页重复；grapheme/ZWJ/keycap/flag/组合 mark 宽度与切分；换行宽度与 prefix/remainder 守恒；归档 extra 优先与行/字符预算。
- A2a/b：14 函数，全量 1061 passed；拟合/配对/预算/fallback 导出 public API，B1/B2 接重建；保边界空白/span 平衡/引号/inch。
- B2a/b：正文语义映射、notes 归档、语义统计/脱敏、LLM 占位与回归；集成 5 项，全量 1079 passed。
- Part C + v4fix：全量源行归档/来源 fallback/三风格隐私（8 项回归）；v4 布局修复（timeline/标题/cover 面板/editorial 4 bullets 双栏，4 项回归）；全量 1094 passed。
- 010c-1：可见摘要优先分句/标点/词边界、不切数字千分位/英文术语；完整原文仍在 notes/archive；全量 1097 passed。
- 010c-2：默认离线 opt-in LLM 精炼（`semantic_refine=True` + 注入 backend；`semantic_llm=True` 旧占位兼容并告警 AESTH-010b，双 True 时 semantic_refine 优先；CJK/notes grounding、prompt UNTRUSTED 隔离与超时、block/item 统计分离、element_units 分区、notes 总限 800、原标题/kicker 归档）；新增 9 项回归，全量 1107 passed。
