# AESTH-010a 内容层语义重构（确定性核心）

状态：v2.1-core（2026-12-26，基线 `main` `b27e110`）。实现：`content_outline.py`+新增 `content_semantics.py`；测试：`tests/test_aesth010_content_reconstruction.py`。不改 STYLE-002/html_template/CLI/adapters/critics/C0/依赖。本核心离线：不导入 `roles.llm`/不读端点 env/不发网络；`semantic_llm`/`llm_backend` 为占位（True 忽略+warning，`llm` stats 全 0）；LLM 路径在 stacked Part 2。

## 1. 去噪与归档
- 严格边缘带：`0<height<=0.45in`、`0<size<=12pt` 且 `top/H<=0.13`/`bottom/H>=0.87`/`top/H>=0.82`；几何缺失/高正文框不算。
- `repeated_header_footer` 需跨 ≥max(2,ceil(N×0.5)) 页严格边缘带；`page_number`/`isolated_number` 仅严格边缘带（isolated 另含前导零；页序等值须严格边缘带，不按 size blanket 删）；`decorative_symbol` 仅无字词/代码符号。跨 shape KPI 保留，同 shape 去重计数。
- 所有 skipped unit 原文无条件入 `raw_lines`；无 body/cover/section early-return cleaning 有移除/去重即写 notes `原文：`；列表标记归一；标题排除纯指标。

## 2. 聚类与保真
- card/stat/code/plain 分类；stat 旧 label 标题归属时并入 note；plain 任意段数可转 card；标题按 identity 排除 heading atoms 并跳过 consumed heading（堆叠不重复）；包含关系按面积降序、跳过 consumed outer、仅 active parent 消费 children（嵌套不丢内容）。
- 合并碎片句/下方说明/时间线明细/卡片 rows；输出 cards/stat/timeline/bullets/text + callout；role_hint 仅具体角色 `cards/key-points/timeline` 采用，`content` 回落既有分类（单卡页保持 `role=cards`）。
- 可见文本不生成 `…`：按显示宽度（CJK=2,ASCII=1）取完整分句，括号/引号内不切分；行尾 `/` 仅当下一行前插后 ≤limit 才迁移；不可断超长单元用 `_bounded_grapheme_prefix` 有界前缀（余下归档）；保持前缀顺序。

## 3. 容量、降级、统计
- `MAX_PAGE_BLOCKS=6`、`MAX_CARDS=6`、`MAX_BULLETS=4`（避免 Swiss 5 条回退多列）、`MAX_ITEM_CHARS=300`、`MAX_TITLE_CHARS=120`；卡片值每行 ≤26（≥5 卡 2 行、≤4 卡 3 行），label ≤18，要点 ≤52–86，时间线值 ≤60，stat label ≤70/text ≤80/note >24 用 `_trim_to_width` 保留 ≤24 前缀可见、尾入 notes 归档（不整条清空），callout ≤60。
- cards `_split_pairs` 后 cap `MAX_CARDS`、溢出入 notes、用 split 后 pair 数算行预算；仅真校验失败/混合才 fallback bullets。stat/timeline/mixed 降级 bullets 通过 `_atom_bullet_text`/`_pair_bullet_text` 保留 label/value/note；containment 子 atom note 与 narrow-row 合并成员 note 均汇总保留；stat fallback 含 context `element_text`，强制 `compressed/needs_archive`。
- 有界前缀余文归档：`_trim_items_budget`/`_fallback_bullet_items`/callout tail/stat context tail 均把 tail 追加 `overflow_notes`，并计入 `trimmed_units`/`overflow_units`；`_extract_archive_lines` 先保留 extra 再补 raw_lines（行/字符预算内优先保留被裁内容），避免 raw_lines 接近上限挤掉 extra。
- provenance：body units 的 targets 始终赋值；semantic elements 为空时 fallback `elements[0:bullets]`，不丢映射。
- 占位回归：`outline_from_pptx(..., semantic_llm=True, llm_backend=...)` 不调用后端、`llm` stats 全 0 并记录固定 warning；`semantic_stats`/`provenance.semantic` 含 aggregate `source_units/kept_units`、`noise_skipped`、`duplicate_units`、`merged_units`、`overflow_units`、`trimmed_units`、`blocks`、`llm`（全 0）；`semantic_warnings` 仅页号/code/计数；`to_dict()` 恒输出 `semantic_warnings` list + `semantic_stats` dict（schema v1，engine 1.2.0）。

## 4. 验收与指标
- 归档预算回归：`raw_lines` 接近 120 行/6000 字上限时，`extra`（溢出/截断 tail）仍优先保留并进入 `archive_lines`。
- 核心回归（合成 PPTX 无 skip）：去噪/聚类/容量/notes/三风格/确定性/隐私；去重+KPI；严格边缘带；标题归属；小号 KPI/数字归档；fallback context/note；嵌套 containment；cards split cap+溢出；堆叠标题不重复。私有稿 v3 本地实测：14 页、主块 max6（总 62 vs 292）、三风格 gates 全 true/0 issues、可见 `…`=0、297/297 行+38/38 数字+193/193 术语保留。
- 限制：不重建图形连线；最窄布局细节归档 notes；封面/色块属 STYLE-002；LLM 在 Part 2。
