# AESTH-008：redesign 质量标定与真实样例复验

- 日期：2026-12-26
- 分支：`agent/aesth008-redesign-quality-20261226-1530`
- 基线：`origin/main` `c002e4e`（AESTH-007b redesign CLI / STYLE-002 / AESTH-005b/006/007a 已合）
- 范围：`src/pptforge/design/html_template.py`、`src/pptforge/design/redesign.py`、`src/pptforge/cli.py`、`tests/test_aesth008_redesign_quality.py`、`docs/design/redesign-{pipeline,quality-calibration}.md`
- 不变量：不改 `gates/visual.py` 阈值/分档、不改 adapters/editability/critics 核心、不新增依赖、不改模板注入机制、不改旧测试、不提交私有资产/产物。

## 1. 问题复现（基线 `c002e4e`，主会话真实发现）

1. 真实 14 页私有稿跑 `pptforge redesign --style swiss --preview` 生成 **31 页**：固定网格在 34/31 条要点页溢出 → `_OVERLAP_RETRY_LIMITS=(12,8)` 按 12 条硬拆，14→31 过度翻页（文本/notes 未丢但页数异常）。
2. editorial/swiss/doc 视觉门 `ok=False`（`quality.ok=True`、`status=passed`、CLI rc=0 且打印“质量门通过”）：视觉告警被标非阻断，构成“视觉不合格却宣称通过”。
3. 私有稿 warnings 195 条（189 个源非文本装饰形状 `unsupported`，其中 `decoration_not_preserved=109` + `unsupported_shape=80`；另有转换/视觉提示），CLI 只报总数。
4. `design-review` verdict=needs_human、score=100（离线 heuristic 无 VLM/人工）；不能伪报 pass。
5. `--template` 仅 provenance/limitations，未注入母版/主题；本卡不改机制、不声称已套用。

## 2. 修复与标定原则

### 2.1 视觉门阈值：不变，按角色分档，不靠放宽过门

`gates/visual.py` 既有分档保持原样（旧测试与文档兼容）：

| 角色 | 墨迹下限 | 最大空白块上限 | 说明 |
| --- | --- | --- | --- |
| content | 15% | 28% | 内容页；低于阈值仍判空页/大面积留白 |
| cover | 2% | 72% | 封面留白是设计意图 |
| section | 2% | 70% | 章节页留白是设计意图（`_visual_roles` 把 section 单独映射） |
| summary | 2% | 60% | 结语页留白是设计意图 |

- 深底满版页（背景亮度<90 且占比>45%）沿用既有豁免：只判“有无文字”（ink≥1%），不判留白（technical 深底样式依赖此防假红规则）。
- `agenda`/`key-points` 等非 cover/section/summary 角色按 content 阈值处理，未为任何角色新增放宽档位。
- 空白 PNG 对 content/section/cover 全部失败；稀疏 10% 墨迹条带图 content 失败而 section 通过（验证角色分档与阈值未被放宽，见新测试）。

### 2.2 视觉门语义：`--preview` 时作为阻断硬门

- `report.quality.visual.blocking=true`；`quality.blocking_gates` 在 `--preview` 时追加 `"visual"`；`preview.visual` 同步。
- 视觉门未通过 → `redesign_source` 抛 `RedesignError(code="quality_gate_failed")`（在写 report/交付包之前）；CLI rc=2、stderr `错误：`、stdout 为空、不产生新交付、不覆盖已有 `--out`/`--report`；CLI 不再打印“质量门通过”。
- 未使用 `--preview`：`visual.status="not_run"`、`blocking=false`，`quality.ok/status=passed` 只代表已执行的硬门通过。
- 防御层：CLI 打印成功前再次检查 `--preview` + `visual.ok is True`，不满足返回 rc=2。

### 2.3 用布局修复稀疏/空白，而非改阈值

针对真实失败页逐类修复（均为原生可编辑文本/形状）：

| 场景 | 基线问题 | AESTH-008 布局 |
| --- | --- | --- |
| swiss 密集要点（>12 条） | 固定三栏均分行高，34 条时 body_h≈1px 导致重叠→12 条硬拆→14→31 页 | 自适应多栏流式：按估算高度在 3/4/5 栏中选，字号 36→26px 逐档拟合；编号与正文横向并列；列顶细线 + 列间竖线形成网格（同时满足 critic 对图形/结构页的 diagram 密度倍率语义）；不触发续页 |
| editorial 密集要点（>12 条） | 固定 17 行均分，10% 空白/墨迹贴线，长条在原生侧扩宽易重叠 | 2 栏流式 + 实心强调色编号块（46×40）+ 列内均衡分栏；按原生换行阈值预留宽度安全边距（避免 1.5×/1.6× 扩宽区间），长条正确换行 |
| swiss 稀疏要点（<=6 条） | 3 栏卡片网格大量留白（最大空白 32–59%、墨迹 8–15%） | 全宽编号行：强调色编号块（承载编号）+ 顶部细线；短句按单行安全宽度拟合大字号，长句回退多行 fit 并用 `fit_height` 按真实换行计算 body_h（`line_height=1.3`，不超 inner_h；极端仍放不下时回退 3 栏网格避免溢出）；行内垂直居中 |
| swiss section 章节页 | 仅左上大号数字+标题，右下大面积空白（第 12 页空白 71.4% 卡线） | 标题（左 62%）用多行 `fit` + `fit_height(max_h=260)` 按实际换行高度设框（短标题走单行安全拟合）；右侧实心强调色章节号面板（右 38%，白色大号编号，居中对齐），保持“章节页只保留序号/标题/范围”的语义内容，无装饰图形 |
| 单文本页（statement） | 文本固定在内容区顶部 18pt 字号，底部空白 45–59%、墨迹 5–11% | 实心 statement 面板（swiss 强调色/editorial 深墨色/technical panel+边框）垂直居中，正文按显式段落逐行拟合大字号（48→26px），面板最小高度 56% 内容区；面板承载原文，不加伪内容 |
| 原生折行/扩宽不一致 | HTML 估算换行与 `html_native` 单行扩宽阈值（非 YaHei 字体栈 `single_wrap=1.5×`，`reflow=1.6×`）不一致导致文本框被扩宽越界/重叠解析器移动缩小 | 稀疏行正文与 statement 采用“单行安全宽度”拟合（`width*0.94` 内并留 8–14% 余量）；密集流式为编号与正文留出扩宽余量（编号 42px + 间隔 24px，抵消 converter +16px 扩宽）；editorial 正文列宽预留 32px 安全边距 |

### 2.4 warnings 分类与评审/advisory 边界

- `report.warnings` 与 `content.unsupported` 保持全量结构化记录；新增 `report.warnings_summary`：
  - `total` 与 `report.warnings` 等长；
  - `unsupported = {total, by_reason, by_source_kind, note}`（私有稿：189 = decoration_not_preserved 109 + unsupported_shape 80，source_kind=other）；
  - `conversion_warning_count`、`adaptation_count`、`visual_issue_count`、`design_notice_count`。
- CLI 只打印分类汇总（如“未映射源元素 189（decoration_not_preserved=109, unsupported_shape=80）”），不逐条倾倒；不根据 warning 数量声称文字保真——正文/数字/notes 由 adapter 门与 editability 门校验。
- design-review：离线 HeuristicCritic 无 VLM/人工，verdict 保持 `needs_human`，不伪报 pass、不阻断硬门；超密页通过引入真实列网格细线满足既有 `diagram_min_primitives=4 → density_multiplier=4` 规则，从而在 14 页单页容纳 34 条要点时不再被 300 字/14 元素常规阈值误判为布局失败（review needs_human 100.0）；文档输入仍保留少量 `HIER003` advisory（层级比略低），分数 94.6–98.2、verdict=needs_human。

## 3. 真实样例 v2 复验（本地 `/home/10053917/PPTForge_demo/redesign-v2`，不入库）

环境：干净 venv `/home/10053917/civenv-aesth008`（`uv venv` + `uv pip install -e '.[dev]'`），命令均为
`pptforge redesign <src> --style <style> --out <dir> --preview`，宽画布 20×11.25in，dpi=110。

| 稿件 | 页数 v1→v2 | visual v1→v2 | 墨迹范围 | 最大空白 | native / 可编辑 | notes | min_font_pt | review | warnings 分类 |
| --- | --- | --- | --- | --- | --- | --- | --- | --- | --- |
| 私有稿 swiss | 31→**14** | issues 13→**0（硬门通过）** | 19.2%–34.2% | 29.7%（cover） | 1.0 / 1.0 | 14/14 | 19.32 | needs_human 100.0 | 194 = unsupported 189（理由 109/80）+ conv 5 |
| 私有稿 editorial | 14→14 | issues 1→**0** | 15.7%–28.4% | 23.6% | 1.0 / 1.0 | 14/14 | 19.5 | needs_human 100.0 | 193 = unsupported 189 + conv 4 |
| 私有稿 technical | 14→14 | issues 0→**0** | 9.7%–25.6% | 31.7%（深底豁免） | 1.0 / 1.0 | 14/14 | 17.94 | needs_human 100.0 | 193 = unsupported 189 + conv 4 |
| doc-md（AIOps 报告）swiss | —→14 | **0** | 19.9%–38.2% | 34.2% | 1.0 / 1.0 | 14/14 | 20.25 | needs_human 98.2（HIER003×1） | 3（conv） |
| doc-txt（制造升级说明）swiss | —→15 | **0** | 15.9%–39.5% | 27.6% | 1.0 / 1.0 | 15/15 | 21.0 | needs_human 94.6（HIER003×3） | 3（conv） |
| doc-docx（季度复盘）swiss | —→11 | **0** | 15.9%–40.5% | 26.3% | 1.0 / 1.0 | 11/11 | 20.25 | needs_human 96.4（HIER003×2） | 3（conv） |
| doc-pdf（数据治理说明）swiss | —→13 | **0** | 16.8%–33.8% | 26.9% | 1.0 / 1.0 | 13/13 | 21.0 | needs_human 94.6（HIER003×3） | 3（conv） |

- 所有 7 稿：`status=passed`、`quality.ok=true`、`quality.visual.ok=true`、`quality.visual.blocking=true`、`blocking_gates` 含 `visual`、static/OOXML/semantic/policy/editability 全过、native_ratio=1.0、editable_text_ratio=1.0、字体均为 Microsoft YaHei、notes 全页覆盖、源文件只读 sha 不变。
- 私有稿 3 风格均保持 14 页（未触发 `_paginate_dense_bullets`，`adaptations=[]`），无丢字：v2 文本与 notes 全量保留（semantic/editability 门 + 直接 34/31 条合成大纲转换测试）。
- contact sheet/逐页 PNG 位于本地交付目录（`preview/slide-N.png`、`contact-sheet.png`）；人工回看：swiss 密集页三栏网格无重叠、section 章节页右置蓝色编号面板、doc 稀疏页编号块+单行大字无压线、statement 蓝底白字面板居中不溢出。
- 残余 honest 边界：
  1. 私有稿源 189 个非文本装饰形状未映射，分类记录于 `content.unsupported`/`warnings_summary`；不声称恢复了装饰形状或原母版外观。
  2. 未在 PowerPoint 桌面端核验；字体仅写 OOXML 名称（Microsoft YaHei 体系），预览依赖本机 LibreOffice/pdftoppm。
  3. `--template`/源稿品牌仍只做 provenance/limitations，未注入母版/主题/字体。
  4. 文档输入剩余 `HIER003` advisory（外层标题/正文比低于 swiss 1.35 下限），verdict 仍 needs_human，非硬门失败；AESTH-008 review 修复后 advisory 条数/分数为 doc-md 98.2×1、doc-txt 94.6×3、doc-docx 96.4×2、doc-pdf 94.6×3。
  5. 私有稿 swiss/editorial/technical 在原生转换中仍有少量文本框自动微调（moves/shrunk>0，shrunk 私有 swiss=5、editorial=9、technical=31），但 static/editability 门通过且实际渲染无重叠；`min_font_pt` 最低 17.94pt（technical），均高于 13pt 下限。

## 4. 自动化验证（干净 venv）

```bash
/home/10053917/civenv-aesth008/bin/ruff check src tests
/home/10053917/civenv-aesth008/bin/mypy src
/home/10053917/civenv-aesth008/bin/pytest
```

`tests/test_aesth008_redesign_quality.py`（10 项，无 skip，不改旧测试）覆盖：
1. 分页容量/均衡分块（34→17+17、30→10+10+10）、文本/notes/字段全保留；
2. 合成 34+31 条密集大纲 swiss 直接转换：页数不膨胀、static/ooxml/semantic/policy/editability 全过、文本全在、notes 保留；
3. 视觉门角色阈值（content/section/cover/summary 精确值）与空页失败、稀疏条带仅 section 通过；
4. `--preview` 视觉失败阻断（CLI rc=2/无 stdout/不创建 out/不覆盖已有交付/不产生 preview 假产物/库调用抛 `quality_gate_failed`）；
5. 视觉通过时 `blocking_gates` 含 visual 且 CLI 明示“渲染视觉门通过”；
6. statement/section/稀疏编号块布局 snapshot 几何与 HTML 角色标记；
7. 三风格合成文档端到端：native/editable=1.0、notes、门禁、warnings_summary 分类、确定性、脱敏、源只读；
8. 未知风格/非法画布/缺失源等错误：rc/异常且无残留；
9. swiss 稀疏长条目按真实换行设置 body_h、不溢出内框（snapshot + 原生 static/editability 通过）；
10. swiss 长 section title 多行 fit + `fit_height(max_h=260)`、不越界且原生门通过。
