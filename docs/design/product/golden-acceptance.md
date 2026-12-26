# Golden 验收：设计先行新路线（旧规则化 optimize 已否决/冻结）

状态（2026-12-26，DOC-005，基线 `origin/main` `390cab3`）：**旧规则化 optimize 验收路线已被用户否决并冻结（RF-027 PR #153 CLOSED；DOC-003 PR #155 CLOSED）；旧 Golden A/B 均尚未通过；设计先行新路线已有 AESTH-007b/008 本地 redesign-v2 技术证据（7 稿 rc=0、visual 0 issues、native/edit=1.0、notes 全页、heuristic `needs_human`），但正式 Golden A/B 尚未通过——人工盲评 0 份（目标 ≥4/5“可直接交付或小改”）。**
基线事实：GEN-001..005、RF-018/023/024/026、AESTH-001/002/003/004/005a/005b/006a/006b/007a/007b/008、STYLE-002、DOC-004、C0 #156（`9919e88`）已合并；`AESTH-005b` #166 `8218b48`、`AESTH-007a` #169 `0352c4b`、`AESTH-007b` #170 `c002e4e`、`AESTH-008` #171 `390cab3`、`DOC-004` #168 `63e37e7`、`STYLE-002` #167 `cd8b7c1`；**AESTH-009 模板/源品牌注入 pending/new**（`--template` 当前仅 provenance/limitations）；#149 draft 未合并（上游 collector 401 issue #1297）。
关联：`docs/design/product/README.md`、`requirements.md`、`solution-design.md`、`delivery-plan.md`、`docs/status.md`、`docs/design/redesign-pipeline.md`、`docs/design/redesign-quality-calibration.md`。

> 诚实声明：本文件只把 **当前 main 已具备** 的能力写成可用命令；本地私有 spike 与 `redesign-v2` 只记录脱敏指标（不含私有稿原文、截图或本机绝对路径），不把语料、本地 spike、旧规则化 optimize 结果或旧管线证据当作正式验收通过。视觉审美最终保留人工盲评/签收位。

## 1. 验收结论与路线取代关系

| 验收对象 | 当前结论 | 说明 |
| --- | --- | --- |
| 旧 Golden A（Refine 规则化 optimize） | **已否决/冻结，尚未通过** | 用户否决旧规则化 optimize（RF-027 #153 CLOSED；DOC-003 #155 CLOSED）；旧语料/基线仅作历史留档（§6/§9），不再作为交付主线或通过依据 |
| 旧 Golden B（文档素材生成老管线） | **老管线技术证据保留，非正式验收，待新路线复验** | GEN-001..005 已合并并可用；GEN-005 live 评测已执行（生产 generate 0/4、诊断 2/4、规则 fallback 4/4），不构成 Golden B 通过（§7） |
| 设计先行新路线（技术证据） | **本地 redesign-v2 7 稿技术闭环通过；非正式验收** | AESTH-007b/008：真实私有稿 × swiss/editorial/technical + 4 份源文档 × swiss，全部 rc=0、`quality.ok=true`、visual 0 issues（阻断门）、native_ratio=1.0、editable_text_ratio=1.0、notes 全页、`design-review` verdict `needs_human`（私有 100.0，文档 94.6–98.2；离线 heuristic，无 VLM/人工）（§2） |
| 设计先行新路线（正式 Golden A/B） | **尚未通过** | **人工盲评 0 份**（目标 ≥4/5“可直接交付或小改”）；AESTH-009 模板/源品牌注入未完成（`--template` 仅 provenance/limitations）；标准 13.333×7.5in 密集页仍有字号/溢出限制，`wide` 20×11.25in 为当前合格主交付画布；默认 profile 未定稿；PowerPoint 桌面端未核验；真实 VLM 视觉评审/校准未完成（§3） |

## 2. 设计先行新路线技术证据（本地，私有稿未入库）

本地测试只记录通用指标；私有稿、渲染 PNG、报告与路径均未入库，仓库不含任何私有原文/截图/本机绝对路径。以下证据**不等于**正式 Golden 通过或人工签收。

- **OSS-001 PPT Master**：最终只作参考/受控借鉴，未引入代码或依赖。
- **OSS-002 HTML 设计方向**：本地生成 3 风格 × 14 页 HTML 参考稿（产物未入库），用于验证 editorial / swiss / technical 三方向与后续通用 HTML 模板引擎（STYLE-002）。
- **OSS-003 SlideForge 原生适配器**：P0 方案落为 AESTH-003（受控 vendor MIT SlideForge `pptx_kit.py` 单文件，保留 LICENSE/NOTICE，未引入 AGPL 组件）。
- **NATIVE-001 / INTEG-001 / INTEG-002（native v1→v2→v3）**：在同一批本地真实私有稿（未入库）上迭代，只记指标：

| 阶段 | 本地证据（脱敏指标，未入库） | 结论 / 边界 |
| --- | --- | --- |
| **v1 / NATIVE-001** | 已入库设计文档记录的蓝图重建：B 669/669 原生、C 1317/1318 原生（99.92%，1 张 raster 图片）；heuristic 基线 review B 64.0 / C 45.2（fail，含 LAYOUT004/DENSITY001/SLOP/VISUAL/HIER 误报）；A 方向尚未纳入 | 暴露显式字体/富文本/斜体/字距、`roundRect` 圆角误报、门禁假阳性等问题 |
| **v2 / INTEG-001** | 接入 AESTH-006a/b 真实字体族/per-run 富文本/italic/字距/阅读档/门禁校准与 AESTH-004 风格 token，扩展到 A/B/C 三方向本地集成（私有稿未入库；细项指标并入 v3） | 字体/门禁与渲染保真显著改善；仍仅在本地 LibreOffice 渲染核验 |
| **v3 / INTEG-002** | `wide 20×11.25in`：**B 672/672、C 869/870、A 615/615** 约 100% 原生；真实字体、italic、字距、notes 14/14、`design_gate` 通过；校准 review **B/C 100、A 93.6（P13 墨迹边界）** | 当前合格主交付画布为 `wide`；标准 13.333×7.5in 密集页仍有字号/溢出问题；PowerPoint 桌面端未核；无人工盲评签收；视觉 VLM 仅 mock 未真实校准；v3 残余混排折行/路线页布局已由 AESTH-005b #166 修复并合并 |

### 2.1 AESTH-007b/008 redesign-v2 端到端复验（本地，私有稿与输出未入库）

环境与命令：干净 venv 安装 `.[dev]`；`pptforge redesign <source> --style <style> --out <dir> --preview`；默认宽画布 `wide 20×11.25in`，dpi=110；7 稿为真实私有稿（本地输入，未入库）× swiss/editorial/technical + `examples/product/source_docs/` 4 份文档 × swiss。页面数随输入与续页适配确定，以各 `report.json` 为准。

| 稿件/风格 | 页数 | rc / 硬门 | 视觉门（阻断） | native / 可编辑文本 | notes | min_font_pt | review（advisory） | warnings 分类 |
| --- | --- | --- | --- | --- | --- | --- | --- | --- |
| 私有稿 swiss | 14 | rc=0；quality.ok=true | passed，0 issue；墨迹 19.2%–34.2%，最大空白 29.7%（cover） | 1.0 / 1.0 | 14/14 | 19.32 | `needs_human` 100.0（findings 0） | 194 = 未映射源元素 189（`decoration_not_preserved` 109 + `unsupported_shape` 80）+ 转换 5 |
| 私有稿 editorial | 14 | rc=0；quality.ok=true | passed，0 issue；15.7%–28.4% / 23.6% | 1.0 / 1.0 | 14/14 | 19.5 | `needs_human` 100.0（findings 0） | 193 = 未映射源元素 189 + 转换 4 |
| 私有稿 technical | 14 | rc=0；quality.ok=true | passed，0 issue；9.7%–25.6% / 31.7%（深底豁免） | 1.0 / 1.0 | 14/14 | 17.94 | `needs_human` 100.0（findings 0） | 193 = 未映射源元素 189 + 转换 4 |
| doc-md（AIOps 报告）swiss | 14 | rc=0；quality.ok=true | passed，0 issue；19.9%–38.2% / 34.2% | 1.0 / 1.0 | 14/14 | 20.25 | `needs_human` 98.2（HIER003×1） | 3（转换提示） |
| doc-txt（制造升级说明）swiss | 15 | rc=0；quality.ok=true | passed，0 issue；15.8%–39.5% / 27.6% | 1.0 / 1.0 | 15/15 | 21.0 | `needs_human` 94.6（HIER003×3） | 3（转换提示） |
| doc-docx（季度复盘）swiss | 11 | rc=0；quality.ok=true | passed，0 issue；15.8%–40.5% / 26.3% | 1.0 / 1.0 | 11/11 | 20.25 | `needs_human` 96.4（HIER003×2） | 3（转换提示） |
| doc-pdf（数据治理说明）swiss | 13 | rc=0；quality.ok=true | passed，0 issue；16.8%–33.8% / 26.9% | 1.0 / 1.0 | 13/13 | 21.0 | `needs_human` 94.6（HIER003×3） | 3（转换提示） |

- 7 稿共同结果：`status=passed`、`quality.ok=true`、`blocking_gates` 含 `adapter.static` / `adapter.ooxml` / `adapter.semantic` / `adapter.policy` / `editability` / `visual`；`quality.visual.status=passed`、issues 0、`blocking=true`；`conversion.native_ratio=1.0`、`editable_text_ratio=1.0`；字体均为 Microsoft YaHei；源文件只读（sha256 不变）；报告与产物不含绝对路径/源正文/私有素材。
- 交付包固定包含 `deck.pptx`、`deck.html`、`outline.json`、`design-review.json`、`editable-map.json`、`conversion-report.json`、`report.json`；`--preview` 另含 `preview/slide-N.png`、`preview/contact-sheet.png` 与根 `contact-sheet.png`。`deck.pptx`/`deck.html`/JSON 同输入重复运行字节一致（预览 PNG 依赖本机 LibreOffice/pdftoppm 版本）。
- 私有稿 3 风格页数保持 14（未触发续页，`outline.adapted=false`；AESTH-008 修复前 swiss 为 31 页且 visual issues=13）；189 个源稿非文本装饰形状显式记为 unsupported 并按原因分类（`decoration_not_preserved` 109 + `unsupported_shape` 80），不声称恢复装饰形状或原母版外观；正文/数字/notes 以 adapter 门与 editability 门核对（native=1.0、editable_text_ratio=1.0、notes 全页）。
- 文档输入残余 `HIER003` 为离线 heuristic advisory（层级比低于 swiss 建议值），`design-review` 为 `blocking=false`、`advisory=true`，不阻断硬门也不伪报 pass；review verdict 仍 `needs_human`，最高分 98.2。
- 另一轮独立复验同样覆盖真实私有稿 3 风格 + 4 份源文档，7 稿全部通过上述硬门（rc=0/visual 0 issues/native=1.0/edit=1.0/notes 全页/needs_human），页数以各 report 为准。

新路线当前能力边界（必须如实记录）：

- **模板/品牌注入（AESTH-009 pending/new）**：`--template` 与源稿品牌目前只解析 provenance/优先级并写入 limitations，**不注入**任意模板/源稿的母版、版式、主题色、字体；STYLE-002 仅接受内置三风格 tokens，不声称已套用用户模板外观。
- **标准画布**：13.333×7.5in 标准画布对密集 1920×1080 稿受 13pt 下限相对放大影响，仍有字号提升导致的折行/拥挤/溢出问题；**只有 `wide`（20×11.25in）是当前合格主交付画布**（也是 `redesign` 默认），标准画布待适配与复验。
- **桌面端**：仅本地 LibreOffice 渲染 + 逐页回看；Microsoft PowerPoint 桌面端字体度量/圆角/透明度/字距/notes 未核验。
- **视觉评审**：Heuristic 是确定性结构与渲染指标代理，不判断纯审美且默认不产生 `pass`；redesign 中 `design-review` 为 advisory（不阻断）；真实 VLM 视觉评审与校准未完成（`--critic vlm` adapter 仅本地 mock 测试）；5 套 profile 阈值/权重仍为工程先验（`offline_heuristic_v1_uncalibrated`）。
- **内容与图形边界**：图片元素保留 STYLE-002 占位框 + 相对路径文本，不导出/内嵌源图片二进制；图表按 STYLE-002 原生柱/条重绘（数据保留，原图表类型不保留）；源稿非文本装饰形状可能记为 unsupported；超密要点页仅在仍重叠时按 24/18/12/8 条上限均衡续页。
- **人工签收**：尚无人工盲评签收；本文件不宣称“可直接交付”。

## 3. 设计先行新路线正式验收协议（尚未通过）

### 3.1 输入语料

1. **真实私有稿**（未入库）：至少 1 份真实业务/项目稿（当前本地版本不入库，不贴原文/截图/路径，只提交脱敏指标）；按 `wide` 与标准 13.333×7.5in 两种画布分别记录。
2. **3 份 SV 丑稿**：`examples/product/ugly_decks/` 的 `quarterly_review_ugly.pptx`、`market_insight_ugly.pptx`、`product_launch_ugly.pptx`；`theme_card_audit_ugly.pptx`（SV-002，含 `p:style` 主题形状的脱敏等价合成稿）作为 `p:style`/卡片回归补充语料。
3. **4 份源文档**：`examples/product/source_docs/` 的 md / txt / docx / pdf（见 §5.2），保留为旧 Golden B 语料与新路线复验输入。

### 3.2 一键验收入口（AESTH-007b/008 已可用）

**一条命令**从旧 PPT/文档输入产出原生可编辑 PPTX + 完整交付包（当前 main `390cab3` 已具备；AESTH-007a 内容映射 + AESTH-007b redesign CLI + AESTH-008 标定）：

```bash
# 端到端重设计：旧 PPT 或 md/txt/docx/pdf（只读）→ 交付包
# 默认 wide 20×11.25in；--preview 生成逐页 PNG/contact sheet 并启用阻断式渲染视觉门
pptforge redesign <source> --style swiss --out <work-dir>/redesign/<case> --preview
# 3 风格（A=editorial / B=swiss / C=technical）：
pptforge redesign <private-deck.pptx> --style editorial --out <work-dir>/redesign/priv-editorial --preview
pptforge redesign <private-deck.pptx> --style swiss     --out <work-dir>/redesign/priv-swiss     --preview
pptforge redesign <private-deck.pptx> --style technical --out <work-dir>/redesign/priv-technical --preview
# 4 份源文档样例：
pptforge redesign examples/product/source_docs/ai_ops_market_report.md \
  --style swiss --out <work-dir>/redesign/doc-md --preview
pptforge redesign examples/product/source_docs/manufacturing_upgrade_brief.txt \
  --style swiss --out <work-dir>/redesign/doc-txt --preview
pptforge redesign examples/product/source_docs/quarterly_review_2026Q3.docx \
  --style swiss --out <work-dir>/redesign/doc-docx --preview
pptforge redesign examples/product/source_docs/data_governance_policy_note.pdf \
  --style swiss --out <work-dir>/redesign/doc-pdf --preview

# 输出目录 <work-dir>/redesign/<case>/：
#   deck.pptx, deck.html, outline.json, design-review.json, editable-map.json,
#   conversion-report.json, report.json, preview/slide-N.png, preview/contact-sheet.png, contact-sheet.png
#
# 门禁语义：
# - 硬门（阻断，rc=2 且不产生/不覆盖交付）：adapter static/OOXML/semantic/policy + editability；
#   `--preview` 时渲染视觉门（visual）同为阻断硬门；参数/输入/模板/渲染/提交失败均 rc=2、stderr `错误：`、stdout 为空。
# - advisory（不阻断）：离线 design-review（verdict 通常 needs_human，blocking=false，不伪报 pass）；
#   需人工复核 design-review.json。
# - 限制：`--template` 目前仅 provenance/limitations，不注入模板母版/主题（AESTH-009）；
#   `--canvas standard`（13.333×7.5in）可用但密集页仍有字号/溢出限制；默认 wide（20×11.25in）。

# 分步复核/积木能力（均可用于验收证据）：
pptforge review <work-dir>/redesign/<case>/deck.pptx --profile swiss \
  --report <work-dir>/review.json --markdown <work-dir>/critique.md
pptforge design html-to-pptx <work-dir>/redesign/<case>/deck.html --out <work-dir>/native-recheck --canvas wide
pptforge check-visual <work-dir>/redesign/<case>/preview/slide-*.png \
  --roles cover,content,content,...,summary
```

正式验收时固定输入、命令、基线 commit、环境（`pptforge doctor`）、门禁结果与逐页回看全部入档；交付包 schema 以 `redesign-pipeline.md` / `report.json` 为准。AESTH-009 合并前不得把 `--template` 写成“已套用用户母版/主题”。

### 3.3 通过标准（全部满足才算通过）

1. **一条命令与交付包**：固定输入、命令、环境与基线可复现；产出原生可编辑 `deck.pptx` + 交付包（`deck.pptx`/`deck.html`/`outline.json`/`design-review.json`/`editable-map.json`/`conversion-report.json`/`report.json`；`--preview` 含 preview/contact sheet）；失败路径返回非零且不产生假产物/半成品、不覆盖已有交付。
2. **原生与可编辑**：原生对象比例 ≥ 0.9；文本可编辑（无整页位图/整页截图，禁止 `full_page_raster_forbidden`）；notes 逐页非空（当前私有稿要求 notes 全页）；显式字体族/italic/字距/富文本按 `allowed_font_families` 策略保真；adapter `design_gate` 与可编辑语义门通过。
3. **门禁与回看**：静态门 critical=0、OOXML 包预检 `validate_pptx_package` 通过、可编辑/语义门通过、真实渲染后逐页视觉门（`check-visual` / `redesign --preview`，按页型分档）通过；逐页多模态/人工回看无溢出、无重叠、无异常留白；字体回退/渲染差异如实记录。
4. **画布与 profile**：标准 13.333×7.5in 画布需通过定义的标准语料并记录边界；默认 profile 需定稿并写入文档（当前 redesign 按 design source/stylepack 映射，`--profile` 可覆盖；阈值未统计校准）；`wide` 20×11.25in 可保留为阅读型/密集稿档位。当前标准画布密集页仍有字号/溢出问题、默认 profile 待定稿，故未通过。
5. **人工盲评**：由人工盲评给出“可直接交付 / 需小改 / 不可用”判断，达到 **≥4/5“可直接交付或小改”**（出现“不可用”或低于门槛即不通过）；当前 **0 份**，目标 ≥4/5。记录评分人/日期/理由，不替代独立评审与硬门。执行步骤见 §3.5。
6. **模板/品牌（AESTH-009）**：`--template`/源稿品牌的母版/版式/主题色/字体 tokens 真正注入且优先级/provenance 与实际一致，真实模板 smoke 通过；当前仅 provenance/limitations，故未通过。
7. **PowerPoint 桌面端核验**：在 Microsoft PowerPoint 桌面端打开、渲染/放映核验字体度量、圆角/透明度/字距/备注；当前未核，作为正式交付前必须完成项。
8. **真实 VLM 评审与校准**：用真实 VLM（非 mock）对渲染页评审并与人工盲评做统计校准（agreement 目标见 `delivery-plan.md` §1.3），校准结果写入 profile 版本记录；当前仅 mock adapter、profile 未校准，故视觉评审门未正式启用。
9. **失败用例登记**：任何硬门失败、人工“不可用”、标准画布溢出、布局/折行缺陷都必须记录输入/页码/现象/根因/修复卡或显式接受；不得静默跳过或放宽阈值。当前已知边界：私有稿 189 个源装饰形状 `unsupported` 分类记录、标准画布密集页字号/溢出、文档输入残余 `HIER003` advisory、模板注入与 PowerPoint/VLM 未完成。

### 3.4 新路线当前验收矩阵

| 语料 | 目标 | 当前状态 |
| --- | --- | --- |
| 真实私有稿（未入库） | 一条命令 → 原生 PPTX + 交付包；全门禁 + 盲评 ≥4/5 | AESTH-007b/008 本地 redesign-v2 3 风格技术闭环通过（rc=0/visual 0 issues/native=1/edit=1/notes 全页/needs_human）；wide 20×11.25in；standard 密集页限制；模板注入 pending；**无人工盲评** |
| 3 份 SV 丑稿（+SV-002 补充） | 新路线原生重建/重设计通过全门禁 + 人工评分 | 尚未在新路线运行正式验收/盲评；旧规则化 optimize 基线已冻结（§6/§9）；保留作新路线回归语料 |
| 4 份源文档 | 新路线重新生成/重设计通过全门禁 + 人工评分 | redesign-v2 4 份文档技术闭环通过（rc=0/visual 0 issues/native=1/edit=1/notes 全页/needs_human 94.6–98.2）；**无人工盲评**；旧管线 GEN-001..005/GEN-005 证据保留（§7） |
| 人工盲评 | ≥4/5“可直接交付或小改” | **0 份**（见 §3.5） |
| 模板/源品牌注入（AESTH-009） | 真正注入母版/版式/主题色/字体并过真实模板 smoke | **pending/new**（当前仅 provenance/limitations） |
| 标准 13.333×7.5in / 默认 profile / PowerPoint 桌面端 / 真实 VLM 校准 | 完成验证与文档化 | 均待完成 |

### 3.5 人工盲评可执行步骤（当前 0 份，待执行）

目标：对已生成的技术交付做**盲评**（先不看 heuristic 分数/报告结论），按“可直接交付 / 需小改 / 不可用”逐份判定并记录失败原因，作为正式 Golden A/B 的人工签收位。

1. **准备本地产物**（不入库、不贴私有内容）：按 §3.2 在本地 `redesign-v2` 目录生成 7 稿（私有稿 × swiss/editorial/technical + 4 份源文档 × swiss）；每稿包含 `deck.pptx`、`contact-sheet.png`、`preview/slide-N.png`、`report.json`、`design-review.json`。可用本地 `GALLERY-v2.html` 汇总打开各稿 contact sheet 与 deck。
2. **盲评对象**：
   - 私有稿 3 风格：A = `editorial`、B = `swiss`、C = `technical`（或按文档样例 `doc-md` / `doc-txt` / `doc-docx` / `doc-pdf`）；必要时加入 `examples/product/ugly_decks/` 的 SV 丑稿新路线输出。
   - 每份产物先只打开 `contact-sheet.png` 与 `deck.pptx`（逐页放映/渲染），不要先看 `design-review.json` 的分数；评审完成后再对照报告记录分歧。
3. **逐份判定**（三档）：
   - **可直接交付**：内容完整、原生可编辑、无溢出/重叠/异常留白、视觉可直接上台；
   - **需小改**：存在少量可定位问题（如个别页排版/字号/折行/层级/留白），经小改后可交付；
   - **不可用**：大面积溢出/重叠/丢字/不可读/明显不适合交付。
   每份必须记录：产物/风格/页数、判定、问题页码与现象/根因（溢出、重叠、空白、字体、图片/图表、文字截断等）。
4. **汇总与门槛**：目标 **≥4/5 份“可直接交付或需小改”**（按预先确定的 5 份盲评清单统计；当前建议清单：私有稿 A/B/C 三风格 + 2 份文档样例，或与评审人约定的 5 份），任何“不可用”必须登记失败用例并阻断正式通过；低于门槛不通过。
5. **记录与留档**：填写下表并附命令/基线 `390cab3`/环境（`pptforge doctor`）/日期/评分人；私有稿只记脱敏标识与本地指纹占位，不写原文/截图/绝对路径进仓库；失败用例挂到修复卡或显式接受记录。

| 盲评项 | 产物/风格 | 页数 | 判定（可直接交付/需小改/不可用） | 失败页/现象/根因 | 评分人/日期 | 备注 |
| --- | --- | --- | --- | --- | --- | --- |
| 私有稿 A（editorial） | 待填 | 以 report 为准 | 待填 | 待填 | 待填 | 待填 |
| 私有稿 B（swiss） | 待填 | 以 report 为准 | 待填 | 待填 | 待填 | 待填 |
| 私有稿 C（technical） | 待填 | 以 report 为准 | 待填 | 待填 | 待填 | 待填 |
| 文档样例 1（md/txt/docx/pdf） | 待填 | 以 report 为准 | 待填 | 待填 | 待填 | 待填 |
| 文档样例 2（md/txt/docx/pdf） | 待填 | 以 report 为准 | 待填 | 待填 | 待填 | 待填 |

6. **完成后的附加核验**：PowerPoint 桌面端打开对应 `deck.pptx` 核对字体/圆角/透明度/字距/notes；真实 VLM 对同批渲染页评审并与人工判定统计一致率（agreement 目标见 `delivery-plan.md` §1.3）；结果写入 profile/验收记录。

## 4. 通用检查门（新旧验收共用）

| 层级 | 检查 | 当前可用入口 | 通过标准 |
| --- | --- | --- | --- |
| 静态/结构 | 字体、投影级字号、越界、对比度、溢出、重叠 | `pptforge redesign` 内嵌 adapter gates（`static`）；`pptforge refine diagnose <pptx>`（ST001/ST002/ST003/ST005/ST006；ST004 当前 diagnose 标 `not_evaluated`）；库函数 `run_gates(Presentation)`；`pptforge design html-to-pptx` / 适配器内嵌门 | 交付产物 critical=0；`run_gates` issues=0（ST004 由 render/人工补充） |
| OOXML | 包结构/关系/内容类型校验；权威 schema | `pptforge redesign` / `design html-to-pptx` 内嵌 `ooxml` 门；库函数 `validate_pptx_package`；CI `ooxml-validate@0.0.6`（C0 #156） | `ok=True`、issues=0；schema 通过或显式标注不可用 |
| 渲染 | PPTX→PDF→PNG | `soffice --headless --convert-to pdf ...` + `pdftoppm -png -r 110 ...`；`pptforge review <pptx>` 默认真实渲染 + contact sheet；`pptforge redesign ... --preview`；`pptforge verify` | 生成逐页 PNG，页数与角色一致 |
| 视觉门 | 空页与最大空白块，按页型分档 | `pptforge check-visual <pngs> --roles cover,content,...`；库函数 `run_visual_gates`；`pptforge redesign --preview`（阻断硬门，阈值未放宽） | 每页通过对应 role 阈值：content 墨迹≥15%/空白≤28%，cover 2%/72%，section 2%/70%，summary 2%/60%；深底满版页沿用豁免 |
| 可编辑语义门 | 原生比例、文本可编辑、notes、字体族/有效字号、SVG-only blip、外部关系 | `pptforge review <pptx> --require-editable/--require-notes/--native-mode`；`pptforge redesign` 内嵌 `editability`；库函数 `evaluate_editability` | `ok=True`（原生比例默认 ≥0.80，`--native-mode` 为 0.85 + notes；新路线 Golden 目标 ≥0.9；redesign redesign-v2 实测 1.0） |
| 设计评审 | 红线/AI-slop/维度评分/可编辑门 | `pptforge review <pptx> --profile ... --critic heuristic|replay|vlm`；`pptforge redesign` 内嵌 `design-review`（advisory）；库函数 `review_deck` | 红线 0；非 `pass` 时可作 `fail`/`needs_human` 证据；不伪造通过；redesign 中 `needs_human` 不阻断硬门但需人工复核 |
| 渲染回看 | 逐页多模态/人工回看 | 人工查看渲染 PNG + `notes`/报告/contact sheet | 无溢出、无重叠、无异常留白；数字/引用/表格/图表/图片内容一致；字体回退如实记录 |
| 人评签收 | 视觉美学最终确认位 | 人工盲评/签收表（§3.5/§8） | 每份产物记录“可直接交付 / 需小改 / 不可用”及理由；新路线目标盲评 ≥4/5 |

渲染环境注意：本机 LibreOffice 排版不等同 Microsoft PowerPoint；若 `fc-match "Microsoft YaHei"` 未命中（例如缺字体），渲染字形回退需在证据中注明，不能宣称与 PowerPoint 逐像素一致。CI 已由 C0 #156 安装 `fonts-noto-cjk` 并校验中文字体；PowerPoint 桌面端核验仍待完成。`docs/design/render-verification.md` 记录的历史本机环境曾命中 `msyh.ttc`，以每次实测 `pptforge doctor` 输出为准。

## 5. 历史语料清单与复现（SV-001/SV-002，保留并可用于新路线回归）

唯一生成入口（仅标准库 + 已声明依赖 python-pptx/Pillow，不新增依赖；固定内容、坐标、像素与 zip 时间戳，重复运行字节一致）：

```bash
python3 examples/product/generate_fixtures.py
# 可选输出目录（验收时建议写到临时目录，避免污染仓库）：
python3 examples/product/generate_fixtures.py --out-dir <tmp-dir>/golden-corpus
```

### 5.1 `examples/product/ugly_decks/`（3 份通用丑稿 + 1 份脱敏真实案例等价合成丑稿）

| 文件 | 页序 | 刻意保留的"丑"与覆盖面 |
| --- | --- | --- |
| `quarterly_review_ugly.pptx` | 6 页 | 封面+混乱文本+原生表格+原生柱状图+裁切/旋转图片与溢出重叠文本+稀疏结论；Comic Sans MS/Arial 混用，8–16pt 乱字号 |
| `market_insight_ugly.pptx` | 6 页 | 封面+混乱文本+合并单元格表格+原生折线图+裁切/旋转图片与溢出重叠文本+稀疏结论；Times New Roman/Verdana/SimSun 混用 |
| `product_launch_ugly.pptx` | 6 页 | 封面+混乱文本+合并单元格表格+原生饼图+裁切/旋转图片与溢出重叠文本+稀疏结论；Calibri/Georgia/Comic Sans MS 混用 |
| `theme_card_audit_ugly.pptx` | 4 页 | **SV-002 脱敏真实案例等价合成丑稿（纯合成占位，不含私有业务词/数据/方案名）**：封面+多栏卡片内容页+原生表格/柱状图内容页+结论；`shapes.add_shape` 生成保留 `<p:style>` 主题样式引用的 AUTO_SHAPE 卡片/色块/背景带（带文本与纯装饰均有）；run 使用中文名“微软雅黑”并混少量 Consolas 标签；9–13pt 密集注释标签（触发 ST002）；用于复现旧规则化 optimize 前的 `p:style` AUTO_SHAPE 降级/丢形状与 optimize 缺位（新路线保留作 `p:style` 回归语料） |

前 3 份通用丑稿每份 6 页的统一结构（坐标/文本可在生成脚本 `DECKS` 中审阅）：

1. `cover`：14pt 左右小标题 + 10pt/8pt 副标题，大片空白。
2. `content`（混乱文本）：16–17pt 标题 + 4 个 10pt 散落文本框，含 `增长 12.5%`/`成本下降 8%`/`交付周期缩短 30%`/`客户满意度 96%` 等量化字段；末条位于底部可作结论带。
3. `content`（原生表格）：4×4，列宽/行高不等、合并单元格、自定义 `tableStyleId` 与 `firstRow/bandRow/firstCol/lastCol/bandCol/lastRow` 标志、单元格底纹、非雅黑 9–10pt 文字。
4. `content`（原生图表）：柱状/折线/饼图，2 系列或单系列多分类，8pt 字体与散落备注。
5. `content`（图片+溢出文本）：原生图片带裁切（4 边 crop）与旋转（12°/-8°/18°）、alt 文本；长文本放在 `3.0in × 0.85in` 小框内故意溢出；另有重叠文本框与 8pt 图注。
6. `summary`：仅 10–12pt 两行文本，大片空白。

每页均挂 notes，用于验证备注迁移/保真。三份丑稿的预设病理都可由现有 `diagnose` 检出。

SV-002 新增的 `theme_card_audit_ugly.pptx` 为 4 页（封面 / 多栏卡片内容 / 原生表格+柱状图内容 / 结论），内容由 `generate_fixtures.py` 的 `THEME_DECK` 与 `_build_theme_card_audit_deck` 确定性生成，全部为通用虚构占位（如“指标 A / 阶段 1 / 说明文本”），不含任何私有稿内容、名称、路径或截图。当前基线实测：22 个 AUTO_SHAPE 均保留 `<p:style>` 主题样式引用（6 个带文本 + 16 个纯装饰背景带/色块/强调条），run 字体含中文名“微软雅黑”与少量 Consolas，字号覆盖 9/10/11/12/13/14/16/18pt，另含 1 个原生表格与 1 个原生柱状图；无内嵌媒体/外部关系。

### 5.2 `examples/product/source_docs/`（4 份素材）

| 文件 | 格式 | 内容与生成方式 |
| --- | --- | --- |
| `ai_ops_market_report.md` | Markdown | 市场概况/客户痛点/竞争数据（Markdown 表格）/机会建议/参考；含 `%`、亿元、引用编号；生成脚本直接写入 |
| `manufacturing_upgrade_brief.txt` | 纯文本 | 制造数字化升级说明：背景/目标/举措/投入收益/风险，含 72%→81%、1.8%→0.9% 等受保护数字 |
| `quarterly_review_2026Q3.docx` | DOCX | 标准库 `zipfile` + XML 生成（`word/document.xml` + `styles.xml` + Heading1/Heading2 + 4×4 表格 + core/app props）；不依赖 python-docx |
| `data_governance_policy_note.pdf` | PDF | 标准库手工构造的最小合法 PDF 1.4（ASCII 文本，1 页，`pdftotext` 可抽取）；来源为生成脚本，可重建；不引入 PDF 依赖 |

PDF 说明：为保持"零新依赖 + 确定性"，该 PDF 仅含 ASCII 英文内容（标题 `Data Governance Policy Note`、目标指标、治理模式与缺口）。需要中文 PDF 时可另行用本机 `soffice --headless --convert-to pdf` 从上述 docx 生成（不纳入仓库固定语料，避免渲染器差异）。

## 6. 历史 Golden A：旧规则化 optimize 验收入口（已否决/冻结）

> **冻结声明**：本节为 2026-12-25 旧规则化 optimize 路线的历史记录，已被用户否决（RF-027 #153 CLOSED；DOC-003 #155 CLOSED），旧 Golden A **尚未通过且冻结**；`refine --strategy optimize` 代码保留仅作历史兼容，不再作为当前交付主线或新路线验收入口。新路线验收见 §3。

### 6.1 历史命令（基线 `9851dcc`，含 `7a9589e` RF-022、`418e962` RF-025）

```bash
python3 examples/product/generate_fixtures.py
pptforge doctor

# 逐份丑稿执行（以 quarterly 为例；其余换文件名）
mkdir -p <work-dir>/golden-a/quarterly
pptforge refine diagnose examples/product/ugly_decks/quarterly_review_ugly.pptx \
  --report <work-dir>/golden-a/quarterly/diagnose.json \
  --markdown <work-dir>/golden-a/quarterly/diagnose.md
pptforge refine plan examples/product/ugly_decks/quarterly_review_ugly.pptx \
  --strategy optimize --out <work-dir>/golden-a/quarterly/plan.json
pptforge refine transform examples/product/ugly_decks/quarterly_review_ugly.pptx \
  --strategy optimize --out-dir <work-dir>/golden-a/quarterly/deliver --preview

# 交付级质量门（RF-022 opt-in）：
# 旧丑稿基线预期 rc=2 阻断且不产出交付目录（静态/视觉门失败，符合"不产出假成功"）
pptforge refine transform examples/product/ugly_decks/quarterly_review_ugly.pptx \
  --strategy optimize --out-dir <work-dir>/golden-a/quarterly/verify --verify-quality

# 独立渲染 + 视觉门（角色按实际页序给；旧 optimize 在溢出页 split 后为 7 页）
mkdir -p <work-dir>/golden-a/quarterly/render
soffice --headless --convert-to pdf --outdir <work-dir>/golden-a/quarterly/render \
  <work-dir>/golden-a/quarterly/deliver/optimized.pptx
pdftoppm -png -r 110 <work-dir>/golden-a/quarterly/render/optimized.pdf <work-dir>/golden-a/quarterly/render/slide
pptforge check-visual <work-dir>/golden-a/quarterly/render/slide-*.png \
  --roles cover,content,content,content,content,content,summary

# OOXML 校验（Python API；无独立 CLI）
python3 - <<'PY'
from pptforge.gates.ooxml import validate_pptx_package
r = validate_pptx_package("<work-dir>/golden-a/quarterly/deliver/optimized.pptx")
print("ok=", r.ok, "issues=", r.issues)
PY

# 静态门（Python API；RF-022 质量门为 opt-in，--verify-quality 时写入 report.json.quality 并阻断）
python3 - <<'PY'
from pptx import Presentation
from pptforge.gates.checks import run_gates
r = run_gates(Presentation("<work-dir>/golden-a/quarterly/deliver/optimized.pptx"))
print("ok=", r.ok, "issues=", len(r.issues), r.issues[:5])
PY
```

### 6.2 历史通过标准（RF-022 已合并，旧路线冻结；仅留档）

对 Golden A 语料 4 份丑稿（3 份通用 + 1 份 SV-002 脱敏真实案例等价合成），原要求每份同时满足：内容/对象保真（含 `p:style` AUTO_SHAPE 等，unsupported=0/needs_user 显式）；表格/图表/图片/不规则文本页 optimize 覆盖；静态门 `run_gates` issues=0、OOXML `validate_pptx_package` ok=True；视觉门按页型通过；逐页回看；RF-022 `--verify-quality` 交付包完整且硬门失败不产假成功；人工签收“可直接交付/需小改”。该标准未达成，且旧规则化 optimize 路线已被 RF-027 否决，不再继续；仅保留 RF-022 作为旧管线质量验证能力。

## 7. 历史 Golden B：旧文档生成管线技术证据（老管线，待新路线复验）

### 7.1 旧管线已合并能力与命令（GEN-001、GEN-002、GEN-003、GEN-004、GEN-005）

当前 main 已具备旧文档生成管线（GEN-001、GEN-002、GEN-003、GEN-004、GEN-005 已合并，非当前设计先行主线；新路线文档输入走 `pptforge redesign`）：

```bash
# 旧管线 plan（已可用）
pptforge plan --from examples/product/source_docs/ai_ops_market_report.md --out <work-dir>/golden-b/brief.json
# 旧管线 generate（已可用；--template/--preview 可选）
pptforge generate --from examples/product/source_docs/ai_ops_market_report.md \
  --out <work-dir>/golden-b/delivery --preview
# 其他 3 份素材同样逐一执行：manufacturing_upgrade_brief.txt、
# quarterly_review_2026Q3.docx、data_governance_policy_note.pdf
```

### 7.2 旧 Golden B 验收定义（历史，未通过；新路线另按 §3 复验）

原定义：4 份素材（md/txt/docx/pdf）可摄取为结构化文档内容（章节/段落/表格/定位；docx zip+XML、pdf `pdftotext`；错误显式、输入 sanitize）；`DeckBrief` 覆盖关键主张与数字（如 `32.5%`、`72%→81%`、`7,430 万元`），claim 可回溯来源定位，未支持内容标 gap、不编造，离线 Replay/规则 fallback 可复现；原生 PPTX 可编辑、骨架确定性、微软雅黑体系、每页 notes、未知骨架报错；静态/OOXML/视觉门 + 逐页回看 + 交付包 `deck.pptx`/`brief.json`/`evidence.json`/`report.json`/预览、错误 rc=2 无假产物；人工签收“可直接交付/需小改/不可用”。

### 7.3 已保留的技术证据（老管线，非正式 Golden 通过）

- **旧管线基础能力**：GEN-001、GEN-002、GEN-003、GEN-004 已合并（摄取、规划/证据/provenance、`plan/generate --from` 交付包、模板/多画布）；规则 fallback 4/4 通过静态/OOXML/真实渲染/视觉门（GEN-005 报告 §5），证明旧交付链路与语料可复现。
- **GEN-005 live LLM 端点评测（已实际执行，`completed_with_failures`；[`docs/reviews/live-eval-2026-12-25.md`](../../reviews/live-eval-2026-12-25.md)）**：
  - 生产提示词：`plan` 4/4 schema 合法；`generate` **0/4 rc=2**，全部在页面构建阶段因冻结骨架（`split/hero` 等文档通路不支持骨架或 table 无表格数据）显式拒绝，不产假交付；未到达门禁/渲染。
  - 诊断实验（仅 Director prompt 临时约束骨架，非生产）：`generate` **2/4 rc=0** 全门禁通过（`ai_ops` 8 页、`manufacturing` 7 页，共 15 页真实渲染 PNG 逐页回看；无溢出/重叠/异常空白，但有展示截断/折行拥挤/元指令 subtitle 等观感问题，人工签收建议“需小改”）；`quarterly` 视觉门边界失败（P7 最大空白 28.3% > 28%）、`data_governance` 静态门 P1 长标题溢出（rc=2，无假产物）。
  - 规则 fallback 控制组：4/4 rc=0 全门禁通过（离线对照，非 live）。
  - **结论**：旧 Golden B 仍**尚未通过**（无人工盲评签收、live 生产提示词 0/4、旧管线存在骨架契约/长标题/稀疏页等边界），且该证据属于**旧生成管线**，不构成设计先行新路线通过；待新路线管线复验（§3）。

## 8. 证据记录方式与人评签收模板

原始渲染/报告留在仓库外临时目录（如 `<work-dir>`）或 CI artifact，不把原始日志/私有素材/私有截图/本机绝对路径贴进 PR；仓库内只提交去敏后的证据摘要（如需入库，后续卡再约定 `docs/design/product/evidence/` 目录，不修改本文件职责）。每次验收记录必须包含：

- 代码基线：`origin/main` commit、执行命令、执行时间、`pptforge doctor`（含 soffice/字体/PowerPoint 实际状态）。
- 语料指纹：每份输入 PPTX/文档的 `sha256`（私有稿只记本地指纹占位，不泄漏原文/路径）。
- 产物清单：`deck.pptx` / `optimized.pptx`、`deck.html`、`outline.json`、转换/适配器报告（`conversion-report.json`）、`design-review.json`、`editable-map.json`/`content-map.json`/`evidence.json`、preview PNG 数量。
- 门禁结果：`report.json.quality`（`ok/status/blocking_gates`、adapter static/OOXML/semantic/policy/editability/visual、逐页 visual 指标）、`run_gates` issues 数、`validate_pptx_package` ok/issue 数、`check-visual` 逐页墨迹/最大空白块/OK/FAIL、可编辑语义门指标、设计评审 redlines/verdict/score。
- 保真：原生对象比例、`coverage.preserved/total`（旧管线）、`unsupported`、`needs_user`、文本可编辑比例、notes 页数、字体/italic/字距抽查、数字/引用抽查、`warnings_summary` 分类。
- 回看：逐页人工/多模态观察（溢出/重叠/留白/图片/图表/表格/字体回退/PowerPoint 差异）；发现问题挂到对应卡。
- 失败用例：输入/页码/现象/根因/修复卡或显式接受记录。
- 人工盲评：按 §3.5 记录评分人/日期/判定/失败页与理由；盲评完成后再对照 `design-review.json` 记录人工-VLM/heuristic 分歧。

人评签收表（每份产物一行，由人填写；新路线按盲评 ≥4/5“可直接交付或小改”；当前 0 份）：

| 产物 | 输入/基线 | 画布/profile | 硬门结果 | 原生比例/文本可编辑 | 逐页回看 | 盲评（可直接交付/需小改/不可用） | 签收人/日期 | 备注 |
| --- | --- | --- | --- | --- | --- | --- | --- | --- |
| 例：真实私有稿 redesign（A/B/C 三风格） | 待填（基线 `390cab3`） | wide 20×11.25in / editorial·swiss·technical | 待填（redesign-v2 本地复验：rc=0、visual 0 issues） | 待填（本地 1.0 / 1.0；notes 全页） | 待填（contact sheet + deck.pptx） | 待填（目标 ≥4/5；当前 0 份） | 待填 | 模板注入 AESTH-009 前仅 provenance |
| 例：4 份源文档 redesign（md/txt/docx/pdf） | 待填（基线 `390cab3`） | wide 20×11.25in / swiss | 待填（redesign-v2 本地复验：rc=0、visual 0 issues） | 待填（本地 1.0 / 1.0；notes 全页） | 待填（contact sheet + deck.pptx） | 待填（目标 ≥4/5；当前 0 份） | 待填 | 残余 HIER003 为 advisory |
| 例：`quarterly_review_ugly.pptx`（新路线） | 待填 | 待填 | 待填 | 待填 | 待填 | 待填（目标 ≥4/5） | 待填 | 新路线正式验收待跑 |

## 9. 历史基线实测（旧管线冻结记录；保留可追溯）

以下为旧规则化 optimize/SV 语料历史基线（数值采集时点与基线见文内；仅留档，不构成当前 Golden 通过依据）：

- 环境：干净 venv（Python 3.11.15、python-pptx 1.0.2、Pillow 13.0.0）；`soffice`/`pdftoppm` 可用（LibreOffice 7.3.3.2）；`pptforge doctor` 报告本地 Microsoft YaHei 可用。
- 语料复现：两次生成文件字节一致；提交语料校验通过。
- 旧 3 份丑稿 `refine diagnose`：每份 6 页 35 条发现（ST001×19、ST002×14、ST005×1、ST006×1），符合丑稿设计。
- 旧 `refine plan --strategy optimize`：P2 `redesign`/`track`；P3/4/5 三条 `OPT-001` fallback；P5 split；`needs_user=0`、`unsupported=0`。
- 旧 `refine transform --strategy optimize --preview`：6→7 页；`preserved 22/22`、unsupported 0；默认无 `quality` 段；单次 `soffice` 偶发 BadWindow 重试后成功。
- 旧 `refine transform --strategy optimize --verify-quality`（RF-022）：`quarterly` 实测 rc=2 阻断且交付目录为空（静态门 25 issues + 视觉门 5 页失败），证明失败路径不产出假成功。
- 旧产物 OOXML：3 份默认 transform `optimized.pptx` 均 `validate_pptx_package` ok=True、issues=0；静态门各 25 issues（旧 optimize 未重排页保留非雅黑/低字号；`--verify-quality` 下阻断）。
- 旧视觉门 before/after：3 份均未通过；after 仅 P2 redesign 页通过（如 `quarterly` P2 墨迹 0.9%→26.4%、空白 51.9%→22.4%），其余仍有 5–6 页失败；旧 Golden A 结论**尚未通过**（历史）。
- 旧 Golden B 结论（采集时）：语料已就绪但旧 Golden B **尚未通过**（后由 GEN-001..005 合并与 GEN-005 live 评测补充证据，见 §7）。

### 9.1 历史真实业务稿本地验收基线（私有素材，不入库）

真实业务稿仅本地只读复现（私有素材，严禁提交仓库；不贴私有原文/截图/本机路径）；以下只记通用指标，供历史 RF-023 对照留档：

- 14 页 13.333×7.5；诊断 **812** findings（ST001 330 / ST002 274 / RD002 189 / ST006 14 / RD004 4 / ST003 1）；抽取元素 text=188 / other=80；字体 微软雅黑 286 runs + Consolas 44；大量 9–13pt 标签。
- 80 个 `other` 全为 `AUTO_SHAPE 依赖主题样式引用（p:style），暂不支持无损重建`；旧 preserve transform：total 268 = preserved 79 / degraded 109 / unsupported 80；源稿真实渲染视觉门 14/14 通过，旧 preserve 输出 13/14 失败（墨迹 5–10%，卡片/底色/边框丢失）。
- 旧 optimize：13 个 content 页全部 `OPT-001` fallback（含不支持对象），0 页重设计（历史根因归属 RF-023/RF-025/SV-002，旧规则化路线后由设计先行新路线取代）。

### 9.2 SV-002 脱敏等价合成 fixture 本地校验（历史，不改变验收结论）

- `theme_card_audit_ugly.pptx`（4 页）纯合成占位内容；两次生成字节一致，旧 3 份丑稿与 4 份素材生成结果保持不变。生成规则见 `examples/product/generate_fixtures.py` 的 `THEME_DECK` / `_build_theme_card_audit_deck`。
- 结构实测：22 个 `AUTO_SHAPE` 均含 `<p:style>`（6 带文本 + 16 纯装饰）；run 字体“微软雅黑”+少量 Consolas；9–13pt 密集标注；含 1 个原生表格与 1 个原生柱状图；无内嵌媒体与外部关系。
- 旧基线行为：`refine diagnose` 报 ST002×33、ST001×10、RD002×22、RD004×3；extract 将 6 个带文本 `p:style` shape 降级为 text、16 个纯装饰归为 other（unsupported）。SV-002 仅补语料与测试；旧 Golden A 仍尚未通过（历史）；新路线继续保留该 fixture 作 `p:style` 回归语料。
