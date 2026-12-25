# Golden 验收：双场景交付级 A/B（SV-001）

状态：**Golden A 尚未通过（待 RF-027 + 人评）；Golden B 技术门已通过、正式验收尚未通过（人评签收表未填写）**（2026-12-25，基线 `origin/main=3454acd`：GEN-001 #129 `bd153ac`、GEN-002 #145 `662d08d`、GEN-003 #148 `e9f2abf`、GEN-004 #151 `18ff949`、GEN-005 #150 `3454acd`、RF-018 #146 `11bb1b9`、RF-023 #134 `bf8111c`、RF-024 #138 `bd9c1a1`、RF-026 #147 `6b32e62`、SV-001 #131 `fed75d5`、SV-002 #143 `1b46bb5`、RF-022 #130 `7a9589e`、RF-025 #132 `418e962`；在途 RF-027 未合并；C0 fonts/schema 待 root 授权；#1297 旧 inline workflows 仍临时生效；PR #149 draft C0 未合并）。
关联：`docs/design/product/README.md`、`requirements.md`、`solution-design.md`、`delivery-plan.md`；
实现卡：SV-001/SV-002（Golden A/B 语料与脱敏等价 fixture，仅语料）/ RF-022 / RF-023 / RF-024 / RF-025 / RF-026 / GEN-001 / GEN-002 / GEN-003 / GEN-004 / GEN-005 均已合并（具体 SHA 见 `docs/status.md`）；RF-027（Golden A 非文本内容页 optimize）在途。

> 诚实声明：本文件只把**当前 main 已具备并有证据**的能力写成可用/通过；Golden B 的
> 4 份素材技术门证据见 §6.3，但**技术门通过 ≠ 正式验收通过**，`data_governance` P4 存在
> 逐页回看发现的文本视觉重叠，人评签收表（§5）仍待人工填写；Golden A 在 RF-027 合并前
> 仍被质量门阻断（§6.4），不把语料本身或技术门结果当作验收通过证据。

## 1. 语料清单与复现

唯一生成入口（仅标准库 + 已声明依赖 python-pptx/Pillow，不新增依赖；固定内容、坐标、像素与 zip 时间戳，重复运行字节一致）：

```bash
python3 examples/product/generate_fixtures.py
# 可选输出目录（验收时建议写到临时目录，避免污染仓库）：
python3 examples/product/generate_fixtures.py --out-dir /tmp/golden-corpus
```

### 1.1 Golden A 语料：`examples/product/ugly_decks/`（3 份通用丑稿 + 1 份脱敏真实案例等价合成丑稿）

| 文件 | 页序 | 刻意保留的"丑"与覆盖面 |
| --- | --- | --- |
| `quarterly_review_ugly.pptx` | 6 页 | 封面+混乱文本+原生表格+原生柱状图+裁切/旋转图片与溢出重叠文本+稀疏结论；Comic Sans MS/Arial 混用，8–16pt 乱字号 |
| `market_insight_ugly.pptx` | 6 页 | 封面+混乱文本+合并单元格表格+原生折线图+裁切/旋转图片与溢出重叠文本+稀疏结论；Times New Roman/Verdana/SimSun 混用 |
| `product_launch_ugly.pptx` | 6 页 | 封面+混乱文本+合并单元格表格+原生饼图+裁切/旋转图片与溢出重叠文本+稀疏结论；Calibri/Georgia/Comic Sans MS 混用 |
| `theme_card_audit_ugly.pptx` | 4 页 | **SV-002 脱敏真实案例等价合成丑稿（纯合成占位，不含私有业务词/数据/方案名）**：封面+多栏卡片内容页+原生表格/柱状图内容页+结论；`shapes.add_shape` 生成保留 `<p:style>` 主题样式引用的 AUTO_SHAPE 卡片/色块/背景带（带文本与纯装饰均有）；run 使用中文名“微软雅黑”并混少量 Consolas 标签；9–13pt 密集注释标签（触发 ST002）；用于复现 RF-023 前 p:style AUTO_SHAPE 降级/丢形状与 optimize 缺位 |

前 3 份通用丑稿每份 6 页的统一结构（坐标/文本可在生成脚本 `DECKS` 中审阅）：

1. `cover`：14pt 左右小标题 + 10pt/8pt 副标题，大片空白。
2. `content`（混乱文本，**RF-021 optimize 当前唯一可重排类型**）：16–17pt 标题 + 4 个 10pt 散落文本框，
   含 `增长 12.5%`/`成本下降 8%`/`交付周期缩短 30%`/`客户满意度 96%` 等量化字段；末条位于底部可作结论带。
3. `content`（原生表格）：4×4，列宽/行高不等、合并单元格、自定义 `tableStyleId` 与
   `firstRow/bandRow/firstCol/lastCol/bandCol/lastRow` 标志、单元格底纹、非雅黑 9–10pt 文字。
4. `content`（原生图表）：柱状/折线/饼图，2 系列或单系列多分类，8pt 字体与散落备注。
5. `content`（图片+溢出文本）：原生图片带裁切（4 边 crop）与旋转（12°/-8°/18°）、alt 文本；
   长文本放在 `3.0in × 0.85in` 小框内故意溢出；另有重叠文本框与 8pt 图注。
6. `summary`：仅 10–12pt 两行文本，大片空白。

每页均挂 notes，用于验证备注迁移。三份丑稿的预设病理都可由现有 `diagnose` 检出（见 §6）。

SV-002 新增的 `theme_card_audit_ugly.pptx` 为 4 页（封面 / 多栏卡片内容 / 原生表格+柱状图内容 / 结论），内容由
`generate_fixtures.py` 的 `THEME_DECK` 与 `_build_theme_card_audit_deck` 确定性生成，全部为通用虚构占位
（如“指标 A / 阶段 1 / 说明文本”），不含任何私有稿内容、名称、路径或截图。SV-002 入库时基线（`fed75d5`，RF-023 合并前）
实测：22 个 AUTO_SHAPE 均保留 `<p:style>` 主题样式引用（6 个带文本 + 16 个纯装饰背景带/色块/强调条），
run 字体含中文名“微软雅黑”与少量 Consolas，字号覆盖 9/10/11/12/13/14/16/18pt 且 9–13pt 密集标签触发 ST002，
另含 1 个原生表格与 1 个原生柱状图；无内嵌媒体/外部关系。该 fixture 只是补足 RF-023 回归语料，**不表示 Golden A 已通过**。

### 1.2 Golden B 语料：`examples/product/source_docs/`（4 份真实素材）

| 文件 | 格式 | 内容与生成方式 |
| --- | --- | --- |
| `ai_ops_market_report.md` | Markdown | 市场概况/客户痛点/竞争数据（Markdown 表格）/机会建议/参考；含 `%`、亿元、引用编号；生成脚本直接写入 |
| `manufacturing_upgrade_brief.txt` | 纯文本 | 制造数字化升级说明：背景/目标/举措/投入收益/风险，含 72%→81%、1.8%→0.9% 等受保护数字 |
| `quarterly_review_2026Q3.docx` | DOCX | 标准库 `zipfile` + XML 生成（`word/document.xml` + `styles.xml` + Heading1/Heading2 + 4×4 表格 + core/app props）；不依赖 python-docx |
| `data_governance_policy_note.pdf` | PDF | 标准库手工构造的最小合法 PDF 1.4（ASCII 文本，1 页，`pdftotext` 可抽取）；来源为生成脚本，可重建；不引入 PDF 依赖 |

PDF 说明：为保持"零新依赖 + 确定性"，该 PDF 仅含 ASCII 英文内容（标题 `Data Governance Policy Note`、目标指标、治理模式与缺口）。
需要中文 PDF 时可另行用本机 `soffice --headless --convert-to pdf` 从上述 docx 生成（不纳入仓库固定语料，避免渲染器差异）。

## 2. 通用检查门（Golden A 与 B 共用）

| 层级 | 检查 | 当前可用入口 | 通过标准 |
| --- | --- | --- | --- |
| 静态/结构 | 字体、投影级字号、越界、对比度、溢出、重叠 | `pptforge refine diagnose <pptx>`（ST001/ST002/ST003/ST005/ST006；ST004 当前 diagnose 标 `not_evaluated`）；库函数 `run_gates(Presentation)` | 交付产物 critical=0；`run_gates` issues=0（ST004 由 render/人工补充） |
| OOXML | 包结构/关系/内容类型校验 | `from pptforge.gates.ooxml import validate_pptx_package` | `ok=True`、issues=0 |
| 渲染 | PPTX→PDF→PNG | `soffice --headless --convert-to pdf ...` + `pdftoppm -png -r 110 ...`；`pptforge generate --from ... --preview`、`pptforge refine transform ... --preview` 或 `pptforge verify ...` | 生成逐页 PNG，页数与角色一致 |
| 视觉门 | 空页与最大空白块，按页型分档 | `pptforge check-visual <pngs> --roles cover,content,...`；库函数 `run_visual_gates` | 每页通过对应 role 阈值：content 墨迹≥15%/空白≤28%，cover 2%/72%，summary 2%/60% 等 |
| 渲染回看 | 逐页多模态/人工回看 | 人工查看渲染 PNG + `notes`/报告 | 无溢出、无重叠、无异常留白；数字/引用/表格/图表/图片内容一致；字体回退如实记录 |
| 人评签收 | 视觉美学最终确认位 | 人工填写签收表（§5） | 每份产物记录"可直接交付 / 需小改 / 不可用"及理由 |

渲染环境注意：本机 LibreOffice 排版不等同 Microsoft PowerPoint；若 `fc-match "Microsoft YaHei"` 未命中
（例如 CI 缺字体），渲染字形回退需在证据中注明，不能宣称与 PowerPoint 逐像素一致。
`docs/design/render-verification.md` 记录的本机环境曾命中 `msyh.ttc`，以每次实测 `pptforge doctor` 输出为准。

## 3. Golden A：已有 PPT 优化验收入口

### 3.1 当前可执行命令（基线 `3454acd`，含 RF-022/RF-023/RF-026；旧 inline workflows 临时生效）

```bash
python3 examples/product/generate_fixtures.py
pptforge doctor

# 逐份丑稿执行（以 quarterly 为例；其余换文件名；/tmp 满时改用自有临时目录）
mkdir -p /tmp/golden-a/quarterly
pptforge refine diagnose examples/product/ugly_decks/quarterly_review_ugly.pptx \
  --report /tmp/golden-a/quarterly/diagnose.json \
  --markdown /tmp/golden-a/quarterly/diagnose.md
pptforge refine plan examples/product/ugly_decks/quarterly_review_ugly.pptx \
  --strategy optimize --preserve-theme-shapes --out /tmp/golden-a/quarterly/plan.json
pptforge refine transform examples/product/ugly_decks/quarterly_review_ugly.pptx \
  --strategy optimize --preserve-theme-shapes --out-dir /tmp/golden-a/quarterly/deliver --preview

# 交付级质量门（RF-022 opt-in；叠加 RF-023/RF-026 的 --preserve-theme-shapes）：
# 当前基线（RF-027 合并前）4 份丑稿实测 rc=2 阻断且不产出交付产物（输出目录为空，无假成功）
pptforge refine transform examples/product/ugly_decks/quarterly_review_ugly.pptx \
  --strategy optimize --preserve-theme-shapes --out-dir /tmp/golden-a/quarterly/verify --verify-quality

# 独立渲染 + 视觉门（角色按实际页序给；当前 optimize 在溢出页 split 后为 7 页）
mkdir -p /tmp/golden-a/quarterly/render
soffice --headless --convert-to pdf --outdir /tmp/golden-a/quarterly/render \
  /tmp/golden-a/quarterly/deliver/optimized.pptx
pdftoppm -png -r 110 /tmp/golden-a/quarterly/render/optimized.pdf /tmp/golden-a/quarterly/render/slide
pptforge check-visual /tmp/golden-a/quarterly/render/slide-*.png \
  --roles cover,content,content,content,content,content,summary

# OOXML 校验（Python API；无独立 CLI）
python3 - <<'PY'
from pptforge.gates.ooxml import validate_pptx_package
r = validate_pptx_package("/tmp/golden-a/quarterly/deliver/optimized.pptx")
print("ok=", r.ok, "issues=", r.issues)
PY

# 静态门（Python API；默认 transform 不启用 RF-022 质量门，--verify-quality 时自动写入 report.json.quality 并阻断）
python3 - <<'PY'
from pptx import Presentation
from pptforge.gates.checks import run_gates
r = run_gates(Presentation("/tmp/golden-a/quarterly/deliver/optimized.pptx"))
print("ok=", r.ok, "issues=", len(r.issues), r.issues[:5])
PY
```

角色说明：目标产物若仍为 6 页，roles=`cover,content,content,content,content,summary`；
当前基线因第 5 页溢出触发 split 变为 7 页，roles=`cover,content,content,content,content,content,summary`。
验收时必须按实际页数与内容确认角色，不得用错误 roles 伪造通过。

> `--preserve-theme-shapes` 与 `--strategy optimize --preserve-theme-shapes` 的 `preserve-layout`/稀疏
> cover/summary 行为是 RF-023/RF-026 的 opt-in 能力；默认 `strategy=preserve`、`preserve_theme_shapes=False`
> 与旧断言保持不变。表格/图表/图片等原生内容页重排仍待 RF-027。

### 3.2 验收通过标准（RF-022/RF-023/RF-026 已合并；RF-027 完成后要求全项通过）

对 Golden A 语料 4 份丑稿（3 份通用 + 1 份 SV-002 脱敏真实案例等价合成），每份必须同时满足：

1. **内容与对象保真**：文本、数字（如 `12.5%`/`96%`/`7,430`）、表格（列宽/合并/样式）、图表（类型/系列/分类）、
   图片（裁切/旋转/alt）、备注不静默丢失；`report.json` coverage 中 `unsupported=0`，`needs_user` 若有必须显式接受。
2. **优化覆盖**：RF-023 完成后，表格/图表/图片/不规则文本页以及带 `p:style` 主题样式引用的
   AUTO_SHAPE/多栏卡片页也应按确定性策略保真重建并重排或明确 needs_user；
   不能只重排第 2 页而把其余丑页原样保留（当前正是如此，故尚未通过）。
3. **静态门**：产物 `run_gates` issues=0，OOXML `validate_pptx_package` ok=True。
4. **视觉门**：按页型分档逐页通过 `check-visual`；当前基线仅第 2 页（redesign 后）与部分表格页通过，未达标。
5. **逐页回看**：无溢出、无重叠、无大片留白、层级清晰；已知字体回退如实记录。
6. **交付包完整性（RF-022 `--verify-quality`）**：`optimized.pptx`、`report.json`（含 `quality` 门禁结果/失败原因）、
   `content-map.json`、`preview-before/`、`preview-after/` 齐全；硬门失败时不产出假成功交付物（CLI rc=2）；
   渲染不可用时显式 `quality.render=unavailable` 并有 CLI 提示。
7. **人评签收**：每份 deck 经人工确认"可直接交付"或"需小改"并记录（"不可用"即未通过）。

RF-022 已合并（`7a9589e`）：`refine transform --verify-quality` 会在 staging 跑静态门/OOXML/真实渲染视觉门，
写入 `report.json.quality`，硬门失败抛错并阻断交付（CLI rc=2、不产出交付产物；实测输出目录为空，无
`optimized.pptx`/`report.json` 或暂存残留）；渲染工具缺失显式 `quality.render=unavailable`。**默认不启用**
该开关，旧兼容行为无 `quality` 段；Golden A 验收必须显式使用 `--verify-quality`。当前丑稿基线实测正是
被该门阻断（§6），这是正确行为，不代表验收通过。

> 当前状态（2026-12-25，基线 `3454acd`）：RF-023（`bf8111c`）与 RF-026（`6b32e62`）已合并，
> `p:style` 保真、卡片/多栏 `preserve-layout` 与稀疏 cover/summary optimize 可通过
> `--strategy optimize --preserve-theme-shapes` 显式启用；但 4 份丑稿在 RF-027 前仍被质量门阻断
> （实测 4/4 rc=2，见 §6.4）。**Golden A 仍尚未通过**，待 RF-027（表格/图表/图片原生内容页 optimize）
> 合并后按本节清单真实运行、渲染回看与人工评分，当前不宣称任何通过结论。

## 4. Golden B：文档素材生成验收入口

### 4.1 当前可用命令（基线 `3454acd`，GEN-001..004 已合并）

```bash
python3 examples/product/generate_fixtures.py
unzip -l examples/product/source_docs/quarterly_review_2026Q3.docx
pdftotext examples/product/source_docs/data_governance_policy_note.pdf - | head

# 规划与证据（离线规则 fallback；--replay 可走离线 Replay）
pptforge plan --from examples/product/source_docs/ai_ops_market_report.md \
  --out /tmp/golden-b/brief.json --report /tmp/golden-b/plan-report.json

# 端到端交付包（原子提交；--preview 在交付包内保留 preview/slide-N.png）
pptforge generate --from examples/product/source_docs/ai_ops_market_report.md \
  --out /tmp/golden-b/ai_ops --preview

# 可选：用户 PPTX 模板（主题色/字体策略/画布/母版版式优先，只读；GEN-004）
pptforge generate --from examples/product/source_docs/ai_ops_market_report.md \
  --out /tmp/golden-b/ai_ops-tpl --template template.pptx --preview
# 其他 3 份素材同样逐一执行：manufacturing_upgrade_brief.txt、
# quarterly_review_2026Q3.docx、data_governance_policy_note.pdf
```

- `plan`/`generate` 默认规则 fallback（不读凭据、不访问网络）；live LLM 仅通过 `--replay` 离线回放或
  独立 live 评测脚本显式配置运行。GEN-005 生产提示词 live 评测的 `plan` 4/4 通过但 `generate` 0/4 被
  页面构建骨架校验阻断，属已记录缺陷（报告见 [`docs/reviews/live-eval-2026-12-25.md`](../../reviews/live-eval-2026-12-25.md)），
  不代表 Golden B rules fallback 链路不可用，也不能写成 live 生成通过。
- 当前 4 份素材 rules fallback 技术证据见 §6.3；**技术门通过 ≠ 正式验收通过**，人评签收仍待人工填写。

### 4.2 验收通过标准（GEN-001..004 已合并，当前生效）

1. **摄取**：4 份素材全部可摄取为结构化文档内容（章节/段落/表格/定位；docx 用 zip+XML，pdf 走 `pdftotext`
   或已授权能力）；损坏/空/加密输入显式报错；外部文本 sanitize。
2. **规划与证据**：`DeckBrief` 覆盖素材关键主张与数字（如 `32.5%`、`72%→81%`、`7,430 万元`），
   每条 claim 可回溯来源定位；未支持内容标 gap，不编造；离线 Replay/规则 fallback 可复现。
3. **出片**：原生 PPTX（表格/图表/图片原生可编辑）、骨架确定性、主题/字体统一为微软雅黑体系、
   每页挂 notes 证据；无手写坐标；未知骨架显式报错。
4. **质量门与回看**：同 §2 全部门禁 + 逐页渲染回看；产出 `deck.pptx`、`brief.json`、`evidence.json`、
   `report.json`、预览；错误路径 rc=2 且不产出假产物。
5. **人评签收**：每份生成 deck 经人工签收"可直接交付/需小改/不可用"。

## 5. 证据记录方式与人评签收模板

原始渲染/报告留在 `/tmp/golden-a|b/<date>/...` 或 CI artifact，不把原始日志/私有素材贴进 PR；
仓库内只提交去敏后的证据摘要（如需入库，后续卡再约定 `docs/design/product/evidence/` 目录，不修改本文件职责）。
每次验收记录必须包含：

- 代码基线：`origin/main` commit、执行命令、执行时间、`pptforge doctor`（含 soffice/字体实际状态）。
- 语料指纹：每份输入 PPTX/文档的 `sha256`。
- 产物清单：`optimized.pptx` / `deck.pptx`、`report.json`、`content-map.json`/`evidence.json`、preview PNG 数量。
- 门禁结果：`run_gates` issues 数、`validate_pptx_package` ok/issue 数、`check-visual` 逐页墨迹/最大空白块/OK/FAIL。
- 保真：`coverage.preserved/total`、`unsupported`、`needs_user`、数字/引用抽查结果。
- 回看：逐页人工/多模态观察（溢出/重叠/留白/图片/图表/表格/字体回退）；发现问题挂到对应卡。

人评签收表（每份产物一行，由人填写；`待填` 一律视为未签收）：

| 产物 | 基线/PR | 硬门结果 | 逐页回看 | 签收（可直接交付/需小改/不可用） | 签收人/日期 | 备注 |
| --- | --- | --- | --- | --- | --- | --- |
| Golden B `ai_ops_market_report.md` generate（rules fallback） | `3454acd` | 技术门通过（rc=0） | §6.3（无溢出/重叠；P5/P6 省略号压缩） | 待填 | 待填 | 技术门通过≠正式验收 |
| Golden B `manufacturing_upgrade_brief.txt` generate（rules fallback） | `3454acd` | 技术门通过（rc=0） | §6.3（P5/P6 折行拥挤/稀疏） | 待填 | 待填 | 技术门通过≠正式验收 |
| Golden B `quarterly_review_2026Q3.docx` generate（rules fallback） | `3454acd` | 技术门通过（rc=0） | §6.3（P4 单字折行、P6 省略号） | 待填 | 待填 | 技术门通过≠正式验收 |
| Golden B `data_governance_policy_note.pdf` generate（rules fallback） | `3454acd` | 技术门通过（rc=0） | §6.3（**P4 文本视觉重叠**、多处省略号） | 待填 | 待填 | 存在未捕获视觉缺陷，人工需重点复核 |
| Golden A 4 份 SV 丑稿 optimize（`quarterly/market/product/theme_card`） | 待 RF-027 合并 | 阻断（rc=2，无交付产物） | 待 RF-027 后重跑 | 待填 | 待填 | 未达签收前提，不宣称通过 |

## 6. 历史基线实测与当前 Golden 证据

### 6.0 SV-001 入库时基线实测（2026-12-25 11:32 CST，基线 `9851dcc`；数值在 `902297b`/`7e20ea5` 采集，代码路径未受 workflow/policy 变更影响；当前状态见 §6.3/§6.4/§7）

环境：干净 venv `/tmp/civenv-steward`（Python 3.11.15、python-pptx 1.0.2、Pillow 13.0.0）；
`soffice`/`pdftoppm` 可用（LibreOffice 7.3.3.2）；`pptforge doctor` 报告本地 Microsoft YaHei 可用。
验证工作树 `/tmp/pptforge-sv001`（分支 `agent/sv001-golden-fixtures-20261224-1800`），原始输出在 `/tmp` 或 `/home` 自有临时目录（未入库）。

| 检查 | 结果（3 份丑稿一致） |
| --- | --- |
| 语料复现 | 两次生成 7 个文件字节一致（内嵌图表 xlsx 时间戳已归一）；提交语料校验：md/txt 哈希、PDF 字节、docx 解压成员、PPTX 结构签名一致 |
| `refine diagnose` | 每份 6 页 **35 条**发现（合计 35）：ST001×19（非雅黑）、ST002×14（<13pt）、ST005×1（文本估算溢出）、ST006×1（文本框重叠）；符合"丑稿"设计 |
| `refine plan --strategy optimize` | 第 2 页 `action=redesign`/`skeleton=track`；第 3/4/5 页记录 3 条 `OPT-001` fallback（非文本对象）；第 5 页 `action=split`；`needs_user=0`、`unsupported=0` |
| `refine transform --strategy optimize --preview` | 6 页→7 页；`preserved 22/22`、`unsupported 0`、`needs_user 0`；默认未启用质量门，`report.json` 无 `quality` 段；单次 `soffice` 偶发 BadWindow 重试后成功 |
| `refine transform --strategy optimize --verify-quality`（RF-022） | `quarterly` 实测 **rc=2 阻断且交付目录为空**：静态门失败（25 issues，非雅黑/低字号/溢出）+ 视觉门失败（5 页）；证明失败路径不产出假成功 |
| OOXML | 3 份默认 transform `optimized.pptx` 均 `validate_pptx_package` ok=True、issues=0 |
| 静态门 | 3 份产物 `run_gates` 各 **25 条 issues**（未重排页保留非雅黑/低字号；`--verify-quality` 下阻断，默认未阻断） |
| 视觉门 before | 3 份均**未通过**：`quarterly` 失败页 1,2,4,5,6；`market` 失败页 1–6；`product` 失败页 1,2,4,5,6 |
| 视觉门 after | 3 份均**未通过**：仅第 2 页 redesign 后通过（如 `quarterly` P2 墨迹 0.9%→26.4%、空白 51.9%→22.4%），其余仍有 5–6 页失败（留白/空页/未重设计） |
| Golden A 结论（历史基线 `9851dcc`） | **当时尚未通过**：RF-022 `--verify-quality` 可阻断（rc=2/无产物）；仅文本页 optimize 有效。当前状态见 §6.4 |
| Golden B 结论（历史基线 `9851dcc`） | **当时尚未通过**：语料已就绪，摄取/规划/`--from` CLI 尚未合并。当前技术证据见 §6.3/§7（人评仍未签） |

### 6.1 真实业务稿本地验收基线（私有素材，不入库）

真实业务稿仅本地只读复现（严禁提交仓库，不贴私有内容/截图路径）；以下只记通用指标，供 RF-023 验收对照：

- 14 页 13.333×7.5；诊断 **812** findings（ST001 330 / ST002 274 / RD002 189 / ST006 14 / RD004 4 / ST003 1）；
  抽取元素 text=188 / other=80；字体 微软雅黑 286 runs + Consolas 44；大量 9–13pt 标签。
- 80 个 `other` 全为 `AUTO_SHAPE 依赖主题样式引用（p:style），暂不支持无损重建`；
  preserve transform：total 268 = preserved 79 / degraded 109 / unsupported 80；
  源稿真实渲染视觉门 14/14 通过，preserve 输出 **13/14 失败**（墨迹 5–10%，卡片/底色/边框丢失）。
- optimize：13 个 content 页全部 `OPT-001` fallback（含不支持对象），0 页重设计。
- 缺口归属：p:style AUTO_SHAPE/卡片/色块/多栏/图示页 → RF-023（Worker A）；字体别名
  `微软雅黑 ≡ Microsoft YaHei` 与 ST002 分级策略 → RF-025（Worker D，并行）；
  脱敏合成等价 fixture → SV-002（SV-001 合并后由 Worker C 按 docs 路径推进）。

### 6.2 SV-002 脱敏等价合成 fixture 本地校验（2026-12-25，基线 `fed75d5`，仅语料不改变验收结论）

- 新 fixture `theme_card_audit_ugly.pptx`（4 页）由纯合成占位内容生成；两次生成字节一致（固定 zip 时间戳与
  核心属性），旧 3 份丑稿与 4 份素材生成结果保持不变。生成规则见 `examples/product/generate_fixtures.py`
  的 `THEME_DECK` / `_build_theme_card_audit_deck`。
- 结构实测：22 个 `AUTO_SHAPE` 均含 `<p:style>`（6 个带文本 + 16 个纯装饰背景带/色块/强调条）；
  run 字体为中文名“微软雅黑”并混少量 Consolas；9–13pt 密集标注覆盖 9/10/11/12/13pt（9–12pt 触发 ST002）；
  含 1 个原生表格与 1 个原生柱状图；无内嵌媒体与外部关系。
- 当前基线行为（**RF-023 合并前**）：`refine diagnose` 报 ST002×33、ST001×10、RD002×22、RD004×3；
  `extract` 将 6 个带文本 p:style shape 降级为 text（degradation_note）、16 个纯装饰归为 other（unsupported）。
  上述降级/缺位归因 RF-023，本卡不改 `src/**`。
- 结论：SV-002 仅补语料与测试；**Golden A 仍尚未通过**，待 RF-023 合并后真实运行与人工评分。

### 6.3 Golden B 技术验收证据（2026-12-25，基线 `origin/main` `3454acd`，DOC-003 干净 venv 复跑）

环境与复现：

- 干净 venv `<clean-venv>`（`uv venv`；Python 3.11.15、pptforge 0.1.0 editable、python-pptx 1.0.2、
  Pillow 13.0.0、pytest 9.2.0、ruff 0.17.8、mypy 2.5.0）；`pptforge doctor` 报告环境就绪
  （LibreOffice 7.3.3.2、pdftoppm 20.11.0、本机 Microsoft YaHei 可用）。
- 同一 venv 全量校验：`ruff check src tests` All checks passed；`mypy src` 53 source files 无问题；
  `pytest` **704 passed**（1 条 zipfile 重复成员测试 warning，无 skip）。
- 产物在仓库外临时目录 `<work-tmp>`（不入库）；4 份源文档只读，执行前后 sha256 一致。
- 复跑命令（4 份素材逐一执行；默认规则 fallback，不读凭据、不访问网络）：

```bash
pptforge generate --from examples/product/source_docs/ai_ops_market_report.md \
  --out <work-tmp>/ai_ops_market_report --preview
pptforge generate --from examples/product/source_docs/manufacturing_upgrade_brief.txt \
  --out <work-tmp>/manufacturing_upgrade_brief --preview
pptforge generate --from examples/product/source_docs/quarterly_review_2026Q3.docx \
  --out <work-tmp>/quarterly_review_2026Q3 --preview
pptforge generate --from examples/product/source_docs/data_governance_policy_note.pdf \
  --out <work-tmp>/data_governance_policy_note --preview
```

语料指纹（源文件只读未变）：

| 素材 | 格式 | sha256 |
| --- | --- | --- |
| `ai_ops_market_report.md` | md | `07c4fdcb0fdd8395579ddc72bb23c91c8202b33314a0d4b8d84beef449c695d3` |
| `manufacturing_upgrade_brief.txt` | txt | `d00267153ea68706369aea24ad88690914c8ed74d6002c3f77570bcfb2d403af` |
| `quarterly_review_2026Q3.docx` | docx | `b9b333da64d1e8157d130bcb4883c9e5459dd1aa08c89c0f4cdd0b101b266c2f` |
| `data_governance_policy_note.pdf` | pdf | `d4863dfd6265f4d6a0dadb804c4e5a5d2496d6bef75c8c518eb331a52f910fcd` |

逐文件结果（实测，规则 fallback；页数/内容含 cover + content + summary）：

| 素材 | rc | 页数 / content | 卡片 | 受保护字段 | gaps | plan 警告 | Reviewer（critical / warning） | 静态 / OOXML / 视觉门 | 内容页 ink 范围 | 内容页 blank 范围 | 视觉逐页 |
| --- | --- | --- | --- | --- | --- | --- | --- | --- | --- | --- | --- |
| `ai_ops_market_report.md` | 0 | 6 / 4 | 4 | 34 | 2 | 跳过参考/附录类章节：参考 | 0 / 11（均 RV004） | passed / passed / passed（6/6） | 0.2926–0.5137 | 0.1344–0.2476 | cover 0.0574/0.5002，summary 0.1164/0.2397 |
| `manufacturing_upgrade_brief.txt` | 0 | 7 / 5 | 5 | 24 | 5 | 无 | 0 / 8（RV004×7、RV005×1） | passed / passed / passed（7/7） | 0.2451–0.2959 | 0.1862–0.2691 | cover 0.0833/0.3981，summary 0.1167/0.2558 |
| `quarterly_review_2026Q3.docx` | 0 | 6 / 4 | 4 | 17 | 2 | 无 | 0 / 5（RV006×2、RV004×3） | passed / passed / passed（6/6） | 0.2535–0.4056 | 0.2076–0.2778 | cover 0.0570/0.5104，summary 0.0969/0.2708 |
| `data_governance_policy_note.pdf` | 0 | 6 / 4 | 4 | 10 | 2 | 无 | 0 / 11（均 RV004） | passed / passed / passed（6/6） | 0.2610–0.2883 | 0.1828–0.2528 | cover 0.0506/0.4117，summary **0.0643/0.5625** |

- 四份交付包均完整生成 `deck.pptx`、`brief.json`、`evidence.json`、`report.json` 与 `preview/slide-N.png`；
  Reviewer `ok=true`、`critical_count=0`；静态门 issues=0、OOXML 预检 ok=True/issues=0、
  真实渲染 `LibreOffice→PDF→PNG` 110dpi 页数与生成页一致、视觉门逐页 issues=[]。
- `manufacturing` 的 RV005 为 P6 stat 条目缺量化值；`quarterly` 的 RV006 为 P4 图面出现状态词「尚未」；
  其余 warning 为描述超过 24 字图面展示上限（RV004），均为非阻断 warning 并已写入 `report.json`。
- 逐页多模态回看（25 页 PNG 全部查看）：
  - `ai_ops`（6 页）：无溢出/重叠；P5 描述与 P6 总结行存在省略号截断（展示压缩），其余版面正常。
  - `manufacturing`（7 页）：无溢出/重叠；P5 stat 标题/说明折行拥挤（如“预计项目一次性投/入”“项目回收期预/计”），
    P6 仅 2 个 stat 条目、版面偏稀（对应 RV005），P7 总结行省略号截断；人工签收重点复核。
  - `quarterly`（6 页）：无溢出/重叠；P4 track 右侧标题单字折行（“化”），P5 仅 2 个 stat 条目，P6 总结省略号截断。
  - `data_governance`（6 页）：**P4「3. Operating Model」左列标题 `Each business domain…` 折成两行溢出
    标题框高度，与下方描述 `owns a data steward.` 发生视觉重叠**（两文本框几何相接于 T=2.85in，渲染时折行
    超出 0.56in 标题框）；P2–P6 多处英文省略号截断（如 `Data...`、`Access review...`）。
  - **门禁归因**：P4 重叠未被当前静态门/视觉门捕获（静态门按几何框未越界，视觉门只看墨迹/空白阈值）；
    这是“门禁通过 ≠ 逐页回看无缺陷”的实证，需后续卡修复/加检，本 docs-only 卡不改生产代码。
- 结论：**Golden B 技术门通过（4/4 rc=0、静态/OOXML/真实渲染视觉门全 passed、Reviewer critical=0、
  源文件只读不变）；但技术门通过 ≠ 正式验收通过**：`data_governance` P4 视觉重叠与多处截断需人工判定
  “需小改”，§5 人评签收表全部仍为“待填”，当前不宣称“可直接交付”。

### 6.4 Golden A 当前状态（2026-12-25，基线 `3454acd`，RF-027 合并前）

- RF-023（`bf8111c`，p:style 保真 + `preserve-layout` optimize）与 RF-026（`6b32e62`，稀疏 cover/summary
  optimize）已合并；默认 `strategy=preserve`、`preserve_theme_shapes=False` 不变，新行为需显式传
  `--preserve-theme-shapes`。
- 在 `3454acd` 干净环境实测 4 份 SV 丑稿：

```bash
pptforge refine transform examples/product/ugly_decks/<deck>.pptx \
  --strategy optimize --preserve-theme-shapes --verify-quality --out-dir <work-tmp>/<deck>
```

  结果 **4/4 rc=2 阻断**：`quarterly_review_ugly.pptx` / `market_insight_ugly.pptx` / `product_launch_ugly.pptx`
  静态门 P3 非雅黑/字号问题 + 视觉门 P4–P6 空页/留白失败；`theme_card_audit_ugly.pptx` 静态门 P3
  字体/字号失败（非雅黑 Consolas、9–11pt 低于 13pt 下限）；4 份均无交付产物（输出目录为空）。
- 根因：原生表格/图表/图片等非文本内容页的 optimize 尚未实现，属 **RF-027（in_progress，未合并）** 范围；
  RF-023/RF-026 只解决主题形状保真、卡片/多栏与稀疏 cover/summary。**Golden A 仍尚未通过**，不宣称
  任何通过结论；RF-027 合并后按 §3 重跑 4 份丑稿、逐页回看与人工评分。

## 7. live LLM 评测与正式验收边界（2026-12-25）

- GEN-005 live 端点评测报告：`docs/reviews/live-eval-2026-12-25.md`；入口与安全说明：
  `docs/reviews/live-eval-README.md`、`examples/product/live_eval/run_live_eval.py`（产物在仓库外临时目录，
  key 仅运行时读取不落库，凭据缺失 `blocked_external` rc=3）。
- 实测结果（诚实引用，不夸大）：生产提示词 plan **4/4** schema 合法、generate **0/4（rc=2）**（Director
  暴露全部骨架而文档交付通路只支持 `table/track/stat/topology`，table 缺表数据等）；诊断约束骨架 prompt
  generate **2/4 rc=0**（1 份视觉门 28.3% > 28% 边界阻断、1 份 cover 长标题静态溢出）；离线规则 fallback
  对照 **4/4 rc=0**（即 §6.3 复跑路径）；生产+诊断共 50 次 live 调用 0 transport/0 JSON 解析失败。
- 边界：F1–F9（骨架契约、table 晚失败、稀疏页/长标题边界、principles 元指令、受保护字段重试、attempts
  可观测性、CA 环境、非确定性）已在报告记录但**未在本基线修复**；诊断实验非生产提示词，不能当作生产
  live 通过。Golden B 的正式验收仍以 §5 人评签收为准；RF-027、人评、C0（fonts/schema 待 root 授权、
  #149 draft 未合并、#1297 旧 inline workflows 临时生效）为当前遗留。

本轮不宣称任何"可直接交付"结论；人评签收位仍待人工填写，技术门通过不等于正式验收通过。
