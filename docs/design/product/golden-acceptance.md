# Golden 验收：双场景交付级 A/B（SV-001）

状态：**语料与验收入口已建立；Golden A / Golden B 验收均尚未通过**（2026-12-24 18:10 CST，基线 `origin/main=12fee16`）。
关联：`docs/design/product/README.md`、`requirements.md`、`solution-design.md`、`delivery-plan.md`；
实现卡：RF-022 / RF-023（场景 A）、GEN-001 / GEN-002 / GEN-003 / GEN-004（场景 B）。

> 诚实声明：本文件只把**当前 main 已具备**的能力写成可用命令；依赖 RF-022/RF-023/GEN-001/GEN-002/GEN-003
> 的步骤明确标注"待实现"，不把目标命令写成当前可运行能力，也不把语料本身当作验收通过证据。

## 1. 语料清单与复现

唯一生成入口（仅标准库 + 已声明依赖 python-pptx/Pillow，不新增依赖；固定内容、坐标、像素与 zip 时间戳，重复运行字节一致）：

```bash
python3 examples/product/generate_fixtures.py
# 可选输出目录（验收时建议写到临时目录，避免污染仓库）：
python3 examples/product/generate_fixtures.py --out-dir /tmp/golden-corpus
```

### 1.1 Golden A 语料：`examples/product/ugly_decks/`（3 份真实丑稿）

| 文件 | 页序 | 刻意保留的"丑"与覆盖面 |
| --- | --- | --- |
| `quarterly_review_ugly.pptx` | 6 页 | 封面+混乱文本+原生表格+原生柱状图+裁切/旋转图片与溢出重叠文本+稀疏结论；Comic Sans MS/Arial 混用，8–16pt 乱字号 |
| `market_insight_ugly.pptx` | 6 页 | 封面+混乱文本+合并单元格表格+原生折线图+裁切/旋转图片与溢出重叠文本+稀疏结论；Times New Roman/Verdana/SimSun 混用 |
| `product_launch_ugly.pptx` | 6 页 | 封面+混乱文本+合并单元格表格+原生饼图+裁切/旋转图片与溢出重叠文本+稀疏结论；Calibri/Georgia/Comic Sans MS 混用 |

每份 6 页的统一结构（坐标/文本可在生成脚本 `DECKS` 中审阅）：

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
| 渲染 | PPTX→PDF→PNG | `soffice --headless --convert-to pdf ...` + `pdftoppm -png -r 110 ...`；`pptforge refine transform ... --preview` 或 `pptforge verify ...` | 生成逐页 PNG，页数与角色一致 |
| 视觉门 | 空页与最大空白块，按页型分档 | `pptforge check-visual <pngs> --roles cover,content,...`；库函数 `run_visual_gates` | 每页通过对应 role 阈值：content 墨迹≥15%/空白≤28%，cover 2%/72%，summary 2%/60% 等 |
| 渲染回看 | 逐页多模态/人工回看 | 人工查看渲染 PNG + `notes`/报告 | 无溢出、无重叠、无异常留白；数字/引用/表格/图表/图片内容一致；字体回退如实记录 |
| 人评签收 | 视觉美学最终确认位 | 人工填写签收表（§5） | 每份产物记录"可直接交付 / 需小改 / 不可用"及理由 |

渲染环境注意：本机 LibreOffice 排版不等同 Microsoft PowerPoint；若 `fc-match "Microsoft YaHei"` 未命中
（例如 CI 缺字体），渲染字形回退需在证据中注明，不能宣称与 PowerPoint 逐像素一致。
`docs/design/render-verification.md` 记录的本机环境曾命中 `msyh.ttc`，以每次实测 `pptforge doctor` 输出为准。

## 3. Golden A：已有 PPT 优化验收入口

### 3.1 当前可执行命令（基线 `12fee16`）

```bash
python3 examples/product/generate_fixtures.py
pptforge doctor

# 逐份丑稿执行（以 quarterly 为例；其余换文件名）
mkdir -p /tmp/golden-a/quarterly
pptforge refine diagnose examples/product/ugly_decks/quarterly_review_ugly.pptx \
  --report /tmp/golden-a/quarterly/diagnose.json \
  --markdown /tmp/golden-a/quarterly/diagnose.md
pptforge refine plan examples/product/ugly_decks/quarterly_review_ugly.pptx \
  --strategy optimize --out /tmp/golden-a/quarterly/plan.json
pptforge refine transform examples/product/ugly_decks/quarterly_review_ugly.pptx \
  --strategy optimize --out-dir /tmp/golden-a/quarterly/deliver --preview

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

# 静态门（Python API；RF-022 接入后应直接进入 report.json.quality）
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

### 3.2 验收通过标准（依赖 RF-022 / RF-023 完成后生效）

对 3 份丑稿，每份必须同时满足：

1. **内容与对象保真**：文本、数字（如 `12.5%`/`96%`/`7,430`）、表格（列宽/合并/样式）、图表（类型/系列/分类）、
   图片（裁切/旋转/alt）、备注不静默丢失；`report.json` coverage 中 `unsupported=0`，`needs_user` 若有必须显式接受。
2. **优化覆盖**：RF-023 完成后，表格/图表/图片/不规则文本页也应按确定性策略重排或明确 needs_user；
   不能只重排第 2 页而把其余丑页原样保留（当前正是如此，故尚未通过）。
3. **静态门**：产物 `run_gates` issues=0（或 RF-022 定义的全部 critical=0），OOXML `validate_pptx_package` ok=True。
4. **视觉门**：按页型分档逐页通过 `check-visual`；当前基线仅第 2 页（redesign 后）与部分表格页通过，未达标。
5. **逐页回看**：无溢出、无重叠、无大片留白、层级清晰；已知字体回退如实记录。
6. **交付包完整性（RF-022）**：`optimized.pptx`、`report.json`（含 `quality` 门禁结果/失败原因）、
   `content-map.json`、`preview-before/`、`preview-after/` 齐全；硬门失败时不产出假成功交付物；
   渲染不可用时显式 `quality.render=unavailable` 并有 CLI 提示。
7. **人评签收**：每份 deck 经人工确认"可直接交付"或"需小改"并记录（"不可用"即未通过）。

目标 CLI（待 RF-022 实现后核对，当前不可当作已存在）：`transform` 在 `report.json` 写入 `quality` 段并按硬门
阻断/返回非零退出码；`--preview` 与渲染不可用策略保持一致。当前 `transform` 报告**没有** `quality` 段，
不会自动阻断静态/视觉门失败（§6 实测），这是 RF-022 的待办而非既有能力。

## 4. Golden B：文档素材生成验收入口

### 4.1 当前可用（仅语料与基础工具）

```bash
python3 examples/product/generate_fixtures.py
unzip -l examples/product/source_docs/quarterly_review_2026Q3.docx
pdftotext examples/product/source_docs/data_governance_policy_note.pdf - | head
```

当前 `origin/main` **没有** `plan --from`、`generate --from`、`ingest_document` 等实现（GEN-001/GEN-002/GEN-003 待完成；
README 相关超前声明由 DOC-001 收口）。因此 Golden B **尚未通过**，以下为待实现后的目标验收入口：

```bash
# 目标命令（GEN-001/002/003 合并后启用；当前运行会因命令/模块不存在而失败）
pptforge plan --from examples/product/source_docs/ai_ops_market_report.md --out /tmp/golden-b/brief.json
pptforge generate --from examples/product/source_docs/ai_ops_market_report.md \
  --out /tmp/golden-b/deck.pptx --report /tmp/golden-b/report.json \
  --preview-dir /tmp/golden-b/preview
# 其他 3 份素材同样逐一执行：manufacturing_upgrade_brief.txt、
# quarterly_review_2026Q3.docx、data_governance_policy_note.pdf
```

### 4.2 验收通过标准（GEN-001..004 完成后生效）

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

人评签收表（每份产物一行，由人填写）：

| 产物 | 基线/PR | 硬门结果 | 逐页回看 | 签收（可直接交付/需小改/不可用） | 签收人/日期 | 备注 |
| --- | --- | --- | --- | --- | --- | --- |
| 例：`quarterly_review_ugly.pptx` optimize | 待 RF-022/023 | 待填 | 待填 | 待填 | 待填 | 待填 |

## 6. 当前基线实测（SV-001，2026-12-24 18:05 CST）

环境：干净 venv `/tmp/civenv-steward`（Python 3.11.15、python-pptx 1.0.2、Pillow 13.0.0）；
`soffice`/`pdftoppm` 可用（LibreOffice 7.3.3.2）；`pptforge doctor` 报告本地 Microsoft YaHei 可用。
验证工作树 `/tmp/pptforge-sv001`（分支 `agent/sv001-golden-fixtures-20261224-1800`），原始输出在 `/tmp/sv001_run`（未入库）。

| 检查 | 结果（3 份丑稿一致） |
| --- | --- |
| 语料复现 | 两次生成 7 个文件字节一致（唯一内容差异修复后：内嵌图表 xlsx 时间戳已归一） |
| `refine diagnose` | 每份 6 页 34 条发现：ST001×19（非雅黑）、ST002×14（<13pt）、ST005×1（文本估算溢出）、ST006×1（文本框重叠）；符合"丑稿"设计 |
| `refine plan --strategy optimize` | 第 2 页 `action=redesign`/`skeleton=track`；第 3/4/5 页记录 3 条 `OPT-001` fallback（非文本对象）；第 5 页 `action=split`；`needs_user=0`、`unsupported=0` |
| `refine transform --strategy optimize --preview` | 6 页→7 页；`preserved 22/22`、`unsupported 0`、`needs_user 0`；`report.json` **无 `quality` 段**（RF-022 未实现）；单次 `soffice` 偶发 BadWindow 重试后成功 |
| OOXML | 3 份 `optimized.pptx` 均 `validate_pptx_package` ok=True、issues=0 |
| 静态门 | 3 份产物 `run_gates` 各 **25 条 issues**（未重排页保留非雅黑/低字号；RF-022/023 未接入前不阻断） |
| 视觉门 before | 3 份均**未通过**：`quarterly` 失败页 1,2,4,5,6；`market` 失败页 1–6；`product` 失败页 1,2,4,5,6 |
| 视觉门 after | 3 份均**未通过**：仅第 2 页 redesign 后通过（如 `quarterly` P2 墨迹 0.9%→26.4%、空白 51.9%→22.4%），其余仍有 5–6 页失败（留白/空页/未重设计） |
| Golden A 结论 | **尚未通过**：仅文本页 optimize 有效；表格/图表/图片/溢出页待 RF-023，交付级质量门阻断待 RF-022 |
| Golden B 结论 | **尚未通过**：语料已就绪（md/txt/docx/pdf 可验证），摄取/规划/`--from` CLI 待 GEN-001/GEN-002/GEN-003 |

本轮不宣称任何"可直接交付"结论；人评签收位与逐页回看留待实现卡合并后按上述模板补充证据。
