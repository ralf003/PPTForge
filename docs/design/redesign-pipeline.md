# AESTH-007b：一条命令端到端重设计交付流水线

- 日期：2026-12-26
- 分支：`agent/aesth007b-redesign-cli-20261226-1350`
- 基线：`origin/main` `8218b48`（STYLE-002 #167、AESTH-005a/005b #164/#166、AESTH-006a/b #163/#165、AESTH-007a #169、AESTH-001..004 已合）
- 更新（AESTH-008，基于 `origin/main` `c002e4e`）：修复真实导出暴露的超密分页过度、稀疏页留白/墨迹不足、`--preview` 视觉门非阻断误导；阈值与角色分档未放宽，标定与实测见 `docs/design/redesign-quality-calibration.md`。
- 更新（AESTH-009，基于 `origin/main` `390cab3`）：用户模板/源稿品牌 tokens（色板/字体/画布）实际注入 STYLE-002 HTML、snapshot 与原生 PPTX，优先级 `用户模板 > 显式 style > 源稿品牌 > 内置预设`；详见 `docs/design/template-brand-injection.md`。
- 范围：`src/pptforge/design/redesign.py`、`src/pptforge/design/html_template.py`、`src/pptforge/cli.py`、`src/pptforge/design/__init__.py`（薄导出）、`tests/test_aesth007b_redesign_pipeline.py`、`tests/test_aesth008_redesign_quality.py`、`tests/test_aesth009_template_injection.py`、本文件、校准文档与 `docs/design/template-brand-injection.md`。
- 不变量：不新增依赖（仍仅 python-pptx / PyYAML / Pillow）、不改 adapters/editability/critics 核心逻辑、不改旧测试、源文件只读、无联网/LLM/浏览器依赖。

## 1. 目标与总体架构

把旧 PPT / 文档一条命令重设计成可交付包：`DeckOutline` → 内置三风格（editorial/swiss/technical）HTML + 原生可编辑 PPTX → 设计评审 / 可编辑语义门 / 质量门 → 原子交付包。

```
source (.pptx | .md/.txt/.docx/.pdf，只读)
  │  AESTH-007a outline_from_pptx / outline_from_document（asset_dir=None，不导出私有资产）
  ▼
ContentOutlineResult(outline=DeckOutline, provenance, warnings, unsupported)
  │
  ├─ AESTH-004/006b resolve_design_source(template, source_deck, style=explicit, default=swiss)
  │    priority: user_template > user_style > source_theme > preset_style
  │    → DesignSource (provenance/notices/metadata/tokens) + render_style_id + review profile
  │    → design_source_allowed_font_families + design_source_to_gate_policy（fonts/reading/size）
  │    → AESTH-009 resolve_brand_injection(render_style_id, brand_tokens=design_source)
  │       色板/字体/画布安全校验、WCAG 修正/回退与 warnings；模板最高优先级
  ▼
离线主路径（无浏览器/无 Playwright）
  outline_to_snapshot(outline, render_style_id, brand_tokens=...)  ──▶ STYLE-002 规范 snapshot（含品牌色/字体）
  render_html_deck(outline, render_style_id, brand_tokens=...)    ──▶ deck.html（1920×1080，CSS 变量+品牌元数据）
  convert_html_to_native(snapshot, canvas, policy) ──▶ 原生可编辑 deck.pptx（品牌色/字体/画布实际写入）
  ▼
验证与评审
  adapter gates（static / ooxml / semantic / policy）
  evaluate_editability(deck.pptx, policy=design_source_to_gate_policy(...))
  review_deck(deck.pptx, profile=design_source_to_review_profile(...)) → design-review.json + appendix
  可选 --preview：soffice→pdftoppm 渲染 PNG + contact sheet；visual gate 作为阻断硬门（失败 rc=2 不交付）
  ▼
原子交付包 out_dir/：deck.pptx、deck.html、outline.json、design-review.json、
  editable-map.json、conversion-report.json、report.json、[preview/、contact-sheet.png]
```

### 1.1 离线主路径与 live HTML 路径

- 默认主路径完全离线：直接使用 STYLE-002 的 `outline_to_snapshot(outline, style_id)` 生成规范 snapshot，交给 AESTH-005a/b 的 `convert_html_to_native(snapshot, out_dir, canvas=..., policy=...)`，**不需要浏览器、Playwright 或网络**。
- 同时调用 `render_html_deck(outline, style_id)` 产出独立静态 `deck.html`（1920×1080，样式内联，含 `data-notes`），供预览/审阅/后续 live HTML 交付。
- AESTH-005b 的 HTML/blueprint 输入路径未在默认主路径使用，也未在本次新增 live 浏览器提取；后续若需要 live HTML 截图/交互审阅，可在不改交付包契约的前提下作为可选前置步骤接入。

### 1.2 超密要点页自适应布局与确定性续页回退

真实旧 PPT 常把一页塞入大量要点（如实测 14 页私有稿中单页 34 条）。AESTH-008 起先在版式层消化密度，仅在仍存在文本框重叠时才续页：

- **swiss 密集要点（>12 条）**：自适应多栏流式布局（按估算高度在 3/4/5 栏中选择，字号从正文 36px 逐档降到 footnote 26px；列顶与列间细线构成可见网格；编号与正文横向并列），不再使用固定行高网格。实测 34/31 条单页在一个 content 区域内完成转换，不触发续页；`report.outline.slides` 保持 14。
- **editorial 密集要点（>12 条）**：2 栏流式布局 + 实心强调色编号块，字号自适应；**swiss 稀疏要点（<=6 条）**：全宽编号行 + 强调色编号块 + 顶部细线，正文先尝试单行安全宽度拟合，长条目回退多行 `fit` 并用 `fit_height` 按实际换行计算框高（不超过行内可用高度，必要时回退 3 栏网格避免溢出）；**单文本页**：standalone statement 布局（大字号、垂直居中、实心面板承载正文）；**swiss section**：标题用多行 `fit` + `fit_height(max_h=260)`（短标题仍可单行安全拟合），按实际换行高度设置标题框。所有布局文本均为原生可编辑文本框/形状。
- 仅当首次原生转换仍因文本框重叠失败时触发回退；依次尝试每页上限 **24、18、12、8** 条（容量高于旧 12/8，避免把 14 页密集稿放大到 31 页）；分块按页数均衡（如 34 条上限 24 → 17+17 两页）；续页使用 `dataclasses.replace` 保留 `SlideElement`/`SlideSpec`/`DeckOutline` 全部现有与扩展字段（含 notes/subtitle/action_title/kicker 及未来/子类字段）；
- 只拆分"单 elements 且 kind=bullets、条数超上限"的 slide：保留原 role/notes/action_title/subtitle/kicker 与全部条目顺序；首个续页保留原标题，后续页标题追加 `（续N）`；
- 拆分后重新 `outline_to_snapshot` + `convert_html_to_native`，HTML/outline.json 均以最终大纲为准；
- `report.outline.adapted=true`、`report.outline.adaptations` 记录 `{page, items, pages}`（只含结构计数，不含正文），limitations/warnings 明确标注；
- 回退后仍失败则按常规质量门失败处理（rc=2，无残留）。非重叠门禁失败不触发此回退。

## 2. 主 CLI 契约

```bash
pptforge redesign <source> --out <dir> [options]
```

| 选项 | 默认 | 说明 |
| --- | --- | --- |
| `<source>` | 必填 | `.pptx` / `.md` / `.txt` / `.docx` / `.pdf`（只读；缺失/空/损坏/不支持扩展名显式报错） |

| `--out DIR` | 必填 | 交付目录；成功时原子替换受管交付文件并保留无关用户文件；失败不产生/不覆盖已有交付；不能包含源文件 |
| `--style editorial\|swiss\|technical` | 自动 | 不传时按优先级自动解析（见 §3）；无显式风格且无模板/源品牌时预设回退 `swiss`；未知值由 `get_stylepack`/`resolve_design_source` 校验并 rc=2（不使用 argparse choices） |
| `--template PPTX` | 无 | 用户模板（只读；拒绝位于 `--out` 内或与 `--report` 同路径）；最高优先级注入主题色/字体/安全画布 tokens；不克隆母版/版式几何/主题 XML，边界写入 report/design-review limitations；缺失/损坏 rc=2 无残留 |
| `--canvas standard\|wide` | 省略自动 | 显式指定 `standard=13.333×7.5in` / `wide=20×11.25in`；省略时若模板/源稿品牌画布为安全 16:9（≥13.333in）则继承，否则默认 `wide`；未知值由 `_validate_canvas` 校验并 rc=2（不使用 argparse choices） |
| `--preview` | 关 | 用现有 render/preview（soffice→pdftoppm）生成逐页 PNG + contact sheet，并执行**阻断式视觉门**（`quality.visual.blocking=true`，未通过 rc=2、不产生/不覆盖交付）；工具缺失显式报错 rc=2 |
| `--dpi N` | `110` | 预览 DPI（72..300；CLI 解析整数后由 `validate_dpi` 校验，非整数/越界 rc=2） |
| `--profile NAME` | 自动映射 | 覆盖评审 profile（内置 editorial/consulting/swiss/technical/executive）；未知值 rc=2 |
| `--report FILE` | 无 | 额外写 `report.json` 副本（必须在交付目录外、不能是源文件）；与交付同事务提交/回滚 |
| `--json` | 关 | stdout 只输出纯 JSON 摘要（含 ok/status/style/origin/slides/quality_ok/review_verdict/warnings/limitations/artifacts）；失败时 stdout 为空 |

- 成功：rc=0；普通模式输出完成摘要、质量门结论（`--preview` 时含“渲染视觉门”）、评审 verdict、限制、预览路径（如启用）。警告只打印分类汇总，不逐条倾倒源装饰形状提示。
- 所有失败（参数错误、缺失/空/损坏/不支持输入、未知 style/profile、非法 canvas/dpi、模板错误、模板/源只读冲突、adapter 硬门失败、可编辑语义门失败、渲染工具缺失/渲染失败、提交失败）：rc=2，stderr 以 `错误：` 开头，stdout 为空。
- `redesign` 的 `--style`/`--canvas` 不使用 argparse `choices`，`--dpi` 以字符串接收后在 `_cmd_redesign` 解析，`--out` 缺失也在 `_cmd_redesign` 显式报错；非法参数均经命令错误处理返回 2，不输出 argparse usage/不抛出 `SystemExit`（`main` 仍保留对解析器 `SystemExit` 的统一兜底）。
- `--out` 在 `Path` 转换前检查原始字符串：`""`/全空白直接参数错误 rc=2，stdout 空且不向 CWD 写任何产物；显式 `--out .` 按原始值区分并仅在源/模板不在该目录树内时允许。
- 旧命令（`build/doctor/plan/generate/refine/design html-to-pptx` 等）行为与旧测试不变。

## 3. 设计来源优先级与限制

复用 AESTH-004 `resolve_design_source(template_path, source_deck_path, style_id, default_style="swiss")`：

1. **用户模板**：提供合法 `.pptx` 模板时解析其 provenance（sha256、母版/版式/主题/画布/Logo/字体等 metadata 与 notices）；优先于显式风格；
2. **显式风格**：`--style editorial|swiss|technical`（无模板时生效）；
3. **源稿品牌**：输入为 `.pptx` 且检测到非 Office 默认品牌主题时解析 source_theme；
4. **内置预设**：无上述来源时回退内置 `swiss`（文档输入无源 PPT 品牌时走此路径）。

AESTH-009 起，`resolve_design_source` 解析出的模板/源稿品牌 tokens 会实际注入 STYLE-002 渲染，同时保留三风格排版语法：

- **优先级**：`user_template > user_style（显式 --style）> source_theme > preset_style`。模板存在时，即使同时给 `--style` 也使用模板色板/字体/安全画布，`--style` 仅决定版式语法（`render_style`）；无模板时显式 `--style` 覆盖源稿品牌；只有无模板且无显式 style 的源 PPTX 才注入源稿品牌；无品牌来源回退内置风格 tokens。
- **token 注入**：从 `DesignSource.tokens` 提取 9 个语义色板 token、display/body/mono 字体栈与画布；通过可选参数 `brand_tokens`/`overrides` 注入 `render_html_deck` 与 `outline_to_snapshot` 的 `_Context` / CSS 变量（`--color-*`、`--font-*`、品牌/画布 metadata 属性），并落到 snapshot 颜色/字体与原生 PPTX 实际形状填充、文本颜色与字体名（latin/ea/cs）。
- **对比度安全**：按 stylepack 同一套 9 项 WCAG 检查校验注入色板；不足时优先按内置安全 token 局部修正，仍不满足则整体回退内置风格安全色板；warning 记录失败 pair 与处理结果，不产出不可读稿。缺字段回退默认并记录 warning/limitation。
- **字体策略**：仅允许 PowerPoint 静态门/`allowed_font_families` 认可的 Microsoft YaHei 体系字体名；不允许的字体回退内置风格字体栈并记录 warning；`design_source_allowed_font_families` 机制不变。
- **画布**：模板/源稿 slide size 仅在 16:9（±0.5%）且宽度 13.333–40in（含边界）时继承；显式 `--canvas` 优先于自动继承（report 记录未采用品牌画布，`render_html_deck` 接收 effective canvas 使 `deck.html` CSS/data 属性与报告/原生画布一致）；品牌 payload 不安全尺寸回退默认 `wide` 并记录 warning，显式 `overrides.canvas` 违反同一策略直接抛 `DesignValidationError`；HTML 固定 1920×1080 布局，画布尺寸经 snapshot 转换写入原生 PPTX 实际页面尺寸。
- **明确边界**：只注入主题色/字体/画布 tokens，**未将模板/源稿母版、版式几何、主题 XML 与图片资产克隆到输出**，不声称完整套用模板母版外观；`report.design.brand_injection`、`limitations`、`warnings` 与 design-review appendix 如实记录（模板/源稿限制文案保留“未将”说明）。
- 没有静默降级：模板/源文件缺失或损坏由 `resolve_design_source`/输入校验显式报错 rc=2；模板解析 notices（如 DS004/DS006/DS007）保留在 `design.notices`；模板路径/内部路径不进入 HTML/报告/CLI 输出。
- 评审 profile：默认 `design_source_to_review_profile(design_source)`（user_style/preset 映射对应 stylepack profile；template/source_theme 映射 consulting；`--profile` 可覆盖）；adapter/design 门禁策略通过 `design_source_allowed_font_families` + `design_source_to_gate_policy` 带入 allowed_font_families、font_size_mode（projection/reading）、reading_min_font_pt 与字号下限，避免默认 YaHei heuristic 误杀真实字体。

## 4. 质量门、评审与失败语义

### 4.1 阻断硬门（任一失败 → rc=2，无交付残留/不覆盖已有交付）

- 输入/输出路径/参数校验；
- 源文件抽取与大纲校验（AESTH-007a）；
- 原生转换 adapter gates：`static_ok`、`ooxml_ok`、`semantic_ok`、`adapter_policy_ok`、`editability_ok`（`convert_html_to_native` 自身失败会直接抛 `HtmlToNativeError`；报告缺失 `gates` 或 `gates` 非 Mapping 时抛 `RedesignError(code="quality_gate_failed")`，不静默跳过；必需 gate 值必须为布尔 `true`）；
- 可编辑语义门：`evaluate_editability(deck.pptx, policy=design_source_to_gate_policy(...))`（文本可编辑比例、原生对象比例、notes 覆盖、字体白名单/字号分档等）；写包与提交前再次断言 `report.quality.ok=true` 且 `status=passed`，否则阻断；CLI 仅在 `quality.ok=true` 时打印成功并返回 0；
- `--preview` 渲染可用性与**渲染视觉门**：缺 soffice/pdftoppm、渲染失败、页数与大纲不一致、视觉门未通过（`quality.visual.ok != true`）→ 抛出 `RedesignError(code="quality_gate_failed")` / rc=2，不写交付、不覆盖已有交付，CLI 不打印“质量门通过”；`blocking_gates` 在 `--preview` 时加入 `"visual"`；
- 交付包提交事务失败 → 回滚并 rc=2；`_cmd_redesign` 对任何非 `quality.ok=true` 结果输出 `错误：` 并返回 rc=2。

### 4.2 设计评审（离线 heuristic，advisory 记录）

- 调用 `review_deck(deck.pptx, profile=...)` 生成 `design-review.json`，并通过 `attach_review_appendix` 写入 `design_source`、provenance（源/格式/摘要/OUTLINE sha/渲染风格/画布/引擎版本）、limitations、adaptations、可编辑门结果、渲染摘要。
- 离线 `HeuristicCritic` 无 VLM/人工视觉确认，verdict 典型为 `needs_human`（置信度 < 0.70）；实测 STYLE-002 表格/装饰形状在 editorial/technical 可能触发 `SLOP002` 启发式假阳性（合成表格用例已复现），因此 **review verdict 不阻断交付**：
  - `report.quality.design_review.blocking=false`、`advisory=true`；
  - verdict=fail 时如实写入 `report.review.verdict`、`report.quality.design_review.ok=false`、limitations 与 warnings，要求人工复核 `design-review.json`；
  - 不把 review 伪报为 pass。
- 阻断判据始终是 §4.1 的 adapter gates + 可编辑语义门。

### 4.3 `--preview` 视觉门（阻断硬门，不假通过）

- 渲染 PNG/contact sheet 后运行 `run_visual_gates`（按最终 outline 角色映射 cover/section/summary/content），指标写入 `report.quality.visual` / `report.preview.visual`（status=`passed|issues`、ok、blocking=true、issues、逐页 ink_ratio/max_empty_ratio）。
- **阈值与角色分档保持 `gates/visual.py` 既有标定，不放宽**：内容页 ink≥15% 且最大空白块≤28%；cover 2%/72%、section 2%/70%、summary 2%/60%；深底满版页沿用既有防假红豁免。空白/极低墨迹页仍会被判失败（见 `tests/test_aesth008_redesign_quality.py`）。
- 修复靠布局与排版而非放宽门禁：swiss section 改为“标题 + 实心强调色章节号面板”，单文本页改为大字号实心 statement 面板，稀疏要点页改全宽编号行+强调色编号块，密集要点页自适应多栏；生成前按原生 converter 的实际换行/扩宽阈值拟合单行/换行，避免溢出与重叠。
- 语义：`--preview` 时视觉门是**阻断门禁**。`quality.visual.ok != true` → `RedesignError(code="quality_gate_failed")`，rc=2，不提交/不覆盖交付包，不打印“质量门通过”；成功时 `quality.blocking_gates` 含 `"visual"`，CLI 明示“渲染视觉门通过”。
- 未使用 `--preview` 时 `visual.status="not_run"`、`blocking=false`，limitations 明确说明未执行视觉门；`report.quality.ok/status=passed` 仅代表已执行的阻断门全部通过。

### 4.4 原子交付与不覆盖语义

- 所有抽取/转换/评审/渲染在系统临时目录完成；全部硬门通过后才进入提交。任何失败都不触碰 `--out` / `--report`。
- 提交前预检：`--out` 不是符号链接/文件；受管文件名（固定 7 文件 + `contact-sheet.png`）不得被目录/符号链接占用；已有 `preview/` 只允许包含 `slide-N.png` 或 `contact-sheet.png`，否则拒绝覆盖；`--report` 必须在交付目录外、不是符号链接/目录、不能等于源文件。
- 成功提交：在目标同文件系统 staging + 备份/回滚事务；替换受管交付文件，保留交付目录内无关用户文件；新交付未包含 `preview/` / `contact-sheet.png` 时清理旧的多余受管预览产物；`--report` 副本与交付包同事务提交/回滚；成功覆盖已有文件后删除 out 备份目录与唯一 report 备份目录（无 `.redesign-backup-*` / `.<name>.redesign-bak-*` 隐藏目录残留）；失败时尽力恢复旧 report/out，并清理 staging/临时文件/已恢复的备份目录；若旧受管交付文件或旧 report 的回滚恢复本身失败，则保留对应备份目录（错误消息含真实备份路径）以便人工恢复，并跳过新建父目录清理；失败清理新建空父目录。
- `--report` 临时文件使用 `tempfile.mkstemp(prefix=f'.<name>.redesign-', suffix='.tmp', dir=<report 父目录>)` 以 O_EXCL 创建唯一随机文件，经 fd 写入 + `fchmod(0o644)` + `fsync` 后 `os.replace` 原子提交；备份使用 `mkdtemp` 唯一目录；不调用会跟随 symlink 的 `shutil.copyfile`/`os.chmod` 于可预测路径，预置 PID 可预测 symlink 不会写穿受害者文件。
- 模板只读保护：`--template` 路径纳入 `_resolve_out_paths` 校验，拒绝模板位于 `--out` 树内（含受管名如 `out/deck.pptx`）或 `--report` 与模板同路径，与源文件只读规则一致；校验失败不触碰模板/输出。
- 失败清理顺序：`_commit_package` 在 `finally` 中先清理 report 临时文件、备份目录、staging/备份目录，再清理本次新建的空父目录；仅在回滚恢复报告备份本身失败而保留备份时跳过父目录清理，避免残留新建父目录或误删待恢复备份。
- `design-review.json` 统一脱敏：写入交付包前对 `write_review_json` 输出做 `sanitize_json_value` round-trip 并用 `DeckDesignReview.from_dict` 重新校验 schema 后再写出，与 `report.json`/`conversion-report.json` 一样不含绝对路径/凭据模式。
- 源文件全程只读（测试核对 sha256 不变）；`--out` 不得包含源文件。

## 5. 交付包 schema

固定文件（全部确定性写入，JSON 为 `ensure_ascii=False, sort_keys=True, indent=2` + 末尾换行）：

| 文件 | schema / 内容 |
| --- | --- |
| `deck.pptx` | STYLE-002 snapshot 离线转换的原生可编辑 PPTX（画布默认 wide；模板/源稿安全画布可按优先级继承，如 16×9；全部文字/数字/表格文本/图表数据/notes 原生可编辑；模板/源稿品牌色与允许字体名实际写入形状/文本；不克隆母版/版式 XML） |
| `deck.html` | STYLE-002 静态 HTML：1920×1080、样式内联、`data-pptf-style`、`data-notes`（每页）、无 `<script>`/无外链资源标签；品牌注入时 `--color-*`/`--font-*` 与 `--pptf-brand-*`/`data-pptf-brand-*`/`data-pptf-canvas-*` 反映模板/源稿 tokens |
| `outline.json` | 最终渲染所用 `DeckOutline.to_dict()`（纯 STYLE-002 大纲 schema；可直接 `DeckOutline.from_dict`；若触发超密续页则为拆分后大纲） |
| `design-review.json` | `DeckDesignReview` schema + `appendix`：`design_source`、`brand_injection`、`provenance`（含 canvas/canvas_size）、`limitations`、`editability`、`semantic_gate`、`render`、`adaptations`、`warnings_count` |
| `editable-map.json` | AESTH-005a/b adapter editable map（`schema_version=1`、`adapter=slideforge_native`、逐页/逐元素原生映射；源转换为 `editable_map.json` 后规范命名为 `editable-map.json`） |
| `conversion-report.json` | AESTH-005b 转换报告（`bridge=html_native`、`source.kind=snapshot`、gates、native_ratio/text_editable、warnings、skipped、font_policy 等） |
| `report.json` | 交付总报告（见下） |
| `preview/slide-N.png` + `preview/contact-sheet.png` | 仅 `--preview`：真实渲染逐页 PNG 与联系表 |
| `contact-sheet.png` | 仅 `--preview`：contact sheet 的包根副本（便于直接定位） |

`report.json` 关键字段：

```json
{
  "schema_version": 1,
  "engine_version": "1.0.0",
  "command": "redesign",
  "status": "passed",
  "versions": {"pptforge": "...", "redesign_engine": "1.0.0", "content_outline_engine": "...", "html_template_engine": "...", "stylepack": "..."},
  "source": {"format": "pptx|md|txt|docx|pdf", "sha256": "...", "bytes": 123, "source_slides": 14},
  "design": {
    "origin": "user_template|user_style|source_theme|preset_style",
    "style_id": "swiss|null", "style_version": "...",
    "render_style": "swiss", "render_style_version": "1.0.0",
    "profile_id": "swiss", "profile_version": "...",
    "canvas": {"mode": "standard|wide|custom", "width_in": 20.0, "height_in": 11.25},
    "brand_injection": {
      "applied": true, "origin": "user_template|source_theme|brand_tokens|overrides|null",
      "palette_source": "brand|brand_repaired|overrides_repaired|stylepack|stylepack_fallback|safe_fallback",
      "palette": {"background": "#...", "accent": "#...", "...": "..."},
      "palette_replaced": [], "font_source": "brand|brand_partial|stylepack|stylepack_fallback",
      "font_families": {"display": "...", "body": "...", "mono": "..."},
      "fonts": {"display": ["..."], "body": ["..."], "mono": ["..."]},
      "font_strategy": "...", "canvas": {"applied": true, "width_in": 16.0, "height_in": 9.0, "reason": null},
      "metadata": {"source_kind": "...", "brand_detected": true, "theme_name": "..."},
      "warnings": [], "effective_canvas": {"mode": "custom", "width_in": 16.0, "height_in": 9.0}
    },
    "design_source": {"...": "AESTH-004 DesignSource.to_dict()"},
    "notices": [{"code": "...", "level": "...", "message": "..."}]
  },
  "outline": {"slides": 14, "roles": ["cover", "..."], "sha256": "...", "adapted": false, "adaptations": [], "html_canvas_px": {"width": 1920, "height": 1080}},
  "content": {"source": {}, "warnings": [], "unsupported": []},
  "conversion": {"output_sha256": "...", "native_ratio": 1.0, "text_editable": true, "editable_text_ratio": 1.0, "editable_text_chars": 8683, "gates": {}, "skipped": [], "warnings": [], "metrics": {}, "font_policy": {}},
  "quality": {
    "ok": true, "blocking": true,
    "blocking_gates": ["adapter.static", "adapter.ooxml", "adapter.semantic", "adapter.policy", "editability", "visual"],
    "static": {"ok": true}, "ooxml": {"ok": true}, "semantic": {"ok": true}, "policy": {"ok": true},
    "editability": {"ok": true, "native_object_ratio": 1.0, "editable_text_ratio": 1.0, "notes_page_count": 31, "missing_notes_pages": [], "min_font_pt": 19.32, "fonts": ["Microsoft YaHei"], "font_family_violations": 0, "issues": [], "policy": {}},
    "design_review": {"ok": true, "verdict": "needs_human", "blocking": false, "advisory": true, "heuristic_needs_human": true},
    "visual": {"status": "passed|issues|not_run", "ok": true, "blocking": true, "issues": [], "pages": []}
  },
  "review": {"profile_id": "...", "verdict": "...", "total_score": 100.0, "confidence": 0.6, "redlines": [], "findings": 0, "critical_findings": 0, "needs_human_reasons": [], "input_sha256": "..."},
  "preview": {"rendered": true, "dpi": 110, "pages": [1, 2], "files": ["slide-1.png", "slide-2.png"], "contact_sheet": "preview/contact-sheet.png", "persisted": true, "visual": {}},
  "artifacts": {
    "deck": {"path": "deck.pptx", "sha256": "...", "bytes": 0},
    "html": {"path": "deck.html", "sha256": "...", "bytes": 0},
    "outline": {"path": "outline.json", "sha256": "...", "bytes": 0},
    "design_review": {"path": "design-review.json", "sha256": "...", "bytes": 0},
    "editable_map": {"path": "editable-map.json", "sha256": "...", "bytes": 0},
    "conversion_report": {"path": "conversion-report.json", "sha256": "...", "bytes": 0},
    "report": {"path": "report.json"},
    "preview": {"path": "preview", "files": [{"path": "preview/slide-1.png", "sha256": "...", "bytes": 0}]},
    "contact_sheet": {"path": "contact-sheet.png", "sha256": "...", "bytes": 0}
  },
  "limitations": ["..."],
  "warnings": ["..."],
  "warnings_summary": {
    "total": 194,
    "unsupported": {"total": 189, "by_reason": {"decoration_not_preserved": 109, "unsupported_shape": 80}, "by_source_kind": {"other": 189}, "note": "..."},
    "conversion_warning_count": 5,
    "adaptation_count": 0,
    "visual_issue_count": 0,
    "design_notice_count": 0
  }
}
```

- 报告与 JSON 附录统一脱敏：不含内部临时/staging/绝对路径、不含源正文/标题/备注文本；`report.source` 仅格式/sha256/字节数/源页数；`report.design.design_source` 仅结构化 provenance/metadata/tokens；`report.design.brand_injection` 仅结构化 token 结果/warnings，不含模板路径/文件名；`brand_injection.warnings` 在被拒字体名/自由文本进入 report warning、`brand_injection.warnings`、design-review appendix 前统一脱敏路径/凭据/控制字符（`redact_report_text` + 控制符清理 + 截断）；`content.content.warnings`/`unsupported` 仅结构化映射信息；`report.json` 中不包含交付目录路径。`Limitations` 记录模板/源品牌 token 注入边界（未克隆母版/版式/主题 XML/图片）、WCAG/字体/画布回退、图片占位、图表类型重绘、续页、评审/视觉门说明。
- `warnings_summary` 是给用户/CLI 的分类汇总：`total` 与 `report.warnings` 等长；`unsupported.by_reason/by_source_kind` 仅含脱敏分类计数，不改变 `report.warnings`/`content.unsupported` 的全量结构化记录，也不据此声称文字保真（正文/数字/notes 以 adapter 门与 editability 门校验为准）。
- 确定性：无时间戳、随机量、临时路径；`redesign` 输出端将 `deck.pptx` 规范化 ZIP（条目按文件名排序、`date_time` 固定 `1980-01-01 00:00:00`、固定属性/压缩类型、重写后校验可读性），并同步更新 `conversion-report.json`/`report.json` 的 `output_sha256` 与 design review 的 `input_sha256` 基于规范化后的 `deck.pptx`；同一输入/参数重复运行，固定 JSON 与 `deck.pptx`/`deck.html` 字节一致且跨时间/时区稳定（`--preview` PNG 字节依赖本机 LibreOffice/pdftoppm 版本，不承诺跨机一致）。

## 6. 本地验证记录（不提交私有内容/产物）

### 6.1 合成回归

`tests/test_aesth007b_redesign_pipeline.py`（无 skip）覆盖：合成 PPTX（cover/content/table/chart/notes/summary）端到端交付包与全部 schema；三风格；确定性；md/txt 文档输入；模板来源优先级与限制；源稿品牌 source_theme 限制；`--preview`（注入 fake render 工具，不依赖本机 soffice 即可测）；错误输入与硬门失败 rc=2/无残留/已有交付不被覆盖；预览工具缺失阻断；CLI `--json`/`--report`/重跑替换受管文件并清理 stale preview；超密要点续页保真；outline 纯 schema；源位于输出树拒绝；报告脱敏。

`tests/test_aesth009_template_injection.py`（无 skip）覆盖：合成模板（自定义主色/背景/字体/slide size 16×9）与合成品牌源稿；模板 > 显式 style > 源稿品牌 > 内置预设优先级；HTML CSS/变量/snapshot/原生 PPTX 实际含模板色/字体/画布；源稿品牌注入与无品牌回退默认；WCAG 对比度不足局部修正/回退 warning 与 report limitations；不允许字体/不安全画布/缺字段回退；invalid/damaged/空/错误扩展名模板 rc=2 无残留/不覆盖已有交付/模板只读；模板路径/主题名/内部路径脱敏；三风格语法/native gates/可编辑与确定性；不可信字体警告（控制字符/凭据/路径）在 report/design-review/appendix 的脱敏；显式 `--canvas` 覆盖品牌画布时 HTML effective canvas 与 report/native 一致；`overrides.canvas` 16:9/13.333–40in 策略 `DesignValidationError` 与 13.333/13.33 边界。

### 6.2 真实样例 v2 本地复验（仅本地 `/home/10053917/PPTForge_demo/redesign-v2`，不入库）

干净 venv `/home/10053917/civenv-aesth008` 安装 `.[dev]`，CLI 跑全部 7 稿（真实私有 14 页 PPTX × 3 风格 + `examples/product/source_docs/` 4 份文档 swiss），全部 `--preview`、rc=0：

| 稿件/风格 | 页数 | visual（硬门） | 墨迹范围 / 最大空白 | native_ratio / 可编辑文本 | notes | min_font_pt | review | warnings 分类 |
| --- | --- | --- | --- | --- | --- | --- | --- | --- |
| 私有稿 swiss | **14**（v1 31） | passed（0 issue） | 19.2%–34.2% / 29.7%（cover） | 1.0 / 1.0 | 14/14 | 19.32 | needs_human 100.0 | 194 = 未映射源元素 189（decoration_not_preserved 109 + unsupported_shape 80）+ 转换 5 |
| 私有稿 editorial | 14 | passed（0 issue） | 15.7%–28.4% / 23.6% | 1.0 / 1.0 | 14/14 | 19.5 | needs_human 100.0 | 193 = 未映射源元素 189 + 转换 4 |
| 私有稿 technical | 14 | passed（0 issue） | 9.7%–25.6% / 31.7%（深底豁免） | 1.0 / 1.0 | 14/14 | 17.94 | needs_human 100.0 | 193 = 未映射源元素 189 + 转换 4 |
| doc-md（AIOps 报告）swiss | 14 | passed | 19.9%–38.2% / 34.2% | 1.0 / 1.0 | 14/14 | 20.25 | needs_human 98.2 | 3（转换提示） |
| doc-txt（制造升级说明）swiss | 15 | passed | 15.9%–39.5% / 27.6% | 1.0 / 1.0 | 15/15 | 21.0 | needs_human 94.6 | 3（转换提示） |
| doc-docx（季度复盘）swiss | 11 | passed | 15.9%–40.5% / 26.3% | 1.0 / 1.0 | 11/11 | 20.25 | needs_human 96.4 | 3（转换提示） |
| doc-pdf（数据治理说明）swiss | 13 | passed | 16.8%–33.8% / 26.9% | 1.0 / 1.0 | 13/13 | 21.0 | needs_human 94.6 | 3（转换提示） |

- v1 私有稿对照：swiss 14→31 页且 visual issues=13、editorial visual issues=1、technical visual issues=0；v2 均 14 页、0 issue、review 仍为 `needs_human`（不伪装 pass）。
- 私有稿 189 个非文本 "other" 装饰形状由 AESTH-007a 记为 `content.unsupported`，按 `by_reason` 汇总在 `warnings_summary`；正文/数字/notes 经 adapter editability 与 semantic 门核对（notes 14/14、native=1.0、editable_text_ratio=1.0）。
- 文档输入 v2 的 review 仅剩风格层级提示 `HIER003`（advisory，非阻断，verdict 仍为 needs_human；最高分稿件为 98.2，非 100）；不把 advisory 伪报为 pass。
- 本机未验证 PowerPoint 桌面端渲染；预览 PNG 依赖本机 LibreOffice/pdftoppm。模板/源品牌母版/版式几何仍未注入（色板/字体/安全画布 tokens 已注入，见 §3/§7）。

### 6.3 真实模板注入本地复验（AESTH-009，仅本地 `PPTForge_demo/redesign-template-v1`，不入库）

干净 venv `/home/10053917/civenv-aesth009` 安装 `.[dev]`，用真实私有 14 页 PPTX + 本地自建合成模板（`Microsoft YaHei UI`、主色 `0F5C99`、背景 `F5F1E8`、前景 `112233`、16×9in）执行：

```bash
pptforge redesign <私有稿.pptx> --template <synthetic_brand_template.pptx>   --style swiss --out <local>/redesign-template-v1/ --preview
```

结果：rc=0；`origin=user_template`、`render_style=swiss`、`canvas={mode:custom,width_in:16.0,height_in:9.0}`；`brand_injection.palette_source=brand`（无回退）、`font_families={display/body/mono: Microsoft YaHei UI}`、`canvas.applied=true`；静态/OOXML/语义/策略/可编辑语义/渲染视觉门全通过（14 页、0 visual issue；墨迹 18.6%–33.1%、最大空白 34.9%）；`native_ratio=1.0`、可编辑文本比例 1.0、notes 14/14、min_font_pt=13.0；`deck.pptx` 实际 16×9in，slide XML 含 `F5F1E8`/`0F5C99`/`112233`/`445566` 与 `Microsoft YaHei UI`（latin/ea/cs 均为模板字体）；`deck.html` 含对应 `--color-*`/`--font-*` 与 `data-pptf-brand-*`/`data-pptf-canvas-*`；模板字节只读未改动；report/design-review 无模板路径/私有路径。warnings 194 = 未映射源元素 189（decoration_not_preserved 109 + unsupported_shape 80）+ 转换 4 + 模板注入提示 1。`needs_human` 仍为离线 heuristic advisory。

与既有 swiss 视觉对照显示，模板注入只替换配色/字体/画布与元数据，不改写 swiss 版式语法，密集旧稿的既有内容密度表现与注入前一致；视觉硬门（结构阈值）通过，最终视觉美学仍保留人工确认位。

### 6.4 验证命令

```bash
TMPDIR=/home/10053917/tmp-aesth009 /home/10053917/civenv-aesth009/bin/ruff check src tests
TMPDIR=/home/10053917/tmp-aesth009 /home/10053917/civenv-aesth009/bin/mypy src
TMPDIR=/home/10053917/tmp-aesth009 /home/10053917/civenv-aesth009/bin/pytest
```

## 7. 已知边界与残余限制

1. 用户模板/源稿品牌已注入主题色/字体/安全画布 tokens（含 WCAG/字体/画布回退），但**不克隆母版、版式几何、主题 XML 与图片资产**；STYLE-002 排版语法仍由内置三风格决定，不静默假称完整套用模板母版外观。
2. 图片元素仅保留 STYLE-002 占位框 + 相对路径文本，不导出/内嵌源图片二进制；图表按 STYLE-002 原生柱/条重绘，原图表类型不保留（数据保留）；源稿非文本装饰形状可能被记为 unsupported。
3. 超密要点页优先由 swiss/editorial 自适应多栏布局在单页消化（方向：保持原页数）；仅在仍重叠时按 24/18/12/8 条上限均衡续页，页数可能与源稿不再一一对应；条目/顺序/notes 全量保留。
4. 离线 HeuristicCritic 不替代人工/VLM 审美确认；其 `SLOP002` 对 STYLE-002 表格/装饰形状可能假阳性（editorial/technical 合成表格用例复现），当前为 advisory，不阻断硬门，需人工复核 design-review。
5. 视觉门阈值未改动（内容页墨迹 ≥15%、最大空白 ≤28%；cover/section/summary 分档），`--preview` 下已作为阻断硬门；标定依据与逐项修复见 `docs/design/redesign-quality-calibration.md`。文档输入 residual `HIER003` 为 advisory 提示，不影响硬门。
6. 默认无 live HTML/浏览器提取路径；`deck.html` 为静态独立审阅产物。预览 PNG 字节依赖本机 LibreOffice/pdftoppm 版本。
7. 字体仅写 OOXML 字体名（Microsoft YaHei 体系，含模板/源稿允许的 `Microsoft YaHei UI`/`微软雅黑` 等别名），不打包字体；模板字体不在允许清单时回退风格默认字体栈并记录 warning；查看端缺字体时由系统回退。
8. 不改 `pyproject.toml` 依赖、C0/`examples/**`/`docs/overnight/**`/`.kilo/**`、旧测试、adapters/editability/critics 核心逻辑。
