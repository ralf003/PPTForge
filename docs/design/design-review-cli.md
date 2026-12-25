# 设计评审 CLI 与工程能力（AESTH-002）

- 日期：2026-12-26
- 分支：`agent/aesth002-vlm-gate-cli-20261226-0105`
- 基线：`origin/main` `d60b0ab`（AESTH-001 设计评审内核已合并）
- 范围：`src/pptforge/design/**`、`src/pptforge/cli.py`、`tests/test_aesth002_render_review.py`、本文档；不改 C0 路径、不新增依赖、不改既有 report 必填契约。
- 结论：把 AESTH-001 的设计评审内核接成可用工程能力——真实渲染 + contact sheet、可编辑语义门、OpenAI-compatible VLM 视觉评审 adapter、主 CLI `pptforge review <deck.pptx>` 与 `design-review.json` / `critique.md` 输出。

## 1. 架构与数据流

```
pptforge review <deck.pptx>
  ├─ 参数/路径校验（源 PPTX 只读；--report/--markdown 原子写、失败不覆盖）
  ├─ load_profile(--profile)                     内置 editorial/consulting/swiss/technical/executive
  ├─ 选择 critic：heuristic（默认离线）/ replay（离线快照）/ vlm（显式 env）
  ├─ 渲染（默认开启；--no-render 跳过；--critic replay 默认不渲染）
  │    └─ design/render.py → engine/preview.py（soffice → PDF → pdftoppm）
  │         → slide-<页码>.png + contact-sheet.png（Pillow，页码/边距标签）
  ├─ review_deck(deck, renders=..., profile=..., critic=...)
  │    └─ ReviewRequest.render_paths 供 VLM critic 读取逐页图
  ├─ evaluate_editability(deck, policy=...)      可编辑语义门（独立检查）
  ├─ attach_review_appendix(...)                 可选 appendix（旧报告兼容）
  ├─ render_critique_markdown(...)               critique.md（contact sheet 路径相对化）
  └─ --json / --report design-review.json / --markdown critique.md
```

新增模块：

| 文件 | 职责 |
| --- | --- |
| `src/pptforge/design/render.py` | 真实渲染逐页 PNG、确定性命名、单页/全稿、DPI、contact sheet、输出目录校验、`PreviewUnavailableError` 显式失败 |
| `src/pptforge/design/editability.py` | `GatePolicy` / `evaluate_editability` / 确定性 `EditabilityReport` / AESTH-003 报告 hook |
| `src/pptforge/design/vlm_critic.py` | `VLMVisualCritic`（实现 `VisualCritic`）、OpenAI-compatible 多模态调用、严格 JSON 契约校验、超时/重试/响应大小限制、脱敏 |
| `src/pptforge/design/report.py` | `critique.md` 渲染与可选 `appendix` 附加；无绝对路径/密钥 |
| `src/pptforge/design/models.py` / `schema.py` / `review.py` | 仅新增可选字段：`ReviewRequest.render_paths`（内部输入，不序列化）与 `DeckDesignReview.appendix`（可选、不改变旧报告默认输出；`schema_version` 仍为 1） |
| `src/pptforge/cli.py` | 扩展主命令 `review`：`.pptx` 走设计评审；`.yaml/.yml` 等仍走原评审委员会（旧行为/退出码不变） |

公共导出已加入 `pptforge.design.__init__`：`render_deck` / `render_pptx` / `make_contact_sheet` / `RenderResult`、`GatePolicy` / `evaluate_editability` / `EditabilityReport`、`VLMVisualCritic` / `VLMTransport`、`attach_review_appendix` / `render_critique_markdown`。

## 2. CLI 用法

`review` 与既有 YAML spec 的评审委员会命令共存：位置参数以 `.pptx` 结尾时进入设计评审，否则保持原 `pptforge review <spec.yaml>` 行为（原退出码 0/1 不变）。

```bash
# 默认离线（heuristic + 真实渲染）；需要本机 soffice/pdftoppm，缺失显式失败
pptforge review deck.pptx \
  --profile consulting \
  --render-dir out/render \
  --report out/design-review.json \
  --markdown out/critique.md

# 纯离线结构评审（不渲染；无需 soffice）
pptforge review deck.pptx --no-render --json > design-review.json

# 离线回放专家/VLM 快照（默认不渲染；如加 --render-dir 会改变输入 sha 绑定）
pptforge review deck.pptx --critic replay --replay replay.json \
  --report design-review.json --markdown critique.md

# VLM 视觉评审（唯一会发起网络请求的路径；需显式 env）
PPTFORGE_VISION_BASE_URL=https://your-endpoint/v1 \
PPTFORGE_VISION_API_KEY=... \
PPTFORGE_VISION_MODEL=your-vision-model \
pptforge review deck.pptx --critic vlm --report design-review.json --markdown critique.md

# 可编辑语义门阻断（未通过强制 verdict=fail、rc=2）
pptforge review deck.pptx --no-render --require-editable --min-native-ratio 0.85
pptforge review deck.pptx --no-render --native-mode          # 0.85 + 要求逐页 notes
```

| 参数 | 默认 | 说明 |
| --- | --- | --- |
| `--profile` | `consulting` | 内置 5 套 profile：`editorial` / `consulting` / `swiss` / `technical` / `executive`；未知 profile 报错 rc=2 |
| `--critic` | `heuristic` | `heuristic`（离线确定性代理）/ `replay`（离线快照）/ `vlm`（显式网络） |
| `--replay <json>` | 无 | 仅 `--critic replay` 使用；缺失/非法 JSON/缺字段/未知规则严格失败 |
| `--render-dir <dir>` | 临时目录 | 保留逐页 PNG 与 `contact-sheet.png`；临时目录渲染后自动清理 |
| `--no-render` | 不关闭 | 跳过渲染；不能与 `--render-dir` 或 `--critic vlm` 同用 |
| `--dpi` | `110` | 渲染 DPI（常用 `110` / `150`；允许 72..300）。无论是否 `--no-render` 或 `--critic replay` 都在入口统一校验；非整数/越界（如 `abc`/`150.5`/`71`/`301`）由统一 CLI 参数错误路径返回 rc=2、stderr 以 `错误：` 开头、无 traceback、不覆盖/不残留输出 |
| `--report <json>` | 无 | 写 `design-review.json`（`DeckDesignReview` JSON + 可选 `appendix`） |
| `--markdown <md>` | 无 | 写 `critique.md`（含 findings、语义门附录、相对化 contact sheet 路径） |
| `--json` | 关 | stdout 仅输出评审 JSON（不混入日志） |
| `--require-editable` | 关 | 可编辑语义门作为阻断门；未通过强制 `verdict=fail` 且 rc=2 |
| `--min-native-ratio <0..1>` | 无 | 覆盖原生对象比例下限；指定即启用语义门阻断 |
| `--require-notes` | 关 | 语义门要求逐页非空备注；启用阻断 |
| `--native-mode` | 关 | native 交付预设：`min_native_object_ratio=0.85` + `require_notes=True`；启用阻断 |

行为约定：

- **退出码**：设计评审 `pass=0`；`fail` / `needs_human` / 执行错误均为 `2`。原 YAML spec 评审委员会保持 0/1 不变。
- **错误输出**：参数、profile、输入、渲染不可用、replay/VLM 失败、报告写入失败均向 stderr 输出 `错误：...`；不写/不覆盖报告。
- **原子写**：`--report` / `--markdown` 同时写入；任一失败回滚，保留既有文件；不覆盖源 PPTX。
- **默认离线**：`heuristic` / `replay` 不发任何网络请求；只有显式 `--critic vlm` 且配置了 VLM 环境变量才发网络请求。
- **渲染失败**：soffice/pdftoppm 缺失、转换失败、渲染页数与幻灯片数不一致时显式报错（库层 `PreviewUnavailableError`），不会产生“看似成功”的空报告。
- **重放默认不渲染**：`--critic replay` 不消费渲染图，默认不渲染（避免改变输入 sha 绑定）；传入 `--render-dir` 时才会渲染并把渲染清单纳入输入 sha（replay 响应需对应绑定）。
- **路径脱敏**：报告/`critique.md`/`appendix` 不写绝对路径、API key、内部端点；`appendix.render.files` / `contact_sheet` 相对 report 所在目录（不可相对时退化为 basename），`critique.md` 中相对 markdown 目录；console 仅回显用户传入的输出路径。

### 2.1 报告与兼容性

- `--report` 输出仍为 `DeckDesignReview` 契约（`schema_version=1`），旧 `load_review_json` 可直接读取；旧报告 JSON（无 `appendix`）继续通过校验。
- 新增可选顶层字段 `appendix`（仅在提供时输出；`review_deck()` / `write_review_json()` 旧调用不产生该字段，序列化保持原样）：
  - `appendix.critic`：`heuristic` / `replay` / `vlm`；
  - `appendix.render`：`rendered`、`dpi`、`pages`、`files`（相对 report 目录或 basename）、`contact_sheet`（相对 report 目录或 basename，或 null）、`persisted`；
  - `appendix.editability`：`EditabilityReport.to_dict()`；
  - `appendix.semantic_gate`：`required`、`ok`、`issues`。
- 语义门阻断失败时，CLI 将顶层 `verdict` 置为 `fail` 并把原因写入 `needs_human_reasons`，避免出现“语义门失败但报告 pass”的假通过；`appendix` 保留完整明细。
- `review_json_schema()` 增加可选 `appendix` 属性（`object`/`null`），`required` 列表不变，因此为向后兼容的增量字段。
- 评审完成但结论为 `fail`/`needs_human` 时仍写出真实报告（负结论本身是评审结果）；执行错误（输入/渲染/VLM/写入）不写、不覆盖任何报告。

### 2.2 CLI 自检与错误契约示例

```bash
# 1) 只打印纯 JSON 到 stdout（不隐式创建 design-review.json / critique.md）
pptforge review deck.pptx --no-render --json
# -> rc=2（heuristic/needs_human 属于非 pass 的正常评审结论），stdout 可被 json.loads 解析；
#    无日志/无额外文本；目录不产生隐式报告文件

# 2) 原子落盘报告与 markdown
pptforge review deck.pptx --no-render \
  --report design-review.json --markdown critique.md

# 3) 参数/配置/输入错误：rc=2，stdout 为空，stderr 以「错误：」开头，无 traceback，
#    不覆盖既有报告、不残留 .tmp（如未知 profile / 非法 --dpi / 渲染工具缺失）
pptforge review deck.pptx --no-render --profile unknown-profile
# stderr: 错误：...
```

- `--json` 输出即 `DeckDesignReview.to_dict()`（含可选 `appendix`），可直接 `json.loads`；不会在 stdout 混入进度/警告文本。
- 未显式给 `--report` / `--markdown` 时命令不写任何报告文件；给了报告路径后，非 `pass` 的真实评审结论（`fail`/`needs_human`）仍写出真实结论，而执行错误不写/不覆盖既有文件。
- `--dpi` 与 `--min-native-ratio` 以字符串接收并在 `_cmd_design_review` 入口统一解析校验（非整数/空串/越界/非有限数值，`--min-native-ratio` 范围 0..1）；review 命令所有参数错误（含未知 profile/未知 critic/缺失参数）统一走 `错误：` 前缀、rc=2、stdout 为空、无 usage 乱输出、无 Python traceback、无文件副作用。

## 3. 真实渲染与 Contact Sheet

库 API：

```python
from pptforge.design import render_deck, make_contact_sheet

result = render_deck(
    "deck.pptx",
    "out/render",
    dpi=150,          # 默认 110；常用 110/150
    pages=[2],        # None=全稿；int 或序列选择单页/多页（1-based）
    # 也可用 page=2 选择单页（与 pages 互斥）
    contact_sheet=True,
)
result.summary()      # 仅含相对 basename，可直接进报告
```

- 流程：`Presentation` 只读校验页数 → 临时工作目录调用 `engine.preview.preview_pptx`（LibreOffice → PDF → pdftoppm `-r <dpi>`）→ 复制选中页 → Pillow 合成 contact sheet → 原子提交到输出目录。
- 确定性命名：逐页 `slide-<实际页码>.png`，contact sheet `contact-sheet.png`；同一输入重复渲染得到字节一致结果（Pillow 无时间戳）。preview 返回的 PNG 按文件名中的页码**数值**排序并校验：缺失/重复/越界页显式 `PreviewUnavailableError`，不依赖字典序或列表位置（12 页以上 `slide-10` 与 `slide-2` 顺序安全）。
- 受管文件清理边界：仅替换/清理本次产物 manifest 与**精确匹配** `^slide-\d+\.png$` 的旧页码文件、以及精确的 `contact-sheet.png`；`slide-notes.png`、`slide-backup.png`、`slide-1-old.png`、`slide_extra.png` 等用户文件不被删除或修改，原子替换与失败回滚语义保持不变。
- Contact sheet：最多 3 列网格、固定边距/间距/标签区，每页标注 `P<页码>`（单页也标注），浅灰背景 + 白色单元格 + 边框，便于人工回看与证据留档。
- 输出目录校验：拒绝符号链接、非目录路径、以及**包含源 PPTX 的目录树**；只管理/清理本次 manifest 与精确匹配 `^slide-\d+\.png$` 的页码文件及 `contact-sheet.png`，不删除无关或 `slide-notes.png` 等用户文件；提交失败回滚旧受管文件。
- 源 PPTX 只读：渲染与 contact sheet 过程不写入源文件。
- 页面选择：越界/重复/空选择/非法 DPI 抛 `DesignInputError`（`ValueError` 子类，稳定 `code`）；缺少工具或转换失败抛 `PreviewUnavailableError`，并清洗错误中的内部路径。
- 渲染页数必须与幻灯片数一致；临时目录自动清理。`--render-dir` 未指定时仍会真实渲染供 critic 使用，但不保留图片、报告不指向临时文件。

## 4. 可编辑语义门

```python
from pptforge.design import GatePolicy, evaluate_editability

report = evaluate_editability("deck.pptx")                     # 默认策略
report = evaluate_editability("deck.pptx", GatePolicy.native())  # 0.85 + 逐页 notes
report = evaluate_editability(
    "deck.pptx",
    GatePolicy(require_notes=False, min_native_object_ratio=0.85),
)
report.ok, report.native_object_ratio, report.issues
report.to_json()  # 确定性 JSON，无时间戳/绝对路径
```

解析的指标（均确定性、只读）：

- 对象：叶子形状计数，`native_object_count` / `image_object_count`（PICTURE/LINKED_PICTURE/MEDIA 等）/ `total_object_count` / `native_object_ratio`；表格/图表按原生对象计；`picture_area_ratio`。
- 文本：`text_shape_count`、`editable_text_chars`（文本框与表格单元格可抽取文本）；`non_editable_text_pages` 标记“整页大图且无任何可抽取文本”的页面；`editable_text_ratio`。
- Notes：`notes_page_count`、`notes_chars`、`missing_notes_pages`（只统计非空备注，不把 notes 字体计入字体门，避免误报引擎生成的 notes 默认字体）。
- 字体：`fonts`、`font_family`、`font_runs`、`fonts_missing_ea_cs`、`font_family_violations`、`noncompliant_font_runs`、`fonts_compliant`；逐 run 解析 `a:latin` / `a:ea` / `a:cs` typeface，接受主题允许的 YaHei 别名；缺标签或非 YaHei 均判失败。
- 字号：`min_font_pt`、`below_min_font_runs`、`font_runs_missing_size`（属性别名 `runs_missing_size`）。逐 run 解析**有效字号**：run 显式 `sz` → 段落 `pPr/defRPr` → shape/表格单元格 `txBody/lstStyle` 分级样式 → 占位符对应 layout 占位符样式 → master 占位符样式 → master `txStyles`（title/body/other）→ presentation `defaultTextStyle`；继承到 9–10pt 的 run 会按真实有效字号被拒。继承链仍无法确定字号的 run 计入 `font_runs_missing_size` 并判失败（不放过未知/低字号）；显式达到下限（含覆盖继承小字号）通过。
- SVG：`svg_media_count`、`svg_only_blip_count`、`svg_only_blip_pages`；按 `a:blip` 及嵌套 `asvg:svgBlip` 引用关系判断：只有 SVG 引用且无 PNG/栅格 fallback 才判 `svg-only blip`；带 PNG fallback 的 SVG 不误报。
- 外部关系：扫描全部 `.rels` 的 `TargetMode="External"`；`external_relationships` 计数，目标经 `redact_report_text` 脱敏后保存在 `external_relationship_targets`。

默认 `GatePolicy`（阈值/开关均显式写入报告）：

| 字段 | 默认 | 语义 |
| --- | --- | --- |
| `min_native_object_ratio` | `0.80` | 原生对象比例下限；`GatePolicy.native()` / CLI `--native-mode` 预设 `0.85` |
| `require_all_text_editable` | `true` | 必须存在可抽取文本，且不得有“整页大图无文本”的非可编辑页 |
| `require_notes` | `false` | 默认按场景关闭；`GatePolicy.native()` / CLI `--require-notes` / `--native-mode` 开启 |
| `require_font_family` | `Microsoft YaHei` | latin/ea/cs 必须匹配该字体族或其 YaHei 别名 |
| `require_ea_font` | `true` | 逐 run 必须显式设置 ea/cs 标签 |
| `min_font_pt` | `13.0` | 全稿最小字号下限 |
| `forbid_svg_only_blip` | `true` | 禁止无 PNG fallback 的 SVG-only blip |
| `forbid_external_relationships` | `true` | 禁止外部关系（URL/外部文件/链接图等） |
| `max_picture_area_ratio` | `null` | 可选；默认不启用，避免误伤 hero/全幅背景图正常原生稿 |

- 检查项 `checks` 固定顺序：`min_native_object_ratio`、`require_all_text_editable`、`require_notes`、`require_font_family`、`require_ea_font`、`min_font_pt`、`forbid_svg_only_blip`、`forbid_external_relationships`、`max_picture_area_ratio`；`ok = not issues`。`GatePolicy.from_dict` 严格校验字段/类型/范围。
- 报告递归脱敏：`EditabilityReport` 在构造校验与 `to_dict()`/`to_json()` 时对所有字符串字段递归执行 `redact_report_text`（含 `fonts`、`font_family`、`external_relationship_targets`、`policy`、`checks` 的键/值与嵌套 `fonts`/派生字符串、`issues` 等），路径/用户名目录/密钥/token 均替换为 `<redacted-path>`/`<redacted-secret>`；CLI/JSON/report/markdown 不泄漏字体名或 issue 文本中的敏感信息。
- 回归保证：`img2pptx` 式 0% 原生整页图片稿（含无 PNG fallback 的 SVG-only 整页稿）被判失败（比例、可抽取文本、SVG-only 多项不通过）；正常引擎生成的原生稿通过；既有静态门/视觉门未改动，语义门是独立 review/adapter 层检查。
- **AESTH-003 集成 hook**：`editability_from_adapter_report(report_dict, policy=None)` 可直接消费 AESTH-003 `report.json`/指标 dict（不 import `adapters` 模块，避免与在途分支耦合）；后续集成应优先直接用 `evaluate_editability(adapter_output.pptx_path, policy)` 对最终 PPTX 复核，并将本模块 `GatePolicy` 与本卡字段对齐（AESTH-003 额外的 `run_pptforge_*` 门保持在 adapter/调用方执行）。字段差异：本模块默认 `require_notes=False`、`max_picture_area_ratio=None`，跨层复用时请显式传入一致策略（如 `GatePolicy.native()` 对齐 native 交付要求）。hook 字体判定按 `font_family` / `fonts` / `font_families`（取并集，缺失视为不匹配）与 policy `require_font_family` 比较，Arial/缺字体不会默认通过；notes 缺页列表仅在 adapter 提供逐页数据（`missing_notes_pages`/`notes_missing_pages`/`notes_pages`/`pages_with_notes`/`notes_page_numbers`/`notes_by_page` 映射或序列）时输出，否则只报 `notes_page_count`/`slide_count` 总览并置空缺页列表，避免误报全部页。**policy 优先级**：`policy=None` 时固定使用 `GatePolicy()` 默认（原生比例 >=0.80、min_font_pt=13 等），绝不从被测 adapter 报告的 `min_native_object_ratio`/`min_font_pt` 等实测字段反向推导门槛（防止 zero-bypass）；如需放宽/收紧仅接受调用方显式传入的 `GatePolicy` 或 policy dict。hook 对 adapter 数值字段统一走 `ensure_int`/`ensure_float`（类型/范围/有限数校验），畸形值抛 `DesignValidationError`，不泄漏 raw `TypeError`/`ValueError`。
- 局限：仅做结构与显式 XML/关系判断，不能识别图片像素内是否包含文字、不能替代人工视觉回看；布局/母版上的 SVG-only blip 未按页号统计（外部关系与媒体统计覆盖整个包）；notes 字体不在本门检查；`theme_style` 仅报告计数不阻断。

## 5. VLM 视觉评审 Adapter

### 5.1 配置与隐私边界

- 环境变量（`VLMVisualCritic.from_env()` / CLI `--critic vlm`）：
  - `PPTFORGE_VISION_BASE_URL`（OpenAI-compatible 基础地址；非 loopback 端点**强制 https**，明文 `http://` 在调用前以配置错误拒绝且不发送任何 header/请求；仅 `127.0.0.1` / `localhost` / `::1` 允许 `http` 用于本地测试；如 `https://host/v1`，实际请求 `<base>/chat/completions`；若已含 `/chat/completions` 则不重复拼接）
  - `PPTFORGE_VISION_API_KEY`（非 loopback 端点必填；loopback mock 端点可省略）
  - `PPTFORGE_VISION_MODEL`
  - 仅当显式配置 `PPTFORGE_VISION_REUSE_LLM=1`（或构造参数 `reuse_llm_env=True`）时才回退复用 `PPTFORGE_LLM_BASE_URL` / `PPTFORGE_LLM_API_KEY` / `PPTFORGE_LLM_MODEL`；默认不静默复用，也不默认发网络。
- 缺少配置时抛 `CriticError(code="vlm_not_configured")`，错误仅列出缺少的环境变量名，不包含任何值；CLI 输出 `错误：...` 并 rc=2，不写报告。
- API key 只出现在内存中的 `Authorization: Bearer ...` 请求头；不写日志/报告/异常；错误消息会替换 key、替换端点 URL 并经 `redact_report_text` 脱敏路径/凭据模式。报告 backend metadata 只记录 `model`（脱敏）、图片数、尝试次数、prompt 版本、响应 sha256，不记录 base URL/key。
- 默认超时 `60s`、重试 `max_retries=2`（最多 3 次，指数外的固定间隔 `retry_backoff=0.2s`，测试可设为 0）、响应大小上限 `2,000,000` 字节、请求体上限 `20,000,000` 字节、单页压缩上限 `2,000,000` 字节、`image_max_side=1280`、`image_quality=80`、`max_tokens=2048`。重试覆盖超时/网络错误/HTTP 429/500/502/503/504。
- 重定向安全：自定义 `HTTPRedirectHandler` 拒绝所有 3xx（301/302/303/307/308，同源/跨源一律不跟随），直接以 `vlm_http_error` 失败；`Authorization: Bearer` 绝不转发到重定向目标。

### 5.2 请求与响应契约

- 输入：逐页渲染 PNG（`review_deck(renders=[...])` 会写入 `ReviewRequest.render_paths`；也可构造 `VLMVisualCritic(images=[...])`）。缺渲染图/数量与页数不符/图片无法解析/过大分别以 `vlm_missing_renders`、`vlm_render_mismatch`、`vlm_invalid_render`、`vlm_image_too_large` 显式失败；不会凭结构臆造视觉结论。
- 图片压缩：Pillow 转 RGB、按最长边缩放到 `image_max_side`、JPEG 质量自适应压缩到 `max_image_bytes` 内，以 `data:image/jpeg;base64,...` 随消息发送。
- Prompt：system 包含 profile 元数据、7 维权重、criteria 描述/正面规则/评分锚点/红线引用、positive_rules、AI-slop 禁用清单、redlines、布局/字体/颜色约束、可用规则目录（VIS*/SLOP* 的规则码/维度/修复）与 JSON 字段契约（含可选 `summary` 字符串、`metadata` 对象）；user 包含输入 sha、逐页角色/受保护字段/结构文本摘要与逐页渲染图标签。请求 `response_format={"type":"json_object"}`、`temperature=0`。
- 严格解析：要求 `choices[0].message.content` 是合法 JSON 对象（允许整体为单个 JSON 代码块）。**必填 envelope 不做静默补齐**：`schema_version`（整数 1）、`status`（必须 `"ok"`）、`critic`（对象，含非空 `name`/`version`）、`confidence`、`dimension_scores`、`findings` 缺失分别报 `vlm_missing_field`（或类型/取值非法报 `vlm_invalid_response`），不再 setdefault 伪造默认通过。之后由 `ReplayVisualCritic` 同一契约校验：7 维 `dimension_scores`（0..100）、每条 finding 的 8 字段、规则码必须在目录中且维度一致、page 范围、`input_sha256` 绑定（若响应提供必须匹配）、capabilities/needs_human，以及 prompt 同款的 `summary`（可选字符串）/`metadata`（可选对象）——normalize 显式校验类型，Replay strict 消费并在输出 metadata 中保留脱敏后的 `summary`/`response_metadata`。未校验自由文本（如仅返回 `{"verdict":"pass"}`）因缺字段被拒绝，绝不假通过。
- 输出脱敏：VLM 结果在 CriticResult 边界统一脱敏所有自由文本（findings 的 `message`/`evidence`/`actionable_fix`/`element`、`needs_human_reasons`、`summary`、`response_metadata`、`capability_notes`、`capabilities`/`coverage` 与 backend metadata）：替换 API key、端点、绝对路径/用户目录/`~`、Bearer、`sk-*`/gh/AWS 等 token 模式，并对敏感键（token/secret/api_key/password/authorization 等）的 metadata 值直接置 `<redacted-secret>`；`--report`/`--json`/`critique.md`/console 均不含内部路径、用户名、密钥或 token。
- 错误语义：超时 `vlm_timeout`、网络 `vlm_network_error`、HTTP 非 2xx 或重定向 `vlm_http_error`、响应超限 `vlm_response_too_large`、非法 JSON `vlm_invalid_json`、缺字段 `vlm_missing_field`、未知规则 `vlm_unknown_finding`、字段/类型/维度非法 `vlm_invalid_response`、输入 sha 不匹配 `vlm_input_mismatch`、截断（`finish_reason=length`/`truncated`）`vlm_truncated`。均严格失败（独立使用抛 `CriticError`；与 `CompositeCritic` 组合时由组合器记录为显式错误/needs_human，不会产生假 pass）。
- 返回：`CriticResult(backend=BackendInfo(name="vlm_visual", kind="vlm", ...), findings=..., dimension_scores=..., confidence=..., ..)`，随后由 `review_deck` 聚合为 `DeckDesignReview`（分数/红线/阈值/置信度规则与 Replay 一致）；capability notes 明确标注模型判断仍需人工确认位。
- 测试隔离：单元/CLI 回归使用本地 stdlib `ThreadingHTTPServer`（127.0.0.1 随机端口）或注入 `transport`，不访问真实网络、不使用真实凭据；CI 无需网络或 vision 环境。

## 6. 后续接入 generate/redesign 与 calibration

- **generate/redesign 接入**：
  1. 生成/优化完成后先调用 `render_deck(out_pptx, render_dir, dpi=...)` 做真实渲染回看；
  2. 调用 `review_deck(out_pptx, renders=list(render.pngs), profile=..., critic=...)`；VLM 使用 `VLMVisualCritic.from_env()`（仅显式配置时启用，缺省保持 heuristic）；
  3. 在交付前调用 `evaluate_editability(out_pptx, GatePolicy.native())`（或场景策略）作为独立可编辑语义门；失败阻断交付并保留报告；
  4. 报告通过 `attach_review_appendix(review, appendix, force_fail_reasons=...)` 附加可选附录，`render_critique_markdown` 输出 `critique.md`；继续保留既有静态门/OOXML/视觉门，不互相替代。
- **calibration / 评测**：`VLMVisualCritic` 的严格请求/响应契约与 `ReplayVisualCritic` 共用同一 schema，可把线上 VLM 响应录制为 replay 快照做离线回归；阈值/权重/rubric 调整通过 profile JSON（现有 `design/profiles/*.json`）与 `GatePolicy` 显式配置完成，不在代码内散落硬编码；`EditabilityReport`/`DeckDesignReview.to_json()` 确定性便于逐版本对比与校准锚点。
- **AESTH-003 输出集成**：见第 4 节 hook 与差异说明；后续如需统一 policy 对象，可将 `GatePolicy` 作为公共参数传入 adapter 与本模块，adapter 侧 `run_pptforge_*` 标志保留其职责。

## 7. 验证与局限

- 回归测试：`tests/test_aesth002_render_review.py`（无 skip/skipif），覆盖真实渲染/无工具环境分支、contact sheet 标签/边距/确定性/错误、单页与 12 页数值页序/缺页重复校验/DPI 转发、输出目录限制与失败保留、语义门 0% 原生图片稿/SVG-only/PNG fallback/notes/字体/有效字号继承（master/layout/default/无法确定）/外部关系/确定性/roundtrip、adapter hook 字体/逐页 notes/默认策略不可绕过/畸形数值校验、VLM 本地 mock 成功/超时/重试/非法 JSON/缺字段/未知规则/响应大小/截断/输入绑定/图片压缩/summary+metadata 契约/全字段脱敏/同源与跨源重定向拒绝/非 loopback http 拒绝与 loopback 允许、CLI 参数/退出码/无渲染与非整数 DPI/min-native-ratio/未知 profile/未知 critic 错误统一契约/纯 JSON stdout 不产生隐式文件/未知 profile 错误契约/JSON/报告与 markdown/相对 contact sheet/原子写回滚/不覆盖源与既有报告/语义门阻断/legacy spec review 兼容；渲染受管文件精确清理且保留 `slide-notes.png`/`slide-backup.png`/`slide-1-old.png` 等用户文件；VLM 必填 envelope 缺失/类型错误；EditabilityReport 字体名/issue/checks 递归脱敏。
- 局限：真实渲染质量依赖本机 LibreOffice 与中文字体（CI 核心质量 job 不安装 soffice，测试走环境分支断言显式 `PreviewUnavailableError`，render-preview job 负责真实渲染）；VLM 未在 CI 调用真实服务（GEN-005 live 评测另行处理）；VLM 请求/响应格式面向 OpenAI-compatible Chat Completions，不覆盖 Responses API 或厂商专有 SDK；视觉美学最终交付保留人工确认位。
