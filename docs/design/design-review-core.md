# AESTH-001 设计评审内核（`src/pptforge/design/`）

状态：v1 实现（2026-12-26，AESTH-001，基于 `origin/main` `9919e88`）
范围：`src/pptforge/design/**`、`tests/test_design_review_core.py`、本文件。
不修改：`cli.py` / `generate` / `refine` / 现有门禁 / 旧公共契约 / 生成默认行为 / C0（`.github/**`、`scripts/**`、`root/**`、`policies/**`、`pyproject.toml` 依赖）。

关联：`docs/design/product/requirements.md`（REQ-A3/REQ-B6、视觉审美最终人工确认位）、`AGENTS.md` §3.1/§3.2。

## 1. 目标与边界

用户否决旧规则化 `optimize` 后，需要把“贴近人类的美学评审能力”落成**可复用、可离线回归、可插拔**的工程底座。AESTH-001 只做**离线、确定性、纯工程**的设计评审内核：

- 统一的评审数据契约与版本化 JSON schema（profile / review / finding）；
- 5 套内置中文风格 profile（editorial / consulting / swiss / technical / executive），包含各自 rubric、权重、评分锚点、正面规则、AI-slop 禁用清单与红线；
- `HeuristicCritic`：确定性结构/内容/可读性检查，复用现有静态门与视觉门能力；
- `ReplayVisualCritic`：离线回放专家/VLM 响应并严格校验；
- `CompositeCritic`：组合多个评审器，redline 一票否决、分歧/失败/低置信显式降级；
- `review_deck(...)` 高层 API 与原子写 JSON；
- 明确能力边界：**Heuristic 不判断纯审美，不会伪造 pass**。

**非目标（后续卡）**：真实 VLM/网络调用、图片多模态模型、CLI 子命令、生成/refine 默认流程接入、阈值统计校准、将旧规则化 optimize 直接替换。本卡不改变任何既有行为。

### 1.1 关于 Pydantic

任务口头描述提到“Pydantic 数据模型”，但实测 `origin/main`（`9919e88`）的 `pyproject.toml` **未声明 pydantic**（pydantic 仅存在于本地 stale main WIP，相关依赖升级仍属未批准的 C0-DEP 范畴）。本卡硬约束为“不新增依赖、不改 pyproject/C0、干净 venv/CI 仅 `pip install -e '.[dev]'` 全绿”，因此本子包**不 import pydantic**，用标准库 dataclass 实现与 Pydantic v2 严格模式等价的契约：

- 构造即校验（类型/范围/未知字段/权重和/红线 catalog 引用），非法输入抛 `DesignValidationError(ValueError)`；
- 对齐命名：`model_validate` / `model_validate_json` / `model_dump` / `model_dump_json` / `model_json_schema`；
- `schema_version` 版本化与 JSON Schema 导出（`$schema` draft 2020-12 + `x-schema-version`）；
- 若后续 C0 批准引入 pydantic，可在不改调用方 API 的前提下迁移模型层。

## 2. 架构

```
输入 PPTX / DeckStructure ─┬─► structure.extract_structure()  (只读 python-pptx)
                           ├─► gates.checks.run_gates()        (复用 ST001–ST006)
可选渲染 PNG ──────────────┴─► gates.visual.analyze()         (复用 VS001/VS002 像素阈值)
可选 profile / critic / protected_fields / expected_notes / roles
        │
        ▼
ReviewRequest(profile, structure, render_features, content_contract, roles, input_sha256)
        │
        ├── HeuristicCritic ──┐
        ├── ReplayVisualCritic┼──► CriticResult(findings, dimension_scores, confidence,
        └── CompositeCritic ──┘        capabilities, needs_human_reasons, errors, ...)
        │
        ▼
review.review_deck()：redline 判定 / 总分 / PageReview / verdict / needs_human 原因
        │
        ▼
DeckDesignReview ──► to_json() / write_review_json()（同目录临时文件 + fsync + os.replace）
```

关键原则：

- **不静默降级**：未知 profile → `ProfileNotFoundError`（`ValueError`）；缺/坏 PPTX → `DesignInputError`；Replay 非法/缺字段/超时/未知规则码 → `ReplayError`；未知骨架式的 `ValueError` 语义贯穿。
- **确定性**：无时间戳、无随机量、无当前时间；finding 排序、维度分数、聚合顺序均由固定常量决定；同输入同 JSON。
- **无路径/凭据泄漏**：`DeckDesignReview` / `BackendInfo` / Replay finding 自由文本统一经 `redact_report_text` 脱敏（Unix/Windows/UNC/家目录绝对路径、`/home/<user>` 等用户名路径，以及 `sk-`/`ghp_`/`github_pat_`/`AKIA`/`Bearer`/`key=value` 等凭据模式 → `<redacted-path>` / `<redacted-secret>`）；`review_deck` 对所有 critic 返回的 findings（含 `element`）、`needs_human_reasons`、`capability_notes`、`errors` 与 `BackendInfo` 再统一脱敏，异常消息不写内部路径。
- **只读输入**：`extract_structure`、`run_gates`、`analyze` 只读源文件；测试校验源 PPTX sha/bytes 前后一致。
- **原子写**：`write_review_json` 在目标同目录 `mkstemp → write → fsync → os.replace`，失败清理临时文件且不破坏既有目标。

## 3. 数据契约（`models.py` / `schema.py`）

全部模型继承 `DesignModel`，`from_dict` 拒绝未知字段与缺失必填字段。

### 3.1 `DesignProfile`

| 字段 | 说明 |
| --- | --- |
| `schema_version` | 当前 `1`；不匹配显式报错 |
| `profile_id` / `version` / `display_name` / `description` | `version` 为 `x.y.z` 语义化版本；`profile_id` 小写 slug |
| `dimensions` | 7 个维度的 id/中文名/说明；必须恰好覆盖 `DIMENSIONS` |
| `weights` | 7 维权重，键必须恰好为 `DIMENSIONS`，每项 >0 且和为 1.0（±1e-6） |
| `criteria` | `Criterion` 列表：覆盖 7 维、id 唯一、至少 2 个严格递降评分锚点、引用红线必须在 `redlines` 内 |
| `positive_rules` | 正面风格规则（中文） |
| `ai_slop_banned` | AI-slop 禁用清单（`AiSlopRule`），必含 SLOP001–SLOP005 |
| `redlines` | 红线（`RedlineSpec`），必含核心硬规则 + 渲染空页/留白 + 全部 redline 级 AI-slop |
| `thresholds` | `pass_score`、`min_confidence`、`disagreement_spread`、`max_critical` |
| `layout_constraints` | 每页内容元素上限、单页文本字数、标题字数、同构比例、圆角卡片/装饰条/标题下划线/emoji 风格开关 |
| `typography_constraints` | 允许字体列表、全稿字号下限 13pt、正文下限 18pt、标题下限、标题/正文比、最大字体家族数 |
| `color_constraints` | 正文/大字对比度阈值（WCAG AA 4.5/3.0）、最大强调色数量 |
| `evaluation` | `rubric_version`、`calibration`（当前 `offline_heuristic_v1_uncalibrated`）、`human_signoff_required`、notes |

固定维度：

| id | 中文名 | 含义 |
| --- | --- | --- |
| `hierarchy` | 视觉层级与焦点 | 3 秒内抓住唯一主张，主次可辨 |
| `layout` | 版式与留白 | 构图、对齐、留白分布与节奏 |
| `typography` | 字体与排版 | 字体、字号阶梯、字重对比、行距换行 |
| `color` | 色彩与对比 | 主辅强调色角色、对比度、语义一致 |
| `content` | 信息密度与内容保真 | 单页信息量、主张-证据、受保护字段、备注 |
| `consistency` | 跨页一致性 | 标题位置、组件语法、视觉节奏 |
| `craft` | 细节工艺与反 AI-slop | 反装饰噪音、反默认字体敷衍、反 emoji 等 |

### 3.2 `Criterion` / `ReviewFinding` / `PageReview` / `DeckDesignReview`

`Criterion`：`id, dimension, name, description, positive_rule, scoring_anchors[{score, descriptor}], redline_rule_ids[]`。

`ReviewFinding` 固定 8 字段（JSON 顺序固定）：

```json
{
  "severity": "redline|critical|warning|info",
  "dimension": "hierarchy|layout|typography|color|content|consistency|craft",
  "rule_id": "SLOP001",
  "page": 1,
  "element": "p1-e2",
  "evidence": "...",
  "message": "...",
  "actionable_fix": "..."
}
```

`rule_id` 必须匹配大写前缀+3 位数字（如 `TYPO001`、`VISUAL002`、`SLOP004`）；`page` 为 1-based 或 `null`（deck 级）；`actionable_fix` 必填非空。

`PageReview`：`page`（1..slide_count 连续）、`role`、`score`（100 减去该页 finding 扣分，clamp 0..100）、`findings`（该页 finding 列表，page 必须等于该页）。

`DeckDesignReview`：

| 字段 | 说明 |
| --- | --- |
| `schema_version` | `1`，不匹配拒绝加载 |
| `profile_id` / `profile_version` | 所用 profile 标识 |
| `input_sha256` | 输入 sha（见 §7.1） |
| `slide_count` | 页数 |
| `verdict` | `pass` / `fail` / `needs_human` |
| `confidence` | 0..1（评审器置信度） |
| `total_score` | 0..100（按 profile weights 对已评估维度加权平均） |
| `dimension_scores` | 维度分（0..100；全部 critic 失败时可为空对象） |
| `redlines` | 触发一票否决的 rule_id（排序去重） |
| `backend` | `BackendInfo{name, version, kind, metadata}`（metadata 自动 JSON 校验 + 路径/凭据模式脱敏） |
| `findings` | 全部 finding（确定性排序） |
| `page_reviews` | 每页 `PageReview`（1..slide_count 连续） |
| `needs_human_reasons` | 需人工确认的显式原因 |
| `capability_notes` | 评审器能力边界说明 |
| `unassessed_dimensions` | 未被任何 critic 打分的维度 |
| `errors` / `truncated` | 评审器失败/截断记录（不伪造完整结论） |

`CriticResult` 是 critic 的统一返回：`backend, findings, dimension_scores, confidence, coverage[], capabilities[], needs_human, needs_human_reasons[], capability_notes[], errors[], truncated, disagreements{}, member_backends[]`。

`BackendInfo.metadata`、finding 的 `element/message/evidence/actionable_fix`、`needs_human_reasons`、`capability_notes`、`errors` 统一脱敏：Unix/Windows/UNC/`~/` 绝对路径（含 `/home/<user>/...`，不泄漏用户名）替换为 `<redacted-path>`；常见凭据模式（`sk-`、`ghp_`、`github_pat_`、`AKIA`、`Bearer`、`api_key=...`/`token=...`/`password=...`）替换为 `<redacted-secret>`。`DeckDesignReview` 不含时间戳/随机 ID。

### 3.3 版本化 JSON Schema

- `profile_json_schema()` / `DesignProfile.model_json_schema()`：draft 2020-12，`$id=.../design-profile-v1.json`，`x-schema-version=1`；
- `review_json_schema()` / `DeckDesignReview.model_json_schema()`：`x-schema-version=1`，含 finding/page_review/backend `$defs`、verdict/severity/dimension enum；
- `json_schema("profile" | "review" | "finding" | "page_review")`；
- `schema_bundle()` 一次导出全部 schema；
- schema 版本升级策略：新增字段须同步 bump `PROFILE_SCHEMA_VERSION` / `DESIGN_SCHEMA_VERSION` / `REPLAY_SCHEMA_VERSION`，加载端对未知版本显式报错，不做隐式迁移。

## 4. Profile 资产与加载（`profiles/`）

内置 JSON（均 `schema_version=1`、`version=1.0.0`，中文 rubric）：

| id | 风格 | 权重侧重（hier/layout/typo/color/content/consist/craft） | 独立红线额外项 | pass_score | 关键约束 |
| --- | --- | --- | --- | --- | --- |
| `editorial` 纸本评论 | 标题层级、留白、少色 | 0.20/0.16/0.20/0.10/0.14/0.08/0.12 | HIER002 | 78 | 正文≤360字、元素≤14、标题≥28pt、比例≥1.35、禁用圆角卡片 |
| `consulting` 咨询报告（默认） | 结论先行、结构化、证据密度 | 0.18/0.16/0.14/0.10/0.20/0.10/0.12 | LAYOUT004 | 76 | 正文≤420字、元素≤16、标题≥24pt、允许有内容卡片 |
| `swiss` 瑞士网格 | 网格纪律、排版、少色 | 0.18/0.22/0.20/0.08/0.10/0.10/0.12 | CONSIST001 + LAYOUT004 | 80 | 正文≤300字、元素≤14、同构比例≤0.75、标题≥28pt、禁用圆角卡片 |
| `technical` 技术蓝图 | 结构清晰、信息完整、标注可读 | 0.14/0.16/0.14/0.10/0.22/0.12/0.12 | DENSITY001 | 74 | 正文≤480字、元素≤18、标题≥22pt、比例≥1.20 |
| `executive` 高管汇报 | 一页一结论、少字大数、强对比 | 0.24/0.18/0.16/0.10/0.16/0.06/0.10 | HIER003 + DENSITY001 | 78 | 正文≤260字、元素≤14、标题≥30pt、比例≥1.30、禁用圆角卡片 |

每套 profile 还包含：7 个维度 criteria（名称/描述/正面规则/3 档评分锚点 100/75/50）、5 条全局正面规则、5 条 AI-slop 禁用项（SLOP001–005，描述按风格差异化）、红线规范列表、完整版式/字体/色彩约束与 `evaluation` 元数据（当前标定状态 `offline_heuristic_v1_uncalibrated`，**未用真实样张统计校准**）。

加载与校验（`profiles/__init__.py`）：

- `load_profile(id)`：内置查找；未知/空/路径串显式 `ProfileNotFoundError(ValueError)`，**不静默回退默认**；
- `default_profile()`：内置默认 `consulting`，无需外部文件；
- `list_profiles()`：确定性排序；
- `load_profile_from_file(path)` / `validate_profile_data(dict)` / `validate_profile(obj)`：结构 + 语义校验（权重和、维度覆盖、锚点递降、必需 AI-slop/核心红线、criterion 引用的红线必须在 profile redlines 中）；
- 内置 profile 校验失败抛 `ProfileValidationError`（`DesignValidationError`/`ValueError` 子类）。

## 5. 规则目录与 AI-slop 红线（`rules.py`）

`RULE_CATALOG` 是 Heuristic / Replay / Profile 共用的单一事实来源（`RuleInfo{rule_id, dimension, default_severity, title, description, actionable_fix}`），`KNOWN_RULE_IDS` 用于 Replay 拒绝未知 finding、Profile 校验红线引用。

| 前缀 | 范围 |
| --- | --- |
| `TYPO001`–`004` | 字体不合规 / 字号低于下限 / 字体未显式设置 / 主体正文字号偏小 |
| `LAYOUT001`–`005` | 越界 / 文本溢出 / 文本框重叠 / 单页内容元素过多 / 页面近乎空白 |
| `HIER001`–`004` | 缺少标题 / 标题字号不足 / 标题正文层级比不足 / 标题过长 |
| `COLOR001`–`002` | 对比度不足 / 配色强调色过多（后者供 VLM/Replay） |
| `DENSITY001` | 单页文本量过载 |
| `CONTENT001`–`003` | 受保护字段缺失 / 期望备注缺失 / 备注缺失（require_notes） |
| `CONSIST001`–`002` | 版式同构度过高 / 字体家族不统一 |
| `SLOP001`–`005` | 标题下装饰线 / 无意义色条 / 默认字体敷衍 / 堆叠圆角空卡片 / emoji 图标 |
| `VISUAL001`–`002` | 渲染空页 / 渲染大片留白（映射现有 VS 门） |
| `VIS001`–`008` | 视觉/专家评审可引用规则（层级/构图/色彩/排版/节奏/工艺/图表/装饰喧宾） |

AI-slop 禁用清单（各 profile 默认均为 `redline`，一票否决）：

1. `SLOP001` **标题下装饰线**：标题下方紧贴的细横线/色条。Heuristic 结构判定：标题 bbox 下 0–0.6in 内、高度 ≤0.15in、与标题水平重叠 ≥40% 的无线条/无色块。
2. `SLOP002` **无意义色条**：与内容无关联的孤立色条。Heuristic 结构判定：非文字、非全幅背景的细长条（横条高 0.08–0.30in 且宽 ≥1.5in；竖条宽 0.08–0.30in 且高 ≥0.8in），与任何文字 bbox 在 0.35in 内无关联（排除标题下装饰线，避免重复）。
3. `SLOP003` **默认字体敷衍**：显式使用常见系统默认字体（Calibri/Arial/Times New Roman/等线/宋体/Aptos/Helvetica/Segoe UI 等）。未显式设字体另报 `TYPO003` warning；字体白名单外字体由静态门 `TYPO001` + 本规则双报。
4. `SLOP004` **堆叠圆角空卡片**：同页 ≥2 个圆角自选图形，自身无文本且无任何文本元素几何落入卡片内部（引擎骨架的圆角卡片因内部有独立文本框，不误伤）。
5. `SLOP005` **emoji 图标**：文本包含 emoji/表情/dingbat 字符（Unicode 1F000–1FAFF / 2600–27FF / FE0F）。

红线一票否决：finding 的 `severity == "redline"` **或** `rule_id ∈ profile.redline_rule_ids` 时计入 `DeckDesignReview.redlines` 并强制 `verdict=fail`（即便总分达标）。

## 6. 评审器

### 6.1 `VisualCritic` Protocol

```python
class VisualCritic(Protocol):
    @property
    def name(self) -> str: ...
    def critique(self, request: ReviewRequest) -> CriticResult: ...
```

`ReviewRequest` 包含 `profile, structure, render_features, content_contract, roles, pptx_path, input_sha256`（内部结构，不直接序列化）。

### 6.2 `HeuristicCritic`（离线确定性）

输入支持：

1. **PPTX 路径**：`extract_structure()` 只读提取结构特征 + `gates.checks.run_gates()` 复用静态门（字体/字号下限 13pt/越界/溢出/重叠/对比度），将门禁 issue 解析为 `ReviewFinding`（`TYPO001/002`、`LAYOUT001/002/003`、`COLOR001`）；
2. **注入 `DeckStructure`**（可无 PPTX）：执行结构级字体白名单、字号下限、越界检查（复用 `MIN_RUN_SIZE` 等常量；**不复制**溢出/重叠/对比度算法——这两项仅在 PPTX 路径门禁中评估，能力说明会写明）；
3. **注入 `RenderFeatures`**：直接使用逐页 `ink_ratio/max_empty_ratio/role/dark_full_bleed` 或预计算 gate flags，阈值复用 `gates.visual.limits_for`（深底满版页按现有门禁语义豁免留白/放宽墨迹下限）；`review_deck(renders=...)` 通过 `gates.visual.analyze()` 读取真实 PNG 指标与门禁 flags（**不含**路径进报告）。

确定性检查清单：

| 类别 | 规则 |
| --- | --- |
| 门禁映射 | `TYPO001/002`、`LAYOUT001/002/003`、`COLOR001` |
| 标题/层级 | `HIER001`（无标题/空标题）、`HIER002`（标题字号低于 profile 下限）、`HIER003`（标题/非标题字号中位数比低于下限）、`HIER004`（标题超字数） |
| 密度/布局 | `LAYOUT004`（内容元素数超限；内容元素=文本长度>2 或图片/表格/图表）、`LAYOUT005`（无文本且无视觉元素）、`DENSITY001`（可见字数超限） |
| 字体/排版 | `TYPO003`（整页无显式字体）、`TYPO004`（非标题文本最大字号仍低于正文下限）、`SLOP003`（显式默认字体） |
| 一致性 | `CONSIST001`（≥4 个内容页，布局签名最大重复比例 > profile.max_same_layout_ratio）、`CONSIST002`（规范字体家族数 > max_font_families；YaHei 别名归一） |
| 内容保真 | `CONTENT001`（`protected_fields` 任一未在可见文本出现）、`CONTENT002`（`expected_notes` 约定子串缺失）、`CONTENT003`（`require_notes=True` 且备注为空，warning） |
| AI-slop | `SLOP001`–`SLOP005` |
| 渲染门 | `VISUAL001`（空页）、`VISUAL002`（大片留白） |

维度分：初始 100，按 finding 扣分（redline 或命中 profile 红线 −40，critical −25，warning −10，info −3），clamp 0..100。

置信度与能力边界：

- 无硬缺陷时：`0.55 + 0.05(跑了静态门) + 0.05(有渲染指标)`，上限 0.65（低于 profile 默认 `min_confidence=0.70`）；
- 有 redline/critical 硬缺陷时：`confidence=0.90`（失败结论确定性高）；
- `capabilities` 仅含 `structure/readability/content_fidelity`（+ `render_metrics`），**永远不含 `visual_aesthetics`**；
- `capability_notes` 明确写明“不判断纯视觉审美（构图品味、色彩和谐、视觉节奏），需 Replay/VLM 或人工确认”。
- 因此干净稿在仅有 Heuristic 时 `verdict=needs_human`（而非假 pass）；带红线/严重缺陷时 `fail`；接入视觉评审器后才可能 `pass`。

### 6.3 `ReplayVisualCritic`（离线回放）

从 dict/文件读入离线捕获的 VLM/专家评审响应并严格校验（`schema_version=1`）：

```json
{
  "schema_version": 1,
  "status": "ok",
  "critic": {"name": "expert-replay", "version": "1.0.0", "kind": "expert"},
  "confidence": 0.88,
  "dimension_scores": {
    "hierarchy": 92, "layout": 90, "typography": 90, "color": 88,
    "content": 90, "consistency": 90, "craft": 92
  },
  "findings": [
    {
      "severity": "warning", "dimension": "hierarchy", "rule_id": "VIS001",
      "page": 2, "element": "p2-e1", "evidence": "...", "message": "...",
      "actionable_fix": "..."
    }
  ],
  "capabilities": ["visual_aesthetics", "visual_craft"],
  "needs_human": false,
  "needs_human_reasons": [],
  "input_sha256": "可选：绑定输入 sha",
  "metadata": {}
}
```

校验与错误码（均 `ReplayError(code, message)`，显式失败、不伪造 pass）：

| code | 触发 |
| --- | --- |
| `replay_missing_file` / `replay_invalid_json` | 文件不存在/不可读；非合法 UTF-8 JSON |
| `replay_unsupported_schema` | `schema_version` 非 1 |
| `replay_invalid_status` | 未知 `status` |
| `replay_timeout` | `status=timeout`、`timed_out=true` 或 error 含 timeout |
| `replay_truncated` | `status=truncated` 或 `truncated=true` |
| `replay_error` | `status=error` 或携带 error |
| `replay_missing_field` | 缺少必填顶层/ finding / 维度字段（finding 8 字段、7 维度分数全部必填） |
| `replay_invalid_field` | 类型/范围非法、维度与规则目录不一致、维度分数超 0..100/非有限 |
| `replay_unknown_finding` | `rule_id` 不在 `KNOWN_RULE_IDS`（或 critique 时 page 超出幻灯片数） |
| `replay_input_mismatch` | payload 绑定 `input_sha256` 与当前输入不一致 |

其他行为：

- `capabilities` 默认 `["visual_aesthetics","visual_craft"]`；若 payload 显式缺少 `visual_aesthetics`，review 仍会标 `needs_human`；
- payload 的 `needs_human=true` 与 reasons 透传，强制 `needs_human`；
- message/evidence/actionable_fix/**element**/needs_human_reasons/request_id/summary/metadata 统一路径/凭据脱敏（review 层再统一脱敏一次）；
- backend metadata 记录 `replay_sha256`、`schema_version`、`critic_kind`、可选 `request_id`/`input_sha256`/`replay_metadata`，不含文件路径；
- 静态快照、不访问网络；真实 VLM adapter 只需实现同一 `VisualCritic` 协议并复用本 JSON 契约。

### 6.4 `CompositeCritic`

- 接收 `critics` 与可选正权重 `weights`；逐个调用 `critique(request)`；
- 捕获 `CriticError`/`ReplayError` 与 `TimeoutError`（超时/失败）：记录 `errors`、`truncated=true`、`backend.metadata.members/failed`，置信度封顶 0.5，强制 `needs_human`；全部失败时返回空分数/空 findings/`needs_human=true`（review 结论 `needs_human`，不是 pass/fail 假判）；
- findings 按完整内容去重后确定性排序；
- 维度分：同一维度在所有提供该维度的成功 critic 间按权重平均；
- 置信度：成功 critic 加权平均，存在失败时 `min(confidence, 0.5)`；
- 分歧：同维度 ≥2 个 critic 时记录 `disagreements[dim]=max-min`；超过 `profile.thresholds.disagreement_spread` 强制 `needs_human` 并写入原因；
- 低置信：Composite 合并后的 confidence 低于 `profile.thresholds.min_confidence` 时自身即标 `needs_human` 并写入原因（`review_deck` 再做统一裁决）；
- `capabilities`/`coverage` 取成功 critic 并集（排序确定）；`needs_human` 为成员 needs_human、失败、分歧的并集；
- redline 一票否决统一在 `review_deck` 裁决（不因平均分高而豁免）。

## 7. 高层 API：`review_deck`

```python
from pptforge.design import review_deck

review = review_deck(
    "deck.pptx",                 # 或 DeckStructure / structure=...
    renders=None,                # 可选：逐页 PNG；renders is not None 时必须恰好=页数（[] 也报错）
    profile="consulting",        # 内置 id / DesignProfile / None(默认)
    critic=None,                 # 默认 HeuristicCritic()
    protected_fields=None,       # 必须保真出现的数字/引用/专有名词
    expected_notes=None,         # {page_no: 期望备注子串}
    require_notes=False,
    roles=None,                  # ["cover","content","summary",...]
    output=None,                 # 指定时原子写 JSON
)  # -> DeckDesignReview
```

- `profile` 未知 → `ProfileNotFoundError`；`pptx` 缺失/损坏/空稿 → `DesignInputError(code=pptx_missing|pptx_invalid|pptx_empty)`；`renders` 只要 `is not None` 就必须恰好 `slide_count` 张：空列表 `[]`、少页（缺页）、多页一律 `render_mismatch`，文件缺失/损坏分别 `render_missing`/`render_invalid`（`renders=None` 缺省行为不变，不跑渲染门）；空页 PNG 由视觉门产出 `VISUAL001/002`；`expected_notes` 页码越界 → `invalid_contract`；
- 位置参数可传 `DeckStructure`（注入结构模式，无需 PPTX）；同时传路径与 `structure` 显式报 `duplicate_input`；
- 不修改源 PPTX；`output` 走 `write_review_json` 原子写；`load_review_json(path)` 严格读回；
- 默认 critic 为 `HeuristicCritic()`，因此默认调用**不会**给出 `pass`（缺少 `visual_aesthetics` 能力 + 低置信），只会 `needs_human` 或 `fail`；`pass` 必须由带视觉/专家评审能力（`visual_aesthetics`）的 Replay/Composite critic 提供。

### 7.1 输入 sha

- 仅 PPTX 路径且无 renders/roles：`input_sha256 = sha256(PPTX 文件字节)`；
- 纯结构注入（`renders=None` 且 `roles=None`）：`input_sha256 = sha256(canonical_json(structure.to_dict()))`（**直接**取该哈希，不再二次套 manifest；代码与测试按此公式断言，Replay 的 `input_sha256` 绑定同一值）；
- 带 renders 或 roles：`sha256(canonical_json({"pptx_sha256": ..., "render_sha256": [...], "structure_sha256": ...(仅结构注入), "roles": [...]}))`（`sort_keys=True`、紧凑分隔符、UTF-8）；`renders=[]` 在校验阶段直接 `render_mismatch`，不进入 sha 计算。
- 同一输入重复调用 sha 与 JSON 完全一致；无时间戳/随机量。

### 7.2 Verdict 判定（确定性）

1. `redlines` 非空（finding `severity=redline` 或 `rule_id ∈ profile.redlines`）→ `fail`；
2. `severity ∈ {redline, critical}` 计数 > `thresholds.max_critical`（默认 0）→ `fail`；
3. 有维度分且 `total_score < thresholds.pass_score` → `fail`；
4. 否则若 `needs_human_reasons` 非空 → `needs_human`：
   - 缺少 `visual_aesthetics` 能力；
   - 存在未评估维度；
   - 结果 truncated / errors；
   - `confidence < thresholds.min_confidence`；
   - critic 分歧超阈值 / critic 显式 needs_human；
   - 其他 critic 透传原因；
5. 否则 `pass`。

`total_score` 对有分的维度按 profile weights 重归一化加权平均；无任何维度分（全部 critic 失败）时 `total_score=0` 且不据此判 fail，而由 needs_human 原因暴露。

## 8. 能力边界与已知局限

1. **纯审美不可由 Heuristic 判定**：构图品味、色彩和谐、视觉节奏、字体排版的微妙张力均未经视觉模型/人评，Heuristic 只有结构代理分与低置信；文档与报告显式写入 `needs_human`。
2. **阈值未统计校准**：profile 的权重/评分锚点/pass_score/disagreement_spread 目前是工程先验（`offline_heuristic_v1_uncalibrated`）；仅复用既有 `gates` 阈值（13pt/对比度/墨迹/空白块）有历史校准依据。后续必须用 Golden A/B 真实渲染语料 + 人工评分校准。
3. **标题识别是启发式**：优先 `is_title` 占位符/注入标记；否则取顶部 1.75in 内最大字号文本，其次全页最大字号。无标题占位符的任意稿可能把大字指标当标题（统计骨架用页面顶部标题框规避）。
4. **字体识别**：提取 `run.font.name` 与 `a:ea/a:cs typeface`；完全依赖主题继承且未显式写 run 字体的页面会报 `TYPO003`（提示显式化），`SLOP003` 只针对显式默认字体。
5. **注入结构模式不跑静态门**：溢出/重叠/对比度需 PPTX 门禁或渲染指标；报告 `capability_notes` 写明，注入结构仅评估字体/字号/越界/结构规则。
6. **版式同构签名**：按元素 kind + 0.1in 取整几何；只统计 role=content（提供 roles 时）或全部页面（否则），≥4 页才触发。
7. **SLOP002 是阈值近似**：用细长条几何 + 邻近文本距离 0.35in 判定，hairline（<0.08in）不计入色条，避免误伤既有骨架的细分隔线。
8. **内容保真口径**：`protected_fields` 只查可见文本（不把仅存备注算保真）；`expected_notes` 为精确子串匹配；大小写/空白不做语义归一。
9. **Replay 是静态快照**：要求 7 维完整分数与 8 字段 finding；未知 rule_id 显式失败；不校验 VLM 的视觉事实真伪，校准与真实 adapter 属后续卡。
10. **未接入**：CLI/生成/refine 流程未改动；`pptforge review` 之类命令后续卡接入本 API。

## 9. 后续接入：VLM adapter 与校准

### 9.1 VLM adapter

实现 `VisualCritic` 协议即可插入 `CompositeCritic([HeuristicCritic(), VlmCritic(...)])`：

1. 输入：`ReviewRequest`（profile + 结构特征 + 可选逐页 PNG/rendered features + content_contract）；
2. 输出：经严格校验的 `CriticResult`；建议直接复用 `ReplayVisualCritic` 的 JSON 契约（含 `schema_version`、7 维 `dimension_scores`、8 字段 findings、`confidence`、`capabilities=["visual_aesthetics", ...]`、`needs_human`）；
3. 失败/超时：抛 `ReplayError`/`CriticError`（code 如 `vlm_timeout`、`vlm_invalid_json`）或内部捕获后转 `CompositeCritic` 统一处理；**不得**在解析失败时返回空 findings 高分；
4. 输入绑定：在响应里回写 `input_sha256`，`ReplayVisualCritic` 会校验 mismatch；
5. 输出先落离线下回放 JSON 到测试夹具，CI 用 `ReplayVisualCritic.from_file` 确定性回归，live 调用仅作为独立 opt-in 路径；
6. 与 profile 红线对齐：VLM 可引用 `VIS001`–`VIS008` 或新增规则（必须先注册 `RULE_CATALOG` 并 bump review schema，不猜规则码）。

### 9.2 校准接法

1. **语料**：Golden A/B 真实渲染页 + SV-001/SV-002 丑稿 + 人工评分（可直接交付/需小改/不可用）与人工维度打分；
2. **离线提取**：对每页跑 `extract_structure` + `gates.visual.analyze` → 保存结构/渲染特征与渲染图；跑 `HeuristicCritic`/Replay 得到各维度分与 findings；
3. **标定**：
   - 用人工分拟合各维度分权重与扣分（当前 40/25/10/3）的映射；
   - 用人工“可用/不可用”标 `pass_score` 与红线阈值（当前先验值不得冒充校准值）；
   - 用 Heuristic vs VLM vs 人工的分差分布标 `disagreement_spread` 与 `min_confidence`；
   - 校准结果写入各 profile 的 `evaluation.rubric_version` / `calibration`（如 `golden_v1_n=36`）与 `version`，并保留旧版本 JSON 供 A/B 对比；
4. **回归**：校准后固定测试场景断言 verdict 与关键 finding；每次 profile/schema 变更走独立 PR，不改写旧报告 schema_version。

## 10. 文件布局与验证

```
src/pptforge/design/
  __init__.py        公共导出（63 项）
  errors.py          DesignValidationError / ProfileNotFoundError / DesignInputError / CriticError / ReplayError
  validation.py      严格校验与路径脱敏
  rules.py           RULE_CATALOG / KNOWN_RULE_IDS / 必需红线与 AI-slop 清单
  models.py          profile/finding/page/review/critic-result/structure 模型与契约
  schema.py          版本化 JSON Schema 导出
  structure.py       PPTX 只读结构提取 + 渲染 PNG 指标适配（复用 gates.visual.analyze）
  critics.py         VisualCritic Protocol / HeuristicCritic / ReplayVisualCritic / CompositeCritic
  review.py          review_deck / write_review_json（原子写）/ load_review_json
  profiles/
    __init__.py      loader/validator/default/list
    editorial.json consulting.json swiss.json technical.json executive.json
tests/test_design_review_core.py   （无 skip；覆盖模型/序列化/schema、profile、Heuristic 各红线与结构规则/门禁映射/渲染/内容契约、Replay 成功与错误、Composite 否决/分歧/失败、review_deck 端到端/确定性/源只读/无路径/原子写）
docs/design/design-review-core.md
```

验证命令（干净 venv `/home/10053917/civenv-aesth001`，`pip install -e '.[dev]'`）：

```bash
TMPDIR=/home/10053917/tmp-aesth001 /home/10053917/civenv-aesth001/bin/ruff check src tests
/home/10053917/civenv-aesth001/bin/mypy src
TMPDIR=/home/10053917/tmp-aesth001 /home/10053917/civenv-aesth001/bin/pytest tests/test_design_review_core.py -q
TMPDIR=/home/10053917/tmp-aesth001 /home/10053917/civenv-aesth001/bin/pytest -q
```
