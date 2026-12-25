# GEN-002 素材大纲与证据规划（离线 Replay + 确定性规则 fallback）

状态：v1（2026-12-25，基线 `origin/main` 含 GEN-001 `bd153ac`）。实现路径：`roles/schemas.py`、`roles/planning.py`、`roles/{director,researcher,designer}.py` 薄接线、`roles/__init__.py`、`tests/test_gen002_planning.py`；不修改 `cli.py`（GEN-003）、`io/ingest.py`、`examples/**`、依赖与 C0 路径。

> 诚实边界：规则 fallback 是启发式确定性抽取，不做开放式语义推理；Replay/LLM 路径只做 schema、来源引用与受保护字段校验，不证明语义蕴含；live LLM 未接真实端点验证。详见 §8。

## 1. 接口

| 接口 | 行为 |
| --- | --- |
| `build_deck_brief(document, *, topic=None, audience=..., max_pages=8, backend=None, max_attempts=3, protected_terms=())` | 从 GEN-001 `DocumentContent` 生成合法 `DeckBrief`（cover → content* → summary）；无 `backend` 走规则 fallback，有 `ReplayBackend`/`LLMBackend` 走受校验与有界重试的 Replay/LLM；空/无正文/坏参数显式报错 |
| `research_document(document, brief=None, *, topic=None, audience=..., max_pages=8, backend=None, max_attempts=3, protected_terms=(), max_evidence_per_page=6)` | Researcher：产出 `ClaimCard` + `ProvenanceMap`（claim → section/paragraph/table/image 定位）+ 受保护字段核对 + gap；`brief=None` 时先用规则 fallback 生成；`backend` 只作用于证据阶段 |
| `plan_document(document, *, ..., backend=None, ...)` | 串起 `build_deck_brief` + `research_document`（共用 backend，`ReplayBackend` 可一次注入两个响应），返回 `ResearchReport` |
| `extract_protected_fields` / `check_protected_preservation` / `check_protected_supported` | 受保护字段抽取与缺失/改写/新增/次数不一致检测纯函数 |
| `Director.brief_deck_from_document` / `Researcher.research_document` | 既有角色类薄委托，使用各自 backend；旧 `brief_page/brief_deck/research` API 与测试兼容 |
| `designer._frozen_note` | `DeckPagePlan.source_refs`/`note` 非空时追加进备注；旧产物默认空字段，输出不变 |

## 2. 数据模型与 schema（`roles/schemas.py`）

既有结构只追加带默认值的可选字段，旧 Director/Researcher 产物无需修改。

| 结构 | 既有字段（不变） | 新增字段（默认值） |
| --- | --- | --- |
| `DeckPagePlan` | `topic`, `claim`, `page_role`, `skeleton`, `principles` | `source_refs: list[str] = []`、`note: str = ""`；`validate()` 保留原规则，仅校验 `source_refs` 非空字符串；新增 `to_dict()` |
| `DeckBrief` | `title`, `audience`, `pages`, `thesis` | `source_path`, `source_sha256`, `generation_mode`（`rules`/`backend`）、`warnings`；新增 `to_dict()`/`to_json()`（`ensure_ascii=False, sort_keys=True`） |
| `ClaimCard` | `claim`, `support`, `evidence`, `gap` | `source_refs: list[str] = []`；`evidence`/`gap` 至少其一的既有校验不变；新增 `to_dict()` |

`SourceRef`（frozen dataclass）：`kind`（`section|paragraph|table|image`）、`locator`（GEN-001 原始 locator，原样保留）、`section_index`（1-based）、`item_index`（1-based；section 为 None）、`section_title`；canonical ref 为 `section#<s>@<locator>` 或 `<kind>#<s>.<i>@<locator>`（如 `paragraph#2.1@line:8`、`table#4.1@line:21`）。原始 locator 在 PDF（共享 `page:1`）与 md（多个 `line:N`）会歧义，因此 canonical ref 附带章节/条目序号保证唯一，同时 `locator` 字段满足 claim→locator 可追溯。解析支持 canonical 精确匹配与唯一原始 locator 便捷写法；歧义、定位不一致、未知引用显式 `ValueError`，不静默丢弃或改写。

| 结构 | 字段与约束 |
| --- | --- |
| `ProvenanceEntry` | `claim_id`（如 `P2.C1`/`P2.PLAN`）、`claim`、`page`（1-based 可空）、`source_refs: list[SourceRef]`、`protected_fields: list[ProtectedField]`、`gaps: list[str]`、`status: supported|gap|unsupported`。无 `source_refs` 时必须 `gaps` 非空且 `status="unsupported"`；`supported` 带 gaps、`gap` 无 gaps 均校验失败 |
| `ProvenanceMap` | `schema_version=1`、`source_path`、`source_sha256`、`entries`、`gaps: list[GapRecord]`、`protected_fields`、`warnings`。`by_claim()`→`claim -> list[SourceRef]`；`locator_map()`→`claim -> list[str]`；`validate()` 校验条目字段、claim_id/claim 唯一、gap 的 claim_id 必须存在；`to_dict()`/`to_json()` |
| `ProtectedField` | `kind: number|citation|quote|term`、`text`、`source_refs`、`occurrences`（全部来源出现次数）、`preserved`、`omitted_occurrences`（因证据截断未入 evidence 的次数） |
| `ProtectedViolation` | `code: PF001|PF002|PF003`（缺失/新增改写/次数不一致）、`kind`、`token`、`message`、`expected`、`actual` |
| `GapRecord` | `claim_id`、`claim`、`reason`、`source_refs` |
| `ResearchReport` | `schema_version=1`、`source_path`、`source_sha256`、`mode: rules|backend`、`backend`（类名或空）、`attempts`、`brief: DeckBrief|null`、`cards`、`provenance`、`protected_fields`、`gaps`、`warnings`。`to_dict()`/`to_json()` 无时间戳/随机量；`validate()` 校验 brief/cards/provenance 且每张 card 的 claim 均有映射 |

## 3. 规则 fallback 算法（`build_deck_brief`，无 LLM/无网络）

确定性：仅按文档顺序与固定正则/排序计算，无随机数/时间戳/并发；同一输入重复调用得到相等 dataclass 与字节一致 `to_json()`。

1. **输入校验**：`DocumentContent`（否则 `TypeError`）；`sections` 非空且存在非空段落/表格文本或标题（否则 `ValueError("文档为空：...")`）；`audience` 非空、`topic` 若提供必须非空、`max_pages` 为整数且 `>=3`、`max_attempts >=1`、`protected_terms` 为字符串序列（单个字符串拒绝）。
2. **文档索引**：按章节/段落/表格/图片枚举顺序建立 `_DocumentIndex`（canonical `SourceRef`、证据文本、原始 locator 索引）。段落 evidence=原文；表格 evidence=按行 `" | "` 拼接；图片仅元数据引用。
3. **标题解析优先级**：`topic` 显式覆盖 → 首个非章节式非空章节标题（不匹配 `一、`/`1.`/`第X章`/`（一）`）→ untitled 首段首行且随后为下划线（`===`）或版本/来源元数据行 → `metadata["title"]` → 源文件名 stem。`topic` 覆盖时仍识别并跳过 untitled 文档开头标题段。
4. **候选页抽取**：
   - 有标题章节：使用章节标题；若标题等于文档标题且正文全部为元数据段（如 `来源：...`）则跳过；否则正文非空即候选，标题等于文档标题时主题显示为"核心摘要"。
   - 无标题章节（txt/pdf）：首行匹配标题模式（中文序号、阿拉伯序号、`第X章`、括号序号）则分块；标题与正文共用同一段落 ref；无标题行段落归入当前块；表格单独成块；无标题块用首句前 24 字派生主题，仍空则 `要点 N`。
   - 参考/附录类章节（`参考|引用|附录|references?|appendix|bibliography`）在有其它候选时跳过并写入 `warnings`；全是参考类则保留。
   - 每页 refs 超过 `_MAX_ITEMS_PER_PAGE=6` 时顺序切块，续页标题加"（续）"。
5. **页数上限**：总页数 `max_pages`（含 cover/summary），内容槽位 `max_pages-2`。候选超出时按确定性分数（来源文本字符数 + 表格 50 分加成，降序；同分文档顺序）选前 N，再按文档顺序输出；未纳入章节写入 `warnings`。不合并不同章节。
6. **claim 生成**：拼接候选段落取首句（`。！？!?` / 英文句号+空白），若首段首行与块标题相同先去重；无正文但有表格用表头+首行 `表头；首行`（不再拼入可能含数字的章节标题，避免表头外数字误报 PF002）。按 80 字截断但不切断受保护 span（`protected_terms` 透传 `_safe_clip`；截断点落 span 内回退到 span 起点，首个 span 从 0 起超限则保留完整 span）。重复 claim 使用无数字后缀 `（重述二…）`/`（封面）`/`（结论）`，后续冲突用 `_alpha_suffix` 小写字母序列（`a..z,aa..`）有界递增（上限 10000 次后显式 `ValueError`），不引入数字 token。无标题/续块脚手架标题使用 `_zh_number`（任意正整数逐位转中文，无 ASCII 数字）：`要点二`、`要点（续一）`。
7. **骨架建议**（仅 content；必须属于 `SKELETONS`）：适配 `table` 契约的表格（2–8 行、1–6 列、非空单元格、每格 ≤48 字）→ `table`；主题含 `层/架构/分层/栈/组件/拓扑` → `topology`；带量纲指标（`%|万|亿|倍|元|分钟|小时|个月|个|台|家|人|条|项` 等）出现 ≥2 次 → `stat`；否则 `track`。**不自动选** `hero`/`split`（GEN-001 图片仅 docx 包内元数据，无本地可渲染文件，选配图骨架会触发 RV003）与 `chart`（图表数据契约由 GEN-004 处理）。
8. **cover/summary 与说明**：cover 用文档标题来源 ref、claim `《标题》核心内容概览`；summary claim `要点回顾：主题1、主题2...`，refs 去重（上限 64，超出 warning）；thesis `文档标题：首个内容页 claim`（160 字防切断截断）。每页写 `source_refs` 与非空 `note`（生成方式、章节/locator、来源预览、骨架理由、gap 摘要或"未发现显式缺口标记"）。规则只产 `cover/content/summary`（schema 支持 `section`，规则不自动插入以免挤占内容页）。
9. **出口校验**：`DeckBrief.validate()` 失败 → `ValueError("生成的大纲未通过校验：...")`；随后 `_validate_brief_protected_fields` 对规则产物自身做受保护字段核对：title/thesis 与 cover/summary claim 对**验证语料**（全文素材文本 + `document.metadata["title"]` + 源文件名 stem；规则 fallback 的标题可能合法来自 metadata/stem，避免无数字正文/带年份文件名误报），content claim 对页内 refs；显式 `topic` 覆盖是唯一严格只对全文素材文本校验的标题来源；`protected_terms` 全程透传，失败 → `ValueError("Deck .../第X页 ... 受保护字段校验失败：...")`。

## 4. Researcher 规则路径（`research_document`，无 backend）

1. 校验文档/参数；传入 `brief` 则 `brief.validate()`；非空 `brief.source_sha256` 与当前文档不一致报错；全部页面 `source_refs` 必须非空且可解析。统一 `_validate_brief_protected_fields` 校验 brief title/thesis/各页 claim（content 对页 refs、cover/summary 对全文；claim 先去 locator 提及），违规直接 `ValueError`。
2. 每页解析 refs（去重保序）：
   - 非 content 页：写入 `ProvenanceEntry`（`source_refs`、`protected_fields=[]`、`gaps=[]`、`status=supported`），不产卡。
   - content 页：前 `max_evidence_per_page`（默认 6）条来源构造**逐字 evidence**；超出部分不丢弃：`entry.source_refs` 与 `card.source_refs` 保留全部 resolved refs，gap 说明 `"证据条目超过单页上限，已截断来源：<locators>"` 并写 warning。`support` 取首段原文（无段落则首条证据）规范化后 240 字截断（不切断受保护字段）；空证据给中性说明并显式 gap `"引用来源无可用正文证据"`。
3. 受保护字段：
   - 全部页面 refs 文本做 `check_protected_supported(all_source_text, claim+support)`（claim 先去 locator 提及；规则 claim/support 来自原文且 `protected_terms` 透传截断）；外部 brief 改写数字/引用/术语 → `ValueError("第X页 claim/support 受保护字段校验失败：...")`。
   - included 证据做 `check_protected_preservation(included_source_text, evidence_text)`；不一致字段 `preserved=False` 并进入 gap。
   - gap 扫描对**全部 refs**（含被截断 refs）执行一次，每页最多 8 条（超出附加截断说明）。
4. 卡写入 `ClaimCard(claim, support, evidence, gap=joined_reasons, source_refs=all_refs)`；空证据且无 gap 补 `"引用来源无可用正文证据"`。
5. `ProtectedField` 对**全部 refs** 抽取并分别统计 included/omitted 出现次数：`omitted_occurrences` 显式记录截断部分；仅当 included 证据保留该字段（`included_count>0` 且 preservation 通过）时 `preserved=True`，token 同时出现在截断 refs 中也不误报 gap；仅当 `included_count==0` 且 `omitted_count>0` 或 preservation 失败时 `preserved=False`，对完全丢失字段附加 gap `"证据截断未保留受保护字段：..."`。`ProvenanceMap`/`ResearchReport.protected_fields` 按首次出现顺序合并（refs 合并、occurrences/omitted_occurrences 求和、preserved 取与）。
6. 出口 `ResearchReport.validate()` 失败 → `ValueError`；成功结果 `mode="rules"`、`attempts=1`。

## 5. 受保护字段校验协议

抽取 span 重叠按 `quote > citation > term > number` 去重（避免 `[1]` 重复计数）：

| kind | 规则 |
| --- | --- |
| `quote` | `“…”`、`"…"`、`「…」`、`『…』` |
| `citation` | `[数字]`、`【数字】` |
| `term` | 调用方 `protected_terms`；自动识别大写缩写/驼峰标识（`OEE`、`AIOps`、`MTTR`） |
| `number` | 数字串（千分位/小数/冒号/斜杠/连字符与可选 `%`，如 `7,430`、`32.5%`） |

- `check_protected_preservation(source, output)`：多重集对比，缺失→PF001，新增→PF002，次数不一致→PF003；按 `(kind,text)` 排序返回（确定性）。
- `check_protected_supported(source, generated)`：允许摘要省略，但输出出现来源没有的受保护字段（改写数字、伪造引用、替换术语）→ PF002。
- 证据由规划器按 included refs **逐字回填**，不信任 LLM 自造引用；严格 preservation 保证 included 来源字段保留在 evidence；生成字段 claim/support 以全部页面 refs 为来源做 supported 核对。显式 `protected_terms` 覆盖中英文专名等正则无法自动识别的术语。
- 长度截断 `_safe_clip(text, limit, protected_terms=...)` 不切断受保护 span：截断点落 span 内回退 span 起点；首个 span 从 0 起超限则保留整个 span（宁可略超软上限也不产生半个伪 token）；规则/LLM 解析/提示词摘录的所有截断都透传术语。
- 边界：自动术语只覆盖大写缩写/驼峰，中文专名需显式传入；`number` 保守包含年份/编号；引号内嵌引用按 quote 整体保护（改动仍被抓，分类为 quote）。

## 6. Gap 策略

gap 一律显式进入 `ClaimCard.gap`、`ProvenanceEntry.gaps`、`ProvenanceMap.gaps/GapRecord`，不写进 evidence，不编造补充。

1. **素材不确定/缺口表述**（逐来源 ref 扫描；每页最多 8 条 + "其余已截断"）：缺口/不确定类 `缺口、缺失、不完整、待审计、待核实、待确认、待定、待补充、尚未、未固化、未明确、不确定、依赖、局限、不足、风险:/存在风险/主要风险/风险与缺口|依赖`，英文 `unknown/uncertain/incomplete/unresolved/open gaps?/gaps?/TBD/TODO/to be determined`；含糊/推测类 `可能、或许、大概、大约、左右、预计、估计、约+数字（带可选单位）`，英文 `approximately/approx/possibly/might/maybe/estimated/forecast/likely/unlikely`。reason 带命中关键词与原始 locator。
2. **证据截断/空证据**：超 `max_evidence_per_page` → gap 列出截断来源 locators + warning；仅空证据 → `"引用来源无可用正文证据"`。
3. **受保护字段核对**：完全只出现在截断 refs 或 preservation 失败的字段标 `preserved=False` 并进入 gap。
4. **LLM 显式 gap**：`gap` 非空以 `"模型标注缺口：<gap>"` 合并；`source_refs=[]` 仅在 `gap` 非空时允许且 entry `status="unsupported"`（claim/support 仍对允许来源做受保护字段核对）；空 refs 且无 gap → 校验失败重试/错误闭合。
5. **状态判定**：有来源有 gap → `gap`；有来源无 gap → `supported`；无来源但显式 gap → `unsupported`。

边界：关键词/模糊词规则是保守启发式（"预计""约 180 万元""不足 35%"会标 gap），不等于内容错误；不做语义级蕴含判断。

## 7. 可选 Replay/LLM 协议

无 `backend` 时规则 fallback 为默认；显式传 `backend` 时失败不静默降级。两个 prompt 的素材摘录统一受预算约束（`_PROMPT_SECTION_LIMIT` 章节/页数、`_PROMPT_ITEM_LIMIT` 条目、`_PROMPT_TEXT_LIMIT` 单项文本、`_PROMPT_TOTAL_LIMIT` 总字符，为截断说明预留空间），超限追加 `"…（素材过长，prompt 素材已截断）"`。Prompt builder 同时返回**实际发出的 canonical ref 集合**：parser 拒绝任何未在 prompt 中出现的 `source_refs`（`未在 prompt 中出现`）；若预算截断导致遗漏内容章节/content 页，在调用 backend 前直接抛 `PlanningBackendError` 明确失败（不靠重试碰运气）。所有不可信嵌入文本（章节标题/段落/表格/页面 topic/claim/受保护术语/校验错误摘要）经 `_neutralize_delimiters` 转义 `document`/`sources`/`validation_error` 标签；重试错误摘要经 `sanitize_text`+限长后放入独立 `<validation_error>...</validation_error>` 数据块。

### 7.1 Director（`build_deck_brief(..., backend=...)` / `plan_document`）

- Prompt 含 `"Director（导演）"` 与 `尝试 i/max_attempts`；`ReplayBackend` 可用 `"尝试 1/2"` / `"尝试 2/2"` 注入重试响应。若调用方提供 `topic`，prompt 明确指定输出 title 使用该 topic，解析时**以调用方 topic 覆盖 title**（与规则 fallback 一致），覆盖后的 title 仍对全文素材做受保护字段校验（页面循环变量改名 `page_topic`，不遮蔽调用方 `topic` 参数）。
- 严格 JSON：`{title, audience, thesis, pages:[{topic, claim, page_role, skeleton, principles, source_refs, note}]}`；`source_refs` 只能引用 prompt 出现的 canonical ref。
- 解析校验（失败触发重试）：顶层 dict、title/thesis 非空、pages 非空且 `<=max_pages`、topic/claim/page_role/note 非空且类型正确、principles 为字符串数组、skeleton 为字符串或 null、`source_refs` 解析为文档真实存在、定位一致且出现在本次 prompt 已发 ref 集合中的 canonical ref、至少一个 content 页、`DeckBrief.validate()`（cover 首/summary 末/唯一 claim/content 骨架合法/非 content 无骨架）；`title`/`thesis` 对全文素材、每页 `topic`/`claim`/去 locator 的 `note`/非空 `principles` 对页面来源（content 页为该页 refs，非 content 页为全文；claim/topic 先去 locator 提及）做 `check_protected_supported`；`audience` 固定使用调用方值（不采用后端返回值）。
- 重试：失败后 prompt 在独立 `<validation_error>` 块携带截断后的错误摘要；任一次成功返回（`generation_mode="backend"`）；`max_attempts` 耗尽抛 `PlanningBackendError(ValueError)`，消息含错误前缀与最后一次错误（限长且转义分隔符，不落原始大段输出）。

### 7.2 Researcher（`research_document(..., backend=...)` / `plan_document`）

- Prompt 含 `"Researcher（研究专家）"` 与逐页允许来源（content 页 canonical ref + 截断原文）；要求 JSON `{"cards":[{page, claim, support, source_refs, gap}]}`。
- 校验（失败触发重试）：顶层 dict、cards 非空；page 为 int（非 bool）且指向 content 页；claim/support 非空、去重且不与其它页规划 claim 冲突；`gap` 为 str/null；`source_refs` 必须是该页规划来源子集且属于 prompt 已发 ref 集合；空 refs 仅允许同时给非空 gap，且该卡 claim/support 仍对允许来源做 `check_protected_supported`（拒绝夹带素材外数字/引用/术语）；每个 content 页至少一张卡；`ClaimCard.validate()` 在解析阶段执行，空证据且无 gap 会补 `"引用来源无可用正文证据"` 后再校验；`source_refs` 全部保留（超 `max_evidence_per_page` 只截断 evidence 并在 gap/warning 说明），证据按 included refs 逐字回填；LLM claim/support/gap 清洗后 `_safe_clip(..., protected_terms)` 限长；`check_protected_supported(全部所选 refs, claim+support)` 无 PF002；included 证据 preservation 通过；截断 refs 完全未入 evidence 的受保护字段 `preserved=False`+gap（部分保留则只记 `omitted_occurrences`）；LLM `gap` 合并确定性素材 gap 扫描（扫描全部所选 refs，含截断 refs）。
- brief 的 title/thesis/各页 plan claim 在进入 backend 前已由 `_validate_brief_protected_fields` 校验，`Pn.PLAN` 条目不会把 fabricated 受保护字段记为 supported。
- 返回 `ResearchReport(mode="backend", backend=<BackendClass>, attempts=<实际尝试次数>, ...)`；重试耗尽抛 `PlanningBackendError`。`plan_document` 同时调用两者时，`ReplayBackend` 可配两个 prompt 关键词响应离线回归。

### 7.3 Replay 测试协议

测试只用 `ReplayBackend`（或错误闭合 stub），不访问网络/真实 API。回归覆盖合法响应端到端；数字/引用/术语篡改、越界来源、畸形 schema、缺口未说明、unsupported 卡夹带受保护字段、后端异常与重试耗尽；空 refs+显式 gap 接受；重复运行 JSON 一致。

## 8. 错误路径与边界

| 场景 | 行为 |
| --- | --- |
| 非 `DocumentContent` / 空文档 / 只有标题元数据 | `TypeError` / `ValueError("文档为空：...")` / `ValueError("文档没有可规划的正文内容...")` |
| `max_pages<3`/非整数/bool、`audience` 空、`topic` 空、`max_attempts<1`、`max_evidence_per_page<1` | `ValueError`（明确参数名） |
| `protected_terms` 单个字符串或非字符串项 | `TypeError` |
| `DeckBrief.validate()` 或规则产物受保护核对失败 | `ValueError("生成的大纲未通过校验：..." / "Deck ... 受保护字段校验失败：...")` |
| research 非法 brief / 缺 source_refs / 未知或歧义 locator / sha 不一致 / brief title·thesis·claim 篡改 | 明确 `ValueError`（含页码/引用/原因） |
| LLM/Replay 输出非法、title/thesis/principles/claim/support 受保护字段被改、unsupported 卡夹带素材外受保护字段、来源越界、缺页/重复 claim、后端异常 | 有界重试；耗尽抛 `PlanningBackendError(ValueError)` |
| 规则页数上限不足 / 参考附录章节 | 选高信息量章节按原序输出，未纳入/跳过章节写入 `warnings` |
| 证据条数超上限 | 显式 gap + warning，保留完整来源 refs；字段 `omitted_occurrences` 显式；不静默丢弃 |
| `ProvenanceMap` / `ResearchReport.validate()` 失败 | 出口 `ValueError("研究产物校验失败：...")`（fail closed） |

诚实边界（不夸大）：

- **规则 fallback 是启发式**：标题/元数据识别依赖固定模式与 200 字阈值；claim 取首句并可能截断；gap 为关键词/模糊词命中；非样例版式/无标点长文可能生成次优主题或误标 gap，需 GEN-004/人工审阅。
- **页数上限是选择而非合并**：超槽章节跳过并记录 warning，不合并不同章节、不生成 `section` 页；默认 `max_pages=8`（4 份 Golden B 素材均覆盖正文节）。
- **骨架建议是规划层**：规则只选 `table/stat/topology/track`，不自动选 `hero/split/chart`；能否出片/表格图表落地/视觉门由 GEN-003/004 验证，本卡不宣称产片通过。
- **LLM 校验不等于语义蕴含**：只验证结构、来源引用存在性/页内归属、受保护字段与显式 gap；不验证 claim 是否被来源语义支持。**无真实 LLM 端点跑通记录**，测试均为离线 Replay/规则。prompt 有界截断可能使超长文档后段未入 prompt；若模型无法覆盖所有 content 页，校验失败按重试/错误闭合显式报错，不静默降级。
- **受保护字段边界**：自动术语只覆盖大写缩写/驼峰，中文专名需 `protected_terms`；数字/引号/引用为保守子集，不覆盖脚注链接、图表内部数值语义；规则 fallback 的 title/thesis/cover/summary claim 受全文+metadata title+文件名 stem 语料约束（仅 `topic` 覆盖严格对全文素材），数值文件名/元数据标题不会误报，但也不会把任意文件名数字当正文事实；`audience` 固定采用调用方输入。
- **PDF 测试环境**：真实 PDF fixture 依赖 `pdftotext`，缺失时不 `skip`（trusted tests 视 skip 为失败）而是断言 GEN-001 的 `FileNotFoundError("...poppler-utils")` 并提前返回；其余 md/txt/docx 与构造 `DocumentContent` 测试不依赖外部工具。
- **未修改范围**：不改 `cli.py`（GEN-003）、`io/ingest.py`、`examples/**`、`pyproject.toml` 依赖、README/status/delivery-plan 与 C0 路径；本卡只提供库接口、schema 扩展、设计文档与离线测试，不宣称 `pptforge plan/generate --from` CLI 或 Golden B 验收已通过。

## 9. 测试矩阵（`tests/test_gen002_planning.py`）

| 维度 | 用例覆盖 |
| --- | --- |
| 确定性/重复一致 | `test_rules_brief_is_deterministic_and_valid`、`test_research_rules_locator_mapping_and_json`、`test_replay_plan_and_research_offline` |
| cover/content/summary + 页数上限 + 骨架合法性 | `test_brief_respects_max_pages_and_overrides`、`test_brief_from_markdown_table_and_fixtures`、`test_invalid_max_pages_rejected` |
| 空/坏输入与错误路径 | `test_empty_and_bad_inputs_raise_clear_errors`、`test_research_rejects_invalid_brief_and_refs`、`test_rules_research_rejects_tampered_brief_claim` |
| 来源 locator 正确性/歧义 | `test_research_rules_locator_mapping_and_json`、`test_ambiguous_raw_locator_rejected_but_canonical_resolves`、`test_ingested_fixture_documents_produce_valid_outputs`、`test_pdf_fixture_if_pdftotext_available` |
| 受保护字段/篡改/自定义术语/topic | `test_protected_fields_extracted_and_preserved_in_report`、`test_protected_tamper_detection`、`test_replay_planning_rejects_protected_tampering_and_closes`、`test_replay_research_retries_and_protects_fields`、`test_research_rejects_brief_title_thesis_and_cover_claim_tampering`、`test_replay_planning_validates_title_thesis_principles_and_pins_audience`、`test_safe_clip_respects_explicit_protected_terms`、`test_rules_build_threads_protected_terms_and_topic_override`、`test_replay_research_rejects_protected_fields_on_unsupported_card` |
| 截断、重复 claim 与状态契约 | `test_rules_research_truncation_keeps_refs_and_reports_omitted_fields`、`test_replay_research_truncation_keeps_refs_and_allows_omitted_source_claim`、`test_replay_research_scans_gaps_in_omitted_refs`、`test_truncated_protected_field_surviving_in_included_is_not_false_gap`、`test_brief_duplicate_claims_do_not_break_research_protected_checks`、`test_provenance_status_contract_for_no_source_entries` |
| 提示词边界/注入防护/topic/可见 refs | `test_prompt_bounds_and_delimiter_neutralization`、`test_replay_planning_enforces_topic_override_and_prompt`、`test_llm_parsers_reject_refs_not_visible_in_prompt` |
| 规则合成输入防误报（metadata/stem/表格/脚手架/去重） | `test_rules_generated_titles_and_table_claims_do_not_false_positive`、`test_rules_scaffold_titles_have_no_fabricated_digits`、`test_zh_number_and_unique_claim_are_bounded_and_digit_free` |
| gap 标记/不编造 | `test_gap_marking_for_ambiguous_or_unsupported_content`、`test_replay_research_allows_explicit_gap_without_refs`、`test_replay_research_rejects_unexplained_unsupported_card` |
| Replay 离线回归/重试/错误闭合 | `test_replay_plan_and_research_offline`、`test_replay_planning_retries_then_succeeds`、`test_replay_research_wrong_ref_closes`、`test_replay_brief_rejects_invented_page_and_bad_fields`、`test_researcher_class_delegates_to_planning` |
| JSON 序列化 | `test_research_rules_locator_mapping_and_json`、`test_ingested_fixture_documents_produce_valid_outputs` |

验证命令（干净独立 venv，2026-12-25 实跑）：

```bash
uv venv /home/<user>/civenv-gen002
VIRTUAL_ENV=/home/<user>/civenv-gen002 uv pip install -e '.[dev]'
/home/<user>/civenv-gen002/bin/ruff check src tests   # 通过
/home/<user>/civenv-gen002/bin/mypy src               # 48 个源文件通过
/home/<user>/civenv-gen002/bin/pytest -q              # 全量通过（新增 44 项，共 533 项）
```

本卡不修改 PPTX 产出/骨架/主题，不涉及渲染视觉门；`AGENTS.md` 的 build→render→check-visual 链路由后续 GEN-003/004 在真正出片时执行并记录证据。
