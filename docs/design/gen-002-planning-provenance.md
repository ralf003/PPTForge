# GEN-002 素材大纲与证据规划（离线 Replay + 确定性规则 fallback）

状态：v1 实现设计（2026-12-25，基线 `origin/main` `bd153ac`，含 GEN-001 `bd153ac`）。
关联：`docs/design/product/requirements.md`（REQ-B2/REQ-B3）、`docs/design/product/solution-design.md` §3.2、`delivery-plan.md` GEN-002。
实现范围：`src/pptforge/roles/schemas.py`、`src/pptforge/roles/planning.py`、`roles/director.py` / `roles/researcher.py` / `roles/designer.py` 薄接线、`tests/test_gen002_planning.py`；不改 `cli.py`（GEN-003）、`io/ingest.py`、`examples/**`、依赖与 C0 路径。

> 诚实边界：本模块提供的是**可复现的文档→大纲/证据规划**与**受保护字段/来源定位校验**。
> 规则 fallback 是启发式确定性抽取，不做开放式语义推理；Replay/LLM 路径只做 schema、
> 来源引用与受保护字段校验，不证明语义蕴含；live LLM 未接真实端点验证。详见 §8。

## 1. 目标与接口

| 接口 | 位置 | 行为 |
| --- | --- | --- |
| `build_deck_brief(document, *, topic=None, audience=..., max_pages=8, backend=None, max_attempts=3, protected_terms=())` | `pptforge.roles.planning`（同时从 `pptforge.roles` 导出） | 从 GEN-001 `DocumentContent` 生成合法 `DeckBrief`（cover → content* → summary）；无 `backend` 走确定性规则 fallback，有 `ReplayBackend`/`LLMBackend` 走受校验与有界重试约束的 Replay/LLM 路径；空/无正文/坏参数显式报错 |
| `research_document(document, brief=None, *, topic=None, audience=..., max_pages=8, backend=None, max_attempts=3, protected_terms=(), max_evidence_per_page=6)` | 同上 | Researcher：产出 `ClaimCard` 卡 + `ProvenanceMap`（claim → 文档 section/paragraph/table/image 定位）+ 受保护字段核对 + gap 列表；`brief=None` 时先用规则 fallback 生成大纲；`backend` 只作用于证据阶段 |
| `plan_document(document, *, ..., backend=None, ...)` | 同上 | 串起 `build_deck_brief` + `research_document`，两者共用同一 backend（`ReplayBackend` 可一次注入两个响应），返回 `ResearchReport` |
| `extract_protected_fields` / `check_protected_preservation` / `check_protected_supported` | 同上 | 受保护字段抽取与篡改/缺失/新增/次数不一致检测的公开纯函数 |
| `Director.brief_deck_from_document(...)` / `Researcher.research_document(...)` | `roles/director.py` / `roles/researcher.py` | 既有角色类的薄委托方法，使用各自 backend；旧 `brief_page/brief_deck/research` API 与测试保持兼容 |
| `_frozen_note`（非 content 页留档备注） | `roles/designer.py` | 兼容扩展：`DeckPagePlan.source_refs`/`note` 非空时追加进备注；旧产物默认空字段，输出不变 |

## 2. 数据模型与 schema

既有 schema 仅**向后兼容地追加带默认值的可选字段**，旧 Director/Researcher 产物与测试不需要修改。

### 2.1 既有结构扩展（`roles/schemas.py`）

| 结构 | 既有字段（不变） | 新增字段（默认值） | 说明 |
| --- | --- | --- | --- |
| `DeckPagePlan` | `topic`, `claim`, `page_role`, `skeleton`, `principles` | `source_refs: list[str] = []`、`note: str = ""` | 逐页来源引用（canonical ref 字符串）与页面说明；`validate()` 保留原角色/骨架/页型规则，仅校验 `source_refs` 非空字符串（默认空不阻断旧产物）；新增 `to_dict()` |
| `DeckBrief` | `title`, `audience`, `pages`, `thesis` | `source_path: str = ""`、`source_sha256: str = ""`、`generation_mode: str = ""`、`warnings: list[str] = []` | 记录来源文件指纹与生成模式（`rules`/`backend`）；新增 `to_dict()` / `to_json()`（`ensure_ascii=False, sort_keys=True`） |
| `ClaimCard` | `claim`, `support`, `evidence`, `gap` | `source_refs: list[str] = []` | 证据卡绑定来源 canonical ref；`evidence`/`gap` 至少其一的既有校验规则保持不变；新增 `to_dict()` |

### 2.2 来源定位 `SourceRef`（frozen dataclass）

```text
SourceRef(kind="section"|"paragraph"|"table"|"image",
          locator=<GEN-001 原始 locator，如 line:8 / p:2 / table:1 / page:1>,
          section_index=<1-based 章节序号>,
          item_index=<1-based 章节内段落/表格/图片序号；section 为 None>,
          section_title=<章节标题>)
canonical ref:
  section#<section_index>@<locator>
  <kind>#<section_index>.<item_index>@<locator>
  例：paragraph#2.1@line:8、table#4.1@line:21、section#1@line:1
```

- **为何不直接只用原始 locator**：GEN-001 的 PDF 产物所有段落共享 `page:1`，md 的标题/表格/段落
  locator 都是 `line:N`；仅用原始 locator 会歧义。`SourceRef` 把原始 locator 原样保留在
  `locator` 字段（满足"claim→locator"可追溯），同时用 1-based 章节/条目序号生成稳定唯一 ref。
- 解析（`_DocumentIndex.resolve`）支持 canonical ref 精确解析；也兼容唯一原始 locator 的便捷写法；
  原始 locator 命中多条时显式报 `ValueError`（歧义），canonical ref 的 locator 与文档不一致时报
  "不存在或定位不一致"，未知引用报"未知来源引用"，**不静默丢弃或改写**。

### 2.3 证据/来源映射结构

| 结构 | 字段 | 说明 |
| --- | --- | --- |
| `ProvenanceEntry` | `claim_id`（如 `P2.C1`/`P2.PLAN`）、`claim`、`page`（1-based，可空）、`source_refs: list[SourceRef]`、`protected_fields: list[ProtectedField]`、`gaps: list[str]`、`status: supported|gap|unsupported` | 单条 claim 的来源映射；无来源引用时必须 `gaps` 非空且 `status="unsupported"`；`status=supported` 与 `gaps` 非空矛盾、`status=gap` 无 gaps 均校验失败 |
| `ProvenanceMap` | `schema_version=1`、`source_path`、`source_sha256`、`entries`、`gaps: list[GapRecord]`、`protected_fields`、`warnings` | `by_claim()` 返回 `claim -> list[SourceRef]`，`locator_map()` 返回 `claim -> list[str]` 原始 locator；`validate()` 校验条目字段、claim_id/claim 唯一、gap 的 claim_id 必须存在于 entries；`to_dict()`/`to_json()` |
| `ProtectedField` | `kind: number|citation|quote|term`、`text`、`source_refs: list[str]`、`occurrences`（全部来源出现次数）、`preserved`、`omitted_occurrences`（因证据截断未入 evidence 的次数） | 受保护字段及其命中来源 refs；`preserved` 由 included 证据逐字核对 + 是否完全丢失决定；`omitted_occurrences` 显式记录截断部分出现次数 |
| `ProtectedViolation` | `code: PF001|PF002|PF003`、`kind`、`token`、`message`、`expected`、`actual` | PF001 缺失；PF002 输出凭空新增/改写；PF003 出现次数不一致 |
| `GapRecord` | `claim_id`、`claim`、`reason`、`source_refs` | 显式信息缺口，进入 `ProvenanceMap.gaps` 与 `ResearchReport.gaps` |
| `ResearchReport` | `schema_version=1`、`source_path`、`source_sha256`、`mode: rules|backend`、`backend`（后端类名或空）、`attempts`、`brief: DeckBrief|null`、`cards`、`provenance: ProvenanceMap`、`protected_fields`、`gaps`、`warnings` | JSON 可序列化报告（`to_dict()`/`to_json()`，无时间戳/随机量）；`validate()` 校验 brief、cards、provenance 及每张 card 的 claim 均在 ProvenanceMap 中有映射 |

## 3. 规则 fallback 算法（`build_deck_brief`，无 LLM/无网络）

确定性来源：只按输入 `DocumentContent` 的章节/段落/表格顺序与固定正则/排序计算；无随机数、无时间戳、
无并发；同一输入重复调用得到相等 dataclass 与字节一致的 `to_json()`。

1. **输入校验**：`document` 必须是 `DocumentContent`（否则 `TypeError`）；`sections` 非空；至少存在
   非空段落/表格文本或标题（否则 `ValueError("文档为空：...")`）；`audience` 非空、`topic` 若提供必须非空、
   `max_pages` 为整数且 `>= 3`（cover + 至少一个 content + summary）、`max_attempts >= 1`、
   `protected_terms` 为字符串序列（单个字符串直接拒绝）。
2. **文档索引**：按章节/段落/表格/图片枚举顺序建立 `_DocumentIndex`，生成 canonical `SourceRef`、
   证据文本（段落原文；表格按行 `" | "` 拼接；图片仅元数据引用）与原始 locator 索引。
3. **标题解析**（优先级）：`topic` 显式覆盖 → 首个非"章节式标题"（不匹配 `一、`/`1.`/`第X章`/`（一）`）
   的非空章节标题 → untitled 首段首行且随后为下划线（`===`）或版本/来源等元数据行 → `document.metadata["title"]`
   → 源文件名 stem。`topic` 显式覆盖时仍识别并跳过 untitled 文档的开头标题段。
4. **候选页抽取**：
   - 有标题章节：使用章节标题；若标题等于文档标题且正文全部是元数据段（如 md 的 `来源：...`）则跳过；
     否则正文非空即成为候选，标题等于文档标题时页面主题显示为"核心摘要"。
   - 无标题章节（典型 txt/pdf）：按段落首行识别标题行（中文序号 `一、`、阿拉伯序号 `1.`、`第X章`、
     `（一）`）；同一段首行的标题与正文共用一个段落 ref；后续无标题段落归入当前块；表格单独成块；
     完全无标题行的块用首句前 24 字派生主题，仍为空则 `要点 N`。
   - 参考/附录类章节（标题含 `参考|引用|附录|references?|appendix|bibliography`）在存在其它候选时跳过，
     写入 `DeckBrief.warnings`；若全是参考类则不跳过。
   - 每页 refs 超过 `_MAX_ITEMS_PER_PAGE = 6` 时按顺序切块，续页标题追加"（续）"，保证单页证据有界。
5. **页数上限**：总页数 `max_pages`（含 cover/summary），内容槽位 = `max_pages - 2`。候选数超过槽位时
   按确定性分数（来源文本字符数 + 表格 50 分加成，降序；同分按文档顺序）选前 N 个，再按文档原顺序输出；
   未纳入章节主题写入 `warnings`（显式，不假装覆盖）。不合并不同章节。
6. **claim 生成**：拼接候选段落文本，取首个句子（`。！？!?` / 英文句号+空白），若首段首行与块标题相同
   先去掉重复标题行；无正文但有表格时用表头 + 首行数据 `标题：表头；首行`。按 80 字截断但**不切断受保护
   字段**（`protected_terms` 一并传入 `_safe_clip`；截断处回退到受保护 span 起点，若首个 span 从 0 起
   超过上限则保留完整 span，加省略号）。重复 claim 使用无数字后缀
   `（重述二/重述三…）` / `（封面）` / `（结论）` 保证 `DeckBrief` 论点链不重复，且不引入 locator 数字
   干扰受保护字段校验。
7. **骨架建议**（仅 content 页；值必须属于 `models.SKELETONS`）：
   - 章节内含满足 `table` 契约的表格（2–8 行、1–6 列、非空单元格、每格 ≤48 字）→ `table`；
   - 否则主题含 `层/架构/分层/栈/组件/拓扑` → `topology`；
   - 否则文本中带量纲指标（`%|万|亿|倍|元|分钟|小时|个月|个|台|家|人|条|项` 等）出现 ≥2 次 → `stat`；
   - 否则 `track`。
   规则 fallback **不自动选** `hero`/`split`（GEN-001 的图片仅为 docx 包内元数据，没有可渲染本地文件路径，
   选配图骨架会触发 RV003）与 `chart`（图表数据契约由后续 Designer/GEN-004 处理）。
8. **cover/summary 与说明**：cover 使用文档标题来源 ref、claim 为 `《标题》核心内容概览`；summary 汇总各
   内容页主题为 `要点回顾：主题1、主题2...`，来源 refs 去重（上限 64，超出显式 warning）；thesis 为
   `文档标题：首个内容页 claim`（160 字防切断受保护字段截断）。每页写入 `source_refs` 与非空 `note`
   （生成方式、章节与 locator、来源引用预览、骨架建议理由、gap 摘要或"未发现显式缺口标记"）。
9. **出口校验**：调用 `DeckBrief.validate()`；失败直接 `ValueError("生成的大纲未通过校验：...")`（fail closed）。
   随后用 `_validate_brief_protected_fields` 对规则产物自身做受保护字段核对（title/thesis 对全文、content
   claim 对页内 refs、cover/summary claim 对全文，`protected_terms` 全程透传），失败直接
   `ValueError("Deck .../第X页 ... 受保护字段校验失败：...")`；因此 `build_deck_brief` 规则产物本身
   也不会返回被改写/拆分/凭空新增的受保护字段（含 `topic` 覆盖文本）。

规则 fallback 只产出 `cover` / `content` / `summary`；schema 支持 `section` 页，但确定性分支不自动插入
章节分隔页，以免在同一页数上限下挤掉内容页。

## 4. Researcher 规则路径（`research_document`，无 backend）

1. 校验文档/参数；若传入 `brief` 则先 `brief.validate()`，若 `brief.source_sha256` 非空且与当前文档
   sha256 不一致报错（禁止跨素材追踪）；全部页面 `source_refs` 必须非空且可解析（否则明确 `ValueError`）。
   随后统一校验 brief 受保护字段：`title`/`thesis` 对全文素材文本、content 页 claim 对该页 refs、
   cover/section/summary claim 对全文素材文本运行 `check_protected_supported`；改写/新增数字、引用、
   专有术语直接 `ValueError("...受保护字段校验失败：...")`（规则与 LLM 路径共用，外部 tampered brief
   无法借 PLAN 条目进入 `supported`）。
2. 对每页解析 refs（去重保序）：
   - 非 content 页（cover/summary）：写入 `ProvenanceEntry`（`source_refs` 映射、`protected_fields=[]`、
     `gaps=[]`、`status=supported`），不产 evidence 卡。
   - content 页：取前 `max_evidence_per_page`（默认 6）条来源构造**逐字 evidence**（段落原文/表格整表文本）；
     超出部分**不丢弃**：`entry.source_refs` 与 `card.source_refs` 保留完整 resolved refs，gap 显式说明
     "证据条目超过单页上限，已截断来源：<locators>" 并写 report warning；全部 refs 参与
     `check_protected_supported`（允许 claim 引用后段来源的数字/引用/术语），逐字回填保留性校验只针对
     included 证据作用域。`support` 取首段原文（无段落则首条证据）规范化后按 240 字截断（不切断受保护
     字段）；空证据时给中性说明并显式 gap `"引用来源无可用正文证据"`。
3. 受保护字段校验：
   - 对全部页面 refs 文本做 `check_protected_supported(all_source_text, claim + support)`（claim 先
     经 `_strip_locator_mentions` 去掉引用 locator 数字；规则 fallback 生成的 claim/support 来自原文并
     使用 `protected_terms` 透传截断，正常通过）；外部传入 brief 若 claim/support 改写了数字/引用/术语，
     **直接 `ValueError("第X页 claim/support 受保护字段校验失败：...")`**；
   - 对 included 证据做 `check_protected_preservation(included_source_text, evidence_text)`，证据必须与
     included 来源受保护字段多重集一致；不一致字段标 `preserved=False` 并进入 gap；
   - gap 扫描对**全部 refs**（含被截断 refs）执行一次，保证截断来源中的"待审计/尚未/预计"等缺口不丢失，
     且仍受每页最多 8 条上限约束。
4. 每张卡写入 `ClaimCard(claim, support, evidence, gap=joined_reasons, source_refs=all_refs)`；
   evidence 为空且无 gap 时补 `"引用来源无可用正文证据"` 以满足 schema 的 evidence/gap 至少其一要求。
5. 受保护字段汇总：每个 entry 对**全部 refs** 抽取 `ProtectedField(kind, text, source_refs=命中的
   canonical refs, occurrences, preserved, omitted_occurrences)`；分别统计 included/omitted 出现次数：
   - 仅当 included evidence 保留了该字段（`included_count > 0` 且 preservation 通过）时 `preserved=True`，
     若该 token 同时出现在被截断 refs 中则 `omitted_occurrences > 0` 但不误报 gap；
   - 仅当该字段完全只出现在被截断 refs（`included_count == 0`、`omitted_count > 0`）或 preservation
     失败时 `preserved=False`，并对完全丢失的字段附加 gap `"证据截断未保留受保护字段：..."`；
   `ProvenanceMap.protected_fields` 与 `ResearchReport.protected_fields` 按首次出现顺序合并去重
   （refs 合并、occurrences/omitted_occurrences 求和、preserved 取与）。
6. 出口 `ResearchReport.validate()` 校验失败则 `ValueError`；成功结果包含 `mode="rules"`、`attempts=1`。

## 5. 受保护字段校验协议

抽取范围（`extract_protected_fields`，span 重叠按 `quote > citation > term > number` 优先级去重，
避免 `[1]` 同时被计为数字与引用）：

| kind | 规则 |
| --- | --- |
| `quote` | `“…”`、`"…"`、`「…」`、`『…』` 引号片段 |
| `citation` | `[数字]`、`【数字】` 引用标记 |
| `term` | 调用方 `protected_terms` 显式术语；自动识别大写缩写/驼峰标识（如 `OEE`、`AIOps`、`MTTR`） |
| `number` | 数字串（含千分位/小数/冒号/斜杠/连字符与可选 `%`，如 `7,430`、`32.5%`、`1,200`） |

- `check_protected_preservation(source, output)`：比较 `(kind, text)` 多重集；缺失→PF001，新增→PF002，
  次数不一致→PF003；返回按 `(kind, text)` 排序的 `ProtectedViolation` 列表（确定性）。
- `check_protected_supported(source, generated)`：用于 LLM 生成的摘要文本；允许省略来源中的受保护字段，
  但生成文本中出现来源没有的受保护字段（改写数字、伪造引用、替换术语）→ PF002。
- 证据保留语义：LLM/规则路径的 `evidence` 由规划器按 included 来源 refs **逐字回填**，不信任 LLM
  自造引用；配合严格 preservation 核对，保证 included 来源中每个数字/引用/引号/术语都在证据中保留；
  `source_refs` 始终保留全部 resolved refs，被截断 refs 中的受保护字段仍进入 `protected_fields` 但标
  `preserved=False` + 显式 gap。生成字段 claim/support 另用 supported 核对（以全部页面 refs 为来源）
  禁止改写/新增。显式 `protected_terms` 用于中英文专名等正则无法自动识别的术语。
- 长度截断 `_safe_clip(text, limit, protected_terms=...)` 不切断受保护 span：若截断点落在 span 内则
  回退到 span 起点；若首个 span 从索引 0 起就超过长度上限，则保留整个 span（宁可略超软上限也不产生
  半个伪 token），避免触发 PF002。规则 fallback 与 LLM 解析/提示词摘录的所有截断都透传
  `protected_terms`，长中文专有术语不会被拦腰截断。
- 已知边界：自动术语规则只覆盖大写缩写/驼峰标识，不识别普通大小写英文词与中文专有名词（需显式传入
  `protected_terms`）；`number` 正则会把年份/编号等也视作受保护（保守方向，宁可多保护）；引号内嵌
  引用标记按引号整体保护（改动仍会被抓，但 violation 归类为 quote 而非 citation）。

## 6. Gap 策略

gap 一律**显式**进入 `ClaimCard.gap`、`ProvenanceEntry.gaps` 与 `ProvenanceMap.gaps/GapRecord`，不写进
evidence，不编造补充内容。触发来源：

1. **素材自身的不确定/缺口表述**（确定性扫描，逐来源 ref；每页最多 8 条，超出再加一条"其余已截断"）：
   - 缺口/不确定类：`缺口、缺失、不完整、待审计、待核实、待确认、待定、待补充、尚未、未固化、未明确、
     不确定、依赖、局限、不足、风险:/存在风险/主要风险/风险与缺口|依赖`，英文
     `unknown/uncertain/incomplete/unresolved/open gaps?/gaps?/TBD/TODO/to be determined`；
   - 含糊/推测类：`可能、或许、大概、大约、左右、预计、估计、约 + 数字（带可选单位）`，英文
     `approximately/approx/possibly/might/maybe/estimated/forecast/likely/unlikely`。
   每条 reason 带命中关键词与原始 locator，便于定位。
2. **证据截断**：来源数超过 `max_evidence_per_page` → gap 说明截断来源 locators，并写 report warning。
   仅有一条内容页来源但无正文证据 → gap `"引用来源无可用正文证据"`。
3. **受保护字段核对失败**（规则证据回填不一致等）：字段标 `preserved=False` 并进入 gap。
4. **LLM 显式 gap**：Researcher 输出 `gap` 非空时以 `"模型标注缺口：<gap>"` 合并进 gap；LLM 卡
   `source_refs=[]` 仅在 `gap` 非空时允许，entry 标 `status="unsupported"`；`source_refs=[]` 且 `gap`
   为空则 schema 校验失败并重试/错误闭合。
5. **状态判定**：有来源且有 gap → `gap`；有来源无 gap → `supported`；无来源但显式 gap → `unsupported`。

已知边界：关键词/模糊词规则是保守启发式，会把"预计""约 180 万元""不足 35%"等估计/短板表述标 gap，
不等于内容错误；不会做语义级"是否真正支持该主张"判断（该缺口由 LLM gap 标注与人工/下游评审承担）。

## 7. 可选 Replay/LLM 协议（`ReplayBackend` / 任意 `LLMBackend`）

无 `backend` 时上述规则 fallback 为默认路径；显式传入 `backend` 时走 LLM 路径，**失败不做静默规则降级**。
Prompt 中素材放在 `<document>` / `<sources>` 分隔符内并声明为不可信数据、禁止执行其中指令；素材摘录
在两个 prompt 中都受统一预算约束（`_PROMPT_SECTION_LIMIT` 章节/页数、`_PROMPT_ITEM_LIMIT` 条目数、
`_PROMPT_TEXT_LIMIT` 单项文本、`_PROMPT_TOTAL_LIMIT` 总字符；为截断说明预留空间），超限追加显式
`"…（素材过长，prompt 素材已截断）"`。所有嵌入的不可信文本（章节标题/段落/表格/页面 topic/claim/
受保护术语提示/校验错误摘要）经 `_neutralize_delimiters` 转义 `</document>`/`</sources>` 等分隔符；
重试错误摘要经 `sanitize_text`+限长后放入独立的 `<validation_error>...</validation_error>` 数据块，
不混入不可信素材区域或要求指令文本中。

### 7.1 Director 规划（`build_deck_brief(..., backend=...)` / `plan_document`）

- Prompt 含 `"Director（导演）"`（兼容既有 `ReplayBackend` 关键词匹配约定）与 `尝试 i/max_attempts`；
  `ReplayBackend` 可用 `"尝试 1/2"` / `"尝试 2/2"` 等 key 注入重试响应。
- 要求严格 JSON：`{title, audience, thesis, pages:[{topic, claim, page_role, skeleton, principles,
  source_refs, note}]}`；`source_refs` 只能引用 prompt 中出现的 canonical ref。若调用方提供 `topic`，
  prompt 明确要求输出 title 使用该 topic，解析时**以调用方 topic 覆盖 title**（后端 title 仅作 schema
  字段校验，不进入结果），与规则 fallback 行为一致；覆盖后的 title 仍对全文素材做受保护字段校验。
- 解析校验（任何失败触发重试）：顶层 dict、title/thesis 非空、pages 非空且 `<= max_pages`、
  topic/claim/page_role/note 非空且类型正确、principles 为字符串数组、skeleton 为字符串或 null、
  `source_refs` 解析为文档中真实存在且定位一致的 canonical ref、至少一个 content 页、`DeckBrief.validate()`
  （首页 cover / 末页 summary / 唯一 claim / content 骨架在 `SKELETONS` / 非 content 无骨架）；
  `title`/`thesis` 对全文素材文本、每页 `topic`/`claim`/去掉 locator 提及后的 `note`/非空 `principles`
  对页面来源（content 页为该页 refs，非 content 页为全文素材文本；claim/topic 先去 locator 提及）做
  `check_protected_supported`（禁止改写或编造数字/引用/术语）；`audience` 固定使用调用方传入值，
  不采用后端返回值（避免伪造受众）。
- 重试：首次失败后 prompt 在独立 `<validation_error>` 数据块携带截断后的上一次错误摘要；任一次成功即
  返回（`generation_mode="backend"`）；`max_attempts` 次失败抛 `PlanningBackendError(ValueError)`，
  消息含错误前缀与最后一次错误（经 `sanitize_text` 限长与分隔符转义，不落原始大段输出）。

### 7.2 Researcher 证据（`research_document(..., backend=...)` / `plan_document`）

- Prompt 含 `"Researcher（研究专家）"` 与逐页允许来源（content 页的 canonical ref + 截断原文）；
  要求 JSON `{"cards":[{page, claim, support, source_refs, gap}]}`。
- 校验：
  - 顶层 dict、cards 非空；每项 page 为 int（非 bool）且指向 brief 的 content 页；claim/support 非空；
    清洗后 claim 不重复且不与其它页规划 claim 冲突；`gap` 为 str/null；
  - `source_refs` 必须是该页规划来源的子集（引用页外来源直接校验失败）；空 refs 仅允许同时给非空 gap，
    且空 refs 卡的 claim/support 仍对**该页允许来源**做 `check_protected_supported`（拒绝在 unsupported
    卡里夹带素材没有的数字/引用/术语）；
  - 每个 content 页至少有一张卡；`ClaimCard.validate()` 在解析阶段（重试循环内）执行，空证据且无 gap
    会补显式 gap `"引用来源无可用正文证据"` 后再校验，不把 schema 失败漏到重试循环之外；
  - `source_refs` 全部保留（超出 `max_evidence_per_page` 时不丢弃，仅截断 evidence 并在 gap/warning
    说明）；证据按 included refs **从原文逐字回填**（不采用 LLM 自造 evidence）；LLM claim/support/gap
    文本经清洗与 `_safe_clip(..., protected_terms)` 限长，不切断受保护术语；
  - `check_protected_supported(全部所选 refs, claim+support)` 必须无 PF002；对 included 证据做
    `check_protected_preservation` 必须通过；截断 refs 中完全未入证据的受保护字段记
    `preserved=False` + gap，部分出现在 included 证据中的字段只记录 `omitted_occurrences` 不误报 gap；
    受保护字段核对失败、未知/越界 ref、缺口未说明等均触发重试；
  - LLM 的 `gap` 合并确定性素材 gap 扫描结果（扫描**全部所选 refs**，含被截断 refs），保证显式缺口
    不丢失。
- 注：brief 的 title/thesis/各页 plan claim 在进入 backend 前已由规则/`_validate_brief_protected_fields`
  校验；因此 LLM 路径生成的 `Pn.PLAN` 条目不会把 fabricated 受保护字段记为 supported。
- 返回 `ResearchReport(mode="backend", backend=<BackendClass>, attempts=<实际尝试次数>, ...)`；
  重试耗尽抛 `PlanningBackendError`。`plan_document` 同时调用两者时，`ReplayBackend` 可配置两个
  prompt 关键词响应完成离线回归。

### 7.3 Replay 测试协议

- 测试只使用 `ReplayBackend`（或仅测试错误闭合的抛异常 stub `LLMBackend`），不访问网络/真实 API。
- 回归覆盖：合法大纲/证据响应端到端；数字篡改触发受保护字段拒绝与重试后成功；越界来源拒绝；
  畸形 schema 拒绝；空 refs+显式 gap 接受；空 refs 无 gap 拒绝；后端异常与重试耗尽错误闭合；
  重复运行 JSON 一致。

## 8. 错误路径与边界

| 场景 | 行为 |
| --- | --- |
| `document` 不是 `DocumentContent` | `TypeError("document 必须是 DocumentContent...")` |
| `sections` 为空 / 无任何文本或标题 | `ValueError("文档为空：...")` |
| 只有标题/元数据、无可规划正文 | `ValueError("文档没有可规划的正文内容...")` |
| `max_pages < 3` / 非整数 / bool、`audience` 空、`topic` 空、`max_attempts < 1`、`max_evidence_per_page < 1` | `ValueError`（明确参数名） |
| `protected_terms` 传单个字符串或非字符串项 | `TypeError` |
| 生成的大纲未通过 `DeckBrief.validate()` | `ValueError("生成的大纲未通过校验：...")` |
| research 收到非法 brief / 缺 source_refs / 未知或歧义 locator / sha 不一致 | 明确 `ValueError`（含页码/引用/原因） |
| rules/LLM research 传入 brief 的 title/thesis/cover/summary/claim 改写受保护字段 | `ValueError("Deck ... 受保护字段校验失败：..." / "第X页 claim ...")` |
| LLM/Replay 输出非法、title/thesis/principles/claim/support 受保护字段被改、unsupported 卡夹带素材外受保护字段、来源越界、缺页/重复 claim、后端异常 | 有界重试；耗尽抛 `PlanningBackendError(ValueError)` |
| 规则页数上限不足 | 选高信息量章节并按原顺序输出，未纳入章节写入 `warnings`；不静默省略而不记录 |
| 源文档含参考/附录章节 | 有其它候选时跳过并写入 `warnings`；全部为参考类时保留 |
| 证据条数超上限 | 显式 gap + warning，并保留完整来源 refs；不静默丢弃 |
| `ProvenanceMap` / `ResearchReport.validate()` 失败 | 出口 `ValueError("研究产物校验失败：...")`（fail closed） |

诚实边界（不夸大）：

- **规则 fallback 是启发式**：标题识别依赖固定模式（中文/阿拉伯序号、`第X章`、括号序号、untitled 首行
  下划线/元数据）；元数据段识别按前缀 + 200 字阈值；claim 取首句并可能截断；gap 为关键词/模糊词命中。
  对非样例版式/无标点长文/复杂嵌套结构可能生成次优主题或误标 gap，需要 GEN-004/人工审阅。
- **页数上限是选择而非合并**：超出槽位的章节被跳过并记录 warning，不把多章节语义合并成一页，也不生成
  `section` 页；默认 `max_pages=8`（4 份 Golden B 素材在当前规则下均能完整覆盖正文节）。
- **骨架建议是规划层建议**：规则只选 `table/stat/topology/track`；不自动选 `hero/split/chart`。是否真正
  能出片、表格/图表数据落地与视觉门通过由 GEN-003/004 的 Designer/Engine 验证，本卡不宣称产片通过。
- **LLM 校验不等于语义蕴含**：Replay/LLM 路径只验证结构、来源引用存在性/页内归属、受保护字段与显式
  gap；不验证 claim 是否被来源语义支持。真实模型可能产出格式合法但质量差的 claim，需 live 评测
  （GEN-005）与评审补充。当前**没有真实 LLM 端点跑通记录**，所有测试均为离线 Replay/规则路径。
  prompt 有界截断可能使超长文档后段章节/来源未出现在 prompt 中；若模型因此无法覆盖所有 content 页，
  校验失败会按重试/错误闭合显式报错，不会静默降级或省略页面。
- **受保护字段边界补充**：`target audience` 固定采用调用方输入；规则 fallback 的 title/thesis/cover/
  summary claim 也受全文素材受保护字段校验约束（`topic` 显式覆盖若引入素材中不存在的数字/引用/术语会被
  拒绝，需在素材中包含对应字段或放宽为无保护文本）。
- **受保护字段是规则清单**：自动术语只覆盖大写缩写/驼峰；中文专名需 `protected_terms`；数字/引号/
  引用标记提取为保守子集，不覆盖脚注链接、图表内部数值语义等；证据逐字回填 + strict preservation
  保证被识别字段不改写，但不等于所有事实性问题自动被发现。
- **PDF 测试环境**：真实 PDF fixture 测试依赖 `pdftotext`；工具缺失时不 `skip`（change-harness
  trusted tests 会把 skipped 视为失败），而是断言 GEN-001 的显式 `FileNotFoundError("...poppler-utils")`
  错误路径并提前返回，与 `tests/test_document_ingest.py` 的处理一致；其余 md/txt/docx 与构造
  `DocumentContent` 测试不依赖外部工具。
- **未修改范围**：不改 `cli.py`（GEN-003）、`io/ingest.py`、`examples/**`、`pyproject.toml` 依赖、
  README/status/delivery-plan 与 C0 路径；本卡只提供库接口、schema 扩展、设计文档与离线测试，
  不宣称 `pptforge plan/generate --from` CLI 或 Golden B 验收已通过。

## 9. 测试矩阵（`tests/test_gen002_planning.py`）

| 维度 | 用例覆盖 |
| --- | --- |
| 确定性/重复一致 | `test_rules_brief_is_deterministic_and_valid`、`test_research_rules_locator_mapping_and_json`、`test_replay_plan_and_research_offline`（重复 JSON 相等） |
| cover/content/summary + 页数上限 + 骨架合法性 | `test_brief_respects_max_pages_and_overrides`、`test_brief_from_markdown_table_and_fixtures`、`test_invalid_max_pages_rejected`、`test_page_limit_and_wrong_locator_errors` |
| 空/坏输入与错误路径 | `test_empty_and_bad_inputs_raise_clear_errors`、`test_research_rejects_invalid_brief_and_refs`、`test_rules_research_rejects_tampered_brief_claim` |
| 来源 locator 正确性/歧义 | `test_research_rules_locator_mapping_and_json`、`test_ambiguous_raw_locator_rejected_but_canonical_resolves`、`test_ingested_fixture_documents_produce_valid_outputs`、`test_pdf_fixture_if_pdftotext_available` |
| 受保护数字/引用/引号/术语与篡改检测 | `test_protected_fields_extracted_and_preserved_in_report`、`test_protected_tamper_detection`（PF001/002/003、自定义术语）、`test_replay_planning_rejects_protected_tampering_and_closes`、`test_replay_research_retries_and_protects_fields`、`test_research_rejects_brief_title_thesis_and_cover_claim_tampering`、`test_replay_planning_validates_title_thesis_principles_and_pins_audience`、`test_safe_clip_never_splits_protected_tokens`、`test_rules_build_threads_protected_terms_and_topic_override`、`test_safe_clip_respects_explicit_protected_terms`、`test_replay_research_rejects_protected_fields_on_unsupported_card` |
| 截断、重复 claim 与状态契约 | `test_rules_research_truncation_keeps_refs_and_reports_omitted_fields`、`test_replay_research_truncation_keeps_refs_and_allows_omitted_source_claim`、`test_replay_research_scans_gaps_in_omitted_refs`、`test_truncated_protected_field_surviving_in_included_is_not_false_gap`、`test_brief_duplicate_claims_do_not_break_research_protected_checks`、`test_provenance_status_contract_for_no_source_entries` |
| 提示词边界/注入防护 | `test_prompt_bounds_and_delimiter_neutralization` |
| topic 覆盖/Replay 契约 | `test_replay_planning_enforces_topic_override_and_prompt`、`test_brief_respects_max_pages_and_overrides` |
| gap 标记/不编造 | `test_gap_marking_for_ambiguous_or_unsupported_content`、`test_replay_research_allows_explicit_gap_without_refs`、`test_replay_research_rejects_unexplained_unsupported_card` |
| Replay 离线回归/重试/错误闭合 | `test_replay_plan_and_research_offline`、`test_replay_planning_retries_then_succeeds`、`test_replay_planning_schema_error_closes`、`test_replay_research_wrong_ref_closes`、`test_replay_research_backend_exception_closes`、`test_replay_brief_rejects_invented_page_and_bad_fields` |
| 旧 API 兼容 | `test_researcher_class_delegates_to_planning`、`test_existing_llm_roles_api_unchanged`（既有全套 `tests/` 亦全绿） |
| JSON 序列化 | `test_research_rules_locator_mapping_and_json`、`test_ingested_fixture_documents_produce_valid_outputs` |

验证命令（干净独立 venv，2026-12-25 实跑）：

```bash
uv venv /home/<user>/civenv-gen002
VIRTUAL_ENV=/home/<user>/civenv-gen002 uv pip install -e '.[dev]'
/home/<user>/civenv-gen002/bin/ruff check src tests   # 通过
/home/<user>/civenv-gen002/bin/mypy src               # 48 个源文件通过
/home/<user>/civenv-gen002/bin/pytest -q              # 全量 480 项通过（新增 45 项）
```

本卡不修改 PPTX 产出/骨架/主题，不涉及渲染视觉门；`AGENTS.md` 的 build→render→check-visual 链路
由后续 GEN-003/004 在真正出片时执行并记录证据。
