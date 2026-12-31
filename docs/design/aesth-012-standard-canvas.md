# AESTH-012 标准画布 MVP

- 正文优先 18pt，放不下时收缩至 13pt 全局下限；不改 `content_semantics`/`content_outline`。
- `_fit_text_box` 对非空输入永不返回空：小框放宽到 13pt 单行并截断省略；statement label/value/note 始终绘制，metric-band 小框不跳过 context/label；matrix/pull-quote/timeline/bullets/statement 使用 `fit(max=body/item_name, min=footnote)` 并按返回尺寸 clamp/截断防溢出。
- diagram 正常节点首选 18pt，compact 保留 caption 小档；node/group 可收缩且下限 ≥13pt（base≤26按3/4收缩）；group 不可放时有界截断/跳过，不 `_fail` 整个 layout（保留 node fallback 语义）。
- >12 超密 bullets 保留既有 footnote 选档；极小框允许 13pt floor+截断，不声称正文恒定 ≥18pt。
- 后续：editorial 4 长 bullets 密集 P7 ink 11%<15%；12+ 超长 bullets 需分页/流式；极端 diagram fallback/密集语料验收后续。
