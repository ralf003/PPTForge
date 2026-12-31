# AESTH-012 标准画布 MVP

- 正文优先 18pt，放不下收缩至 13pt 全局下限；不改 `content_semantics`/`content_outline`。
- `_fit_body_box`：preferred `max_px`(body18/item_name)，floor `footnote`(13pt)，不再 `min==max`；返回后按高度 clamp/截断，覆盖 statement/timeline/metric-band/matrix/pull-quote/bullets。
- diagram 节点首选 18pt，compact 保留 caption 小档；node/group 可收缩且下限 ≥13pt；group 校验 `th<=lh` 否则 fail。
- >12 超密 bullets 保留 footnote 选档（wide 19.5pt，standard 极端页可到 13pt floor）；极小框 13pt floor+截断，不声称正文恒定 ≥18pt。
- 后续：editorial 4 长 bullets 密集 P7 ink 11%<15%；12+ 超长 bullets 分页/流式；极端 diagram fallback 与密集语料验收。
