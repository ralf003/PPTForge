# AESTH-012 标准画布 MVP

- 正文优先 18pt，放不下收缩至 13pt 下限；不改 `content_semantics`/`content_outline`。
- `_fit_text_box` 不扩大 max_h：放不下 13pt 单行返回安全空；调用方不重叠降级（跳过次级 label/note、bullets 合并单条）；statement note 不叠印 value；metric-band 在 iw/lh/note 不足时跳过；pull-quote a_avail≤0 跳过 attribution；timeline/matrix/bullets 按真实框 fit+clamp。
- diagram 节点首选 18pt，compact 保留 caption 小档；node/group floor 统一 ≥26px(13pt)（base≤26 floor=base）；group 有界省略/空跳过不 `_fail`；node 不可放保留 fallback。
- >12 超密 bullets 保留 footnote 选档；极小框 13pt floor+截断，不声称正文恒定 ≥18pt。
- 后续：editorial 4 长 bullets 密集 P7 ink 11%<15%；12+ 超长 bullets 分页；极端 diagram/密集语料验收。
