# AESTH-011（第一片）：确定性架构/流程图组件

基线 `origin/main` `cba315f5`；`src/pptforge/design/diagram.py` + `tests/test_aesth011_diagram.py`（11 项）。

`DiagramSpec(architecture|flow|hierarchy)` 校验节点/边/分组/层级：ID/标签拒绝控制字符，`group` strip 写回，hierarchy 禁环、分组同层；`layout_diagram` 重校验 spec，输出确定性分层、分组带/标签（超长省略为单个 …、高度一致）、`node_min_w` 强制、`layer_gap` 组带边界校验与正交边（同层相邻面直达、跨节点绕局部通道，down+groups 通道避组带，不穿节点/组框、不回折），单 glyph 超宽缩字号或显式报错；`layout_to_svg`/`render_diagram_svg` 离线无外链，`DiagramStyle` 严格类型校验。第二片：`html_template` diagram 元素→`_SlideCanvas` 原生对象 + statement split / process timeline / architecture canvas + 视觉门；未改 `LabelValue` 等 API、AESTH-010 文件、C0/依赖。
