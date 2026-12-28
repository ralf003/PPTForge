# AESTH-011（第一片）：确定性架构/流程图组件

基线 `origin/main` `cba315f5`；`src/pptforge/design/diagram.py` + `tests/test_aesth011_diagram.py`（10 项）。

`DiagramSpec(architecture|flow|hierarchy)` 校验节点/边/分组/层级：ID 拒绝控制字符，`group` strip 写回（含 None/空），hierarchy 禁环、分组同层。`layout_diagram` 输出确定性分层、分组带/标签（超长省略且高度一致）、`node_min_w` 强制、`layer_gap` 组带边界校验与正交边（同层相邻面直达、跨节点走局部通道，不穿节点、不回折）。`layout_to_svg`/`render_diagram_svg` 离线无脚本/外链，token 经 `DiagramStyle` 注入。第二片：`html_template` diagram 元素→`_SlideCanvas` 原生对象 + statement split / process timeline / architecture canvas + 渲染视觉门；未改 `LabelValue` 等 API、AESTH-010 文件、C0/依赖。
