# AESTH-011（第一片）：确定性架构/流程图组件

基线 `origin/main` `cba315f5`；`src/pptforge/design/diagram.py` + `tests/test_aesth011_diagram.py`（13 项）。

`DiagramSpec(architecture|flow|hierarchy)` 校验节点/边/分组/层级（嵌套重校验、ID/标签拒非法字符、group strip 写回、hierarchy 禁环、节点上限）；`layout_diagram` 输出确定性分层、分组带/标签（超长省略单 …）、`node_min_w` 强制、`layer_gap` 组带边界校验与正交边（共用 gap/外层通道分配子通道，不穿节点/组框、不回折），组带退化报错；`layout_to_svg` 白名单 kind/role、校验有限坐标并转义，离线无外链；`DiagramStyle` 类型严格校验。

未实现（后续计划）：`html_template` diagram 元素、statement split / process timeline / architecture canvas、渲染视觉门。
