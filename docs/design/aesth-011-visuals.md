# AESTH-011 架构/流程图组件

`src/pptforge/design/diagram.py` + `tests/test_aesth011_diagram.py`（15 项）。

`DiagramSpec` 校验节点/边/分组/层级（嵌套校验、非法字符、group strip、禁环、上限、空/自环）；`layout_diagram` 确定性分层、分组带/标签（长标签省略 …）、`node_min_w`、组带与正交边子通道（不穿节点/组框），临界通道报错；`layout_to_svg` 白名单 kind/role、有限坐标/转义、唯一 marker id；`DiagramStyle` 冻结 mappings 校验。

未实现：`html_template` 接线、非卡片版式与视觉门。
