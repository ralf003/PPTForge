# AESTH-011 架构/流程图组件

`src/pptforge/design/diagram.py` + `tests/test_aesth011_diagram.py`（15 项）。

`DiagramSpec` 校验节点/边/分组/层级（嵌套校验、非法字符、group strip、禁环、上限、空/自环）；`layout_diagram` 确定性分层、分组带/标签（长标签省略 …）、`node_min_w`、组带与正交边子通道（不穿节点/组框），临界通道报错；`layout_to_svg` 白名单 kind/role、有限坐标/转义、唯一 marker id；`DiagramStyle` 冻结 mappings 校验。

## 第二片（已接线）

- `SlideElement(kind="diagram")`：`DiagramSpec` 严格校验/序列化；`html_template` 映射为原生 shapes/lines/texts（不嵌 SVG/图片），单 diagram 内容页即 architecture canvas（title/text/caption/callout 可用）。
- 非卡片版式：statement split（单 text + 无 title/caption/text 的 kv：左主张/竖线/右事实台账）；process timeline（timeline/roadmap 单 timeline 元素：≤4 步横轨，>4 步竖轨）。
- 回归：`tests/test_aesth011_wiring.py`（2 项：序列化/校验 + 三风格 render/snapshot/native gates）。
- 未实现：stylepack 目录登记与渲染视觉门回归。
