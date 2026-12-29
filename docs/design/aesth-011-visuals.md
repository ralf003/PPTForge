# AESTH-011 架构/流程图组件

`src/pptforge/design/diagram.py` + `tests/test_aesth011_diagram.py`（15 项）。

`DiagramSpec`/`layout_diagram` 提供确定性分层、分组带与正交子通道；`layout_to_svg` 白名单与坐标校验。

## 第二片（已接线）

- `SlideElement(kind="diagram")` → 原生 shapes/lines/texts（含边终点箭头，不嵌 SVG/图片）；单 diagram 内容页即 architecture canvas。
- 非卡片版式：statement split（content role + 无 title/caption/text 的 kv≤4）；process timeline（`el_timeline` 单一实现，≤4 步横轨 / >4 步竖轨）。
- 回归：`tests/test_aesth011_wiring.py`、`test_aesth011_layouts3.py`

> Note: local demo gallery outputs are generated under PPTForge_demo and are not committed.
