# AESTH-011 架构/流程图组件

`src/pptforge/design/diagram.py` + `tests/test_aesth011_diagram.py`（15 项）。

`DiagramSpec`/`layout_diagram` 提供确定性分层、分组带与正交子通道；`layout_to_svg` 白名单与坐标校验。

## 第二片（已接线）

- `SlideElement(kind="diagram")` → 原生 shapes/lines/texts（含边终点箭头，不嵌 SVG/图片）；单 diagram 内容页即 architecture canvas。
- 非卡片版式：statement split（content role + 无 title/caption/text 的 kv≤4）；process timeline（`el_timeline` 单一实现，≤4 步横轨 / >4 步竖轨）。
- 回归：`tests/test_aesth011_wiring.py`（2 项）；未实现：stylepack 目录与视觉门。

## 第三片（新增非卡片版式）

- 新增显式元素 kind：`metric-band`（横向指标带）、`matrix`（行标签导轨 + 多列矩阵）、`pull-quote`（左引语 + 竖分隔线 + 右侧出处栏）；无卡片面板（允许单条语义色带/边栏以过视觉门），均映射为原生 shapes/lines/texts，不嵌图片/SVG。
- 三类 stylepack（editorial/swiss/technical）layout 目录登记 `metric-band`/`matrix`/`pull-quote`；demo fixture `tests/fixtures/aesth011_demo_outline.json` 覆盖以上版式 + 已有 diagram/statement split/timeline。
- 回归：`tests/test_aesth011_layouts3.py`（2 项：fixture/校验/stylepack 目录 + 三风格 render/snapshot/native gates、单语义带非卡片断言）；三风格 demo 均通过渲染视觉门。
