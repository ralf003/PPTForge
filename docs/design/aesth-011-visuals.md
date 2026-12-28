# AESTH-011 架构/流程图组件

`src/pptforge/design/diagram.py` + `tests/test_aesth011_diagram.py`（15 项）。

`DiagramSpec`/`layout_diagram` 提供确定性分层、分组带与正交子通道；`layout_to_svg` 白名单与坐标校验。

## 第二片（已接线）

- `SlideElement(kind="diagram")` → 原生 shapes/lines/texts（含边终点箭头，不嵌 SVG/图片）；单 diagram 内容页即 architecture canvas；分组带 accent_alt 填充、节点 rule 填充可区分。
- 非卡片版式：statement split（content role + 无 title/caption/text 的 kv≤4；右侧单条 rule 台账带 + 竖分隔线）；process timeline（`el_timeline` 单一实现，≤4 步横轨与 phase band / >4 步竖轨）。
- 回归：`tests/test_aesth011_wiring.py`（2 项）。

## 第三片（新增非卡片版式）

- 新增显式元素 kind：`metric-band`（accent 指标带）、`matrix`（行标签导轨 + 多列矩阵 + 表头色带）、`pull-quote`（左引语 + 竖分隔线 + 右侧出处栏，caption 仅作 attribution 且必填）；无卡片面板（允许单条语义色带/边栏以过视觉门），均映射为原生 shapes/lines/texts，不嵌图片/SVG；窄宽时 pull-quote 自动退化为单栏不越框。
- 三风格 stylepack 登记这些 layout；demo fixture `tests/fixtures/aesth011_demo_outline.json` 覆盖新旧全部版式。
- 回归：`tests/test_aesth011_layouts3.py`（2 项：fixture/校验/token + 三风格 render/snapshot/native gates/非卡片）；三风格 demo 通过渲染视觉门。
