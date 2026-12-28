# AESTH-011（第一片）：确定性架构/流程图组件

基线 `origin/main` `cba315f5`；范围：`src/pptforge/design/diagram.py` + `tests/test_aesth011_diagram.py`。

## 已落地

- `DiagramSpec(kind=architecture|flow|hierarchy)`：节点/边/分组/层级严格校验（hierarchy 禁环，分组须同层）。
- `layout_diagram`：确定性分层 + 分组框/标签 + 无重叠节点 + 正交边路由（跨层/回边/同层通道、箭头终点）；输出框/线段/文本可直接映射 STYLE-002 `_SlideCanvas` 与原生 snapshot。
- `layout_to_svg` / `render_diagram_svg` / `render_diagram_html`：离线无脚本/无外链预览；`DiagramStyle` 注入 palette/字体/字号/间距。
- 单测：校验/布局/分组/层级/路由/确定性/SVG 转义与资源约束。

## 第二片接线

`html_template.py` 增加 `diagram` 元素 → `_SlideCanvas`（不嵌 SVG/图片层），并落地非卡片版式 `statement split` / `process timeline` / `architecture canvas`；保持 placeholder、notes 与 html_native 原生转换/可编辑门全过；补 stylepack 目录与渲染视觉门回归。
未改 `LabelValue` 等既有 API、`content_outline.py`/`content_semantics.py`、C0 与依赖。
