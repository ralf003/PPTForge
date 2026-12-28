# AESTH-011 架构/流程图组件

`diagram.py` + `test_aesth011_diagram.py`（15 项）：确定性分层/分组/子通道与 SVG 校验。

## 已接线版式（第二/三片）

- `SlideElement(kind="diagram")` → 原生 shapes/lines/texts（边终点箭头；分组带 accent + on_accent 标签、节点 rule）；单 diagram 页即 architecture canvas。
- 非卡片版式：statement split（content role + 纯 kv≤4，右侧 rule 台账带 + 竖线）；el_timeline 统一实现（≤4 步横轨 + phase band，>4 步竖轨）。
- 新增 kind：metric-band（accent 指标带，固定单行权重 1.0）、matrix（行标签 + 多列矩阵 + 表头色带）、pull-quote（左引语 + 右出处栏，caption=attribution 必填，窄宽退化单栏）；原生 shapes/lines/texts，无卡片，不嵌 SVG/图片。
- 三风格 stylepack 登记新 layout；demo fixture `tests/fixtures/aesth011_demo_outline.json` 覆盖新旧版式；回归 `test_aesth011_wiring.py` + `test_aesth011_layouts3.py`（各 2 项），demo 三风格过视觉门。
