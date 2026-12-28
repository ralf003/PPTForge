# AESTH-011 架构/流程图组件

`diagram.py` + `test_aesth011_diagram.py`（15 项）。

- `SlideElement(kind="diagram")` → 原生 shapes/lines/texts（箭头；group accent+on_accent、node rule）；单页 architecture canvas。
- 非卡片版式：statement split（content+kv≤4，rule 台账带）；el_timeline 统一（≤4 横轨+phase band，>4 竖轨）；metric-band（accent 带，权重 1.0）、matrix（行标签+多列+表头带）、pull-quote（左引语+右栏，caption=attribution 必填，窄宽退化单栏）。
- stylepack 登记新 layout 与 diagram/timeline/statement-split/kv tokens；demo fixture `tests/fixtures/aesth011_demo_outline.json`；回归 `test_aesth011_wiring.py` + `test_aesth011_layouts3.py`。
