"""AESTH-011 确定性架构/流程图组件单测（合成输入，无 skip）。"""

from __future__ import annotations

import xml.etree.ElementTree as ET

import pytest

from pptforge.design.diagram import (
    DiagramEdge,
    DiagramGroup,
    DiagramNode,
    DiagramSpec,
    DiagramStyle,
    layout_diagram,
    render_diagram_html,
    render_diagram_svg,
)
from pptforge.design.errors import DesignValidationError
from pptforge.design.stylepacks import get_stylepack


def _style(**kw: object) -> DiagramStyle:
    vals: dict[str, object] = dict(
        palette={k: "#" + v for k, v in get_stylepack("swiss").tokens.palette.items()},
        fonts={"display": "Microsoft YaHei", "body": "Microsoft YaHei", "mono": "IBM Plex Mono"},
        weights={"body": 400, "strong": 600, "label": 600, "display": 700},
        label_px=28, detail_px=20, group_px=18, node_min_w=150, node_max_w=240,
        node_min_h=64, node_max_h=120, node_pad=12, node_gap=16, group_pad=12,
        group_gap=32, layer_gap=64, line_px=2,
    )
    vals.update(kw)
    return DiagramStyle(**vals)  # type: ignore[arg-type]


def _arch() -> DiagramSpec:
    return DiagramSpec(
        "architecture",
        (
            DiagramNode("web", "Web 端", "浏览器 <b>"),
            DiagramNode("app", "App 端", "iOS"),
            DiagramNode("gw", "网关", "鉴权 / 限流", group="entry", level=1),
            DiagramNode("svc", "订单服务", "交易", group="svc", level=2),
            DiagramNode("pay", "支付服务", "清算", group="svc", level=2, emphasis=True),
            DiagramNode("db", "主库", "PG", group="data", level=3),
        ),
        edges=(
            DiagramEdge("web", "gw"), DiagramEdge("app", "gw"), DiagramEdge("gw", "svc"),
            DiagramEdge("gw", "pay"), DiagramEdge("svc", "db"), DiagramEdge("pay", "db"),
            DiagramEdge("pay", "svc", dashed=True), DiagramEdge("svc", "gw", dashed=True),
        ),
        groups=(DiagramGroup("entry", "接入层"), DiagramGroup("svc", "服务层"),
                DiagramGroup("data", "数据层")),
    )


def _overlap(a: object, b: object) -> bool:
    ax, ay, aw, ah = (getattr(a, k) for k in ("x", "y", "w", "h"))
    bx, by, bw, bh = (getattr(b, k) for k in ("x", "y", "w", "h"))
    return not (ax + aw <= bx or bx + bw <= ax or ay + ah <= by or by + bh <= ay)


@pytest.mark.parametrize("factory", [
    lambda: DiagramSpec("nope", (DiagramNode("a", "A"),)),
    lambda: DiagramSpec("flow", (DiagramNode("a", "A"), DiagramNode("a", "B"))),
    lambda: DiagramSpec("flow", (DiagramNode("a", "A", group="x"),),
                        groups=(DiagramGroup("g", "G"),)),
    lambda: DiagramSpec("flow", (DiagramNode("a", "A"), DiagramNode("b", "B")),
                        edges=(DiagramEdge("a", "b"), DiagramEdge("a", "b"))),
    lambda: DiagramSpec("hierarchy", (DiagramNode("a", "A"), DiagramNode("b", "B")),
                        edges=(DiagramEdge("a", "b"), DiagramEdge("b", "a"))),
    lambda: _style(node_pad=90),
    lambda: _style(weights={"body": 450, "strong": 600, "label": 600, "display": 700}),
])
def test_validation_errors(factory: object) -> None:
    with pytest.raises(DesignValidationError):
        factory()  # type: ignore[operator]


def test_architecture_groups_layers_edges_and_determinism() -> None:
    style, spec = _style(), _arch()
    layout = layout_diagram(spec, x=40, y=30, width=1400, height=640, style=style)
    assert layout == layout_diagram(spec, x=40, y=30, width=1400, height=640, style=style)
    assert (layout.kind, layout.direction) == ("architecture", "right")
    assert layout.layers == (("web", "app"), ("gw",), ("svc", "pay"), ("db",))
    nodes = {b.node_id: b for b in layout.boxes if b.node_id}
    groups = {b.group_id: b for b in layout.boxes if b.role == "diagram-group"}
    assert set(nodes) == {"web", "app", "gw", "svc", "pay", "db"}
    assert nodes["pay"].role == "diagram-node-emphasis"
    assert (nodes["gw"].level, nodes["db"].level) == (1, 3)
    assert all(40 <= b.x and b.x + b.w <= 1440 and 30 <= b.y and b.y + b.h <= 670
               for b in layout.boxes)
    items = list(nodes.values())
    for i, first in enumerate(items):
        assert all(not _overlap(first, other) for other in items[i + 1:])
    for gid, gbox in groups.items():
        members = [b for b in items if b.group_id == gid]
        assert members and all(
            gbox.x <= b.x and gbox.y <= b.y and b.x + b.w <= gbox.x + gbox.w
            and b.y + b.h <= gbox.y + gbox.h for b in members)
        assert any(t.group_id == gid and t.role == "diagram-group-label" for t in layout.texts)
    assert all(abs(s.x1 - s.x2) <= 0.02 or abs(s.y1 - s.y2) <= 0.02 for s in layout.segments)
    assert {s.edge_index for s in layout.segments if s.arrow_end} == set(range(8))
    assert {s.edge_index for s in layout.segments if s.dashed} == {6, 7}
    for role in ("diagram-node-label", "diagram-node-detail"):
        texts = {t.node_id: t for t in layout.texts if t.role == role}
        assert set(texts) == set(nodes)
        for t in texts.values():
            b = nodes[t.node_id]
            assert b.x <= t.x and t.x + t.w <= b.x + b.w + 0.02
            assert b.y <= t.y and t.y + t.h <= b.y + b.h + 0.02 and t.text.strip()


def test_flow_hierarchy_routing_and_bounds() -> None:
    style = _style()
    flow = DiagramSpec("flow", (
        DiagramNode("a", "采集"), DiagramNode("b", "清洗"), DiagramNode("c", "建模", emphasis=True),
    ), edges=(DiagramEdge("a", "b"), DiagramEdge("b", "c"), DiagramEdge("a", "c"),
              DiagramEdge("c", "a", dashed=True)))
    layout = layout_diagram(flow, x=0, y=0, width=1200, height=300, style=style)
    assert layout.layers == (("a",), ("b",), ("c",))
    assert len({s.edge_index for s in layout.segments if s.arrow_end}) == 4
    assert any(s.dashed for s in layout.segments)
    tree = DiagramSpec("hierarchy", (
        DiagramNode("ceo", "CEO"), DiagramNode("cto", "CTO"),
        DiagramNode("cfo", "CFO"), DiagramNode("eng", "工程"),
    ), edges=(DiagramEdge("ceo", "cto"), DiagramEdge("ceo", "cfo"), DiagramEdge("cto", "eng")))
    down = layout_diagram(tree, x=0, y=0, width=1200, height=600, style=style)
    assert down.direction == "down" and down.layers == (("ceo",), ("cto", "cfo"), ("eng",))
    assert all(0 <= b.x and b.x + b.w <= 1200 and 0 <= b.y and b.y + b.h <= 600
               for b in down.boxes)
    assert all(abs(s.x1 - s.x2) <= 0.02 or abs(s.y1 - s.y2) <= 0.02
               for s in list(layout.segments) + list(down.segments))
    conflict = DiagramSpec("flow", (
        DiagramNode("a", "A", group="g", level=0), DiagramNode("b", "B", group="g"),
    ), edges=(DiagramEdge("a", "b"),), groups=(DiagramGroup("g", "G"),))
    with pytest.raises(DesignValidationError, match="同一层级"):
        layout_diagram(conflict, x=0, y=0, width=800, height=400, style=style)
    with pytest.raises(DesignValidationError):
        layout_diagram(_arch(), x=0, y=0, width=10, height=10, style=style)


def test_svg_html_escaping_roles_and_no_external_resources() -> None:
    style, spec = _style(), _arch()
    svg = render_diagram_svg(spec, width=1400, height=640, style=style)
    assert svg == render_diagram_svg(spec, width=1400, height=640, style=style)
    root = ET.fromstring(svg)
    assert root.tag.endswith("svg") and root.attrib["viewBox"] == "0 0 1400 640"
    assert all(bad not in svg for bad in ("<script", "foreignObject", "<image", "href=", "onload"))
    assert svg.count("http://") == 1 and "http://www.w3.org/2000/svg" in svg
    assert "&lt;b&gt;" in svg and "<b>" not in svg
    assert all(f'data-pptf-role="{r}"' in svg for r in (
        "diagram-group", "diagram-node", "diagram-edge", "diagram-node-label"))
    assert 'marker-end="url(#pptf-diagram-arrow)"' in svg and "stroke-dasharray" in svg
    html = render_diagram_html(spec, width=1400, height=640, style=style,
                               caption="架构 <v1> & 基线")
    assert html.startswith('<figure class="pptf-diagram"')
    assert 'data-pptf-diagram-kind="architecture"' in html and 'data-pptf-diagram-nodes="6"' in html
    assert "架构 &lt;v1&gt; &amp; 基线" in html and "<script" not in html.lower()
