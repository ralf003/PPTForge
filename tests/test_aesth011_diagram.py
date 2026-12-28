"""AESTH-011 确定性架构/流程图组件单测（无 skip）。"""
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
    render_diagram_svg,
)
from pptforge.design.errors import DesignValidationError
from pptforge.design.stylepacks import get_stylepack


def _style(**kw: object) -> DiagramStyle:
    f = "Microsoft YaHei"
    d: dict[str, object] = dict(
        palette={k: "#" + v for k, v in get_stylepack("swiss").tokens.palette.items()},
        fonts={"display": f, "body": f, "mono": "IBM Plex Mono"},
        weights={"body": 400, "strong": 600, "label": 600, "display": 700},
        label_px=28, group_px=18, node_min_w=150, node_max_w=240, node_max_h=120,
        node_pad=12, node_gap=16, group_pad=12, group_gap=32, layer_gap=96, line_px=2)
    d.update(kw)
    return DiagramStyle(**d)  # type: ignore[arg-type]


def _arch() -> DiagramSpec:
    return DiagramSpec("architecture", (
        DiagramNode("web", "Web <b>"), DiagramNode("app", "App"),
        DiagramNode("gw", "GW", group="e", level=1),
        DiagramNode("svc", "Svc", group="s", level=2),
        DiagramNode("pay", "Pay", group="s", level=2, emphasis=True),
        DiagramNode("db", "DB", group="d", level=3)), edges=(
        DiagramEdge("web", "gw"), DiagramEdge("app", "gw"), DiagramEdge("gw", "svc"),
        DiagramEdge("gw", "pay"), DiagramEdge("pay", "db"),
        DiagramEdge("pay", "svc", dashed=True)), groups=(
        DiagramGroup("e", "Entry"), DiagramGroup("s", "Service"), DiagramGroup("d", "Data")))


def _hits(seg: object, box: object, eps: float = 0.6) -> bool:
    x1, y1, x2, y2 = (getattr(seg, k) for k in ("x1", "y1", "x2", "y2"))
    bx, by, bw, bh = (getattr(box, k) for k in ("x", "y", "w", "h"))
    assert abs(x1 - x2) <= 0.02 or abs(y1 - y2) <= 0.02
    if abs(x1 - x2) <= 0.02:
        lo, hi = sorted((y1, y2))
        return bx + eps < x1 < bx + bw - eps and lo < by + bh - eps and hi > by + eps
    lo, hi = sorted((x1, x2))
    return by + eps < y1 < by + bh - eps and lo < bx + bw - eps and hi > bx + eps


def _overlap(a: object, b: object) -> bool:
    ax = min(max(a.x1, a.x2), max(b.x1, b.x2)) - max(min(a.x1, a.x2), min(b.x1, b.x2))
    ay = min(max(a.y1, a.y2), max(b.y1, b.y2)) - max(min(a.y1, a.y2), min(b.y1, b.y2))
    return (abs(ax) <= 0.5 and ay > 0.5) or (abs(ay) <= 0.5 and ax > 0.5)


def _clean(layout: object, idx: int, boxes: list[object]) -> list[object]:
    segs = [s for s in layout.segments if s.edge_index == idx]  # type: ignore[attr-defined]
    assert segs and all(not _hits(s, b) for s in segs for b in boxes)
    assert all(not _overlap(a, b) for i, a in enumerate(segs) for b in segs[i + 1:])
    return segs


def _box_overlap(a: object, b: object) -> bool:
    return (a.x < b.x + b.w and b.x < a.x + a.w and a.y < b.y + b.h and b.y < a.y + a.h)


@pytest.mark.parametrize("factory", [
    lambda: DiagramSpec("nope", (DiagramNode("a", "A"),)),
    lambda: DiagramSpec("flow", (DiagramNode("a", "A", group="x"),),
                        groups=(DiagramGroup("g", "G"),)),
    lambda: DiagramSpec("flow", (DiagramNode("a", "A"),), edges=(DiagramEdge("a", "a"),)),
    lambda: DiagramSpec("hierarchy", (DiagramNode("a", "A"), DiagramNode("b", "B")),
                        edges=(DiagramEdge("a", "b"), DiagramEdge("b", "a"))),
    lambda: DiagramNode("a\n", "A"),
])
def test_validation_errors(factory: object) -> None:
    with pytest.raises(DesignValidationError):
        factory()  # type: ignore[operator]


def test_group_norm_min_w() -> None:
    assert DiagramNode("a", "A", group=" svc ").group == "svc"
    assert DiagramNode("a", "A", group=None).group == ""  # type: ignore[arg-type]
    spec = DiagramSpec("flow", (
        DiagramNode("a", "A", group=" g ", level=1), DiagramNode("b", "B", group="g", level=1)),
        edges=(DiagramEdge("a", "b"),), groups=(DiagramGroup("g", "G"),))
    layout = layout_diagram(spec, x=0, y=0, width=800, height=500, style=_style())
    assert {b.group_id for b in layout.boxes if b.node_id} == {"g"}
    with pytest.raises(DesignValidationError):
        layout_diagram(spec, x=0, y=0, width=250, height=500, style=_style(node_min_w=200))


def test_arch_layout() -> None:
    style, spec = _style(), _arch()
    layout = layout_diagram(spec, x=40, y=30, width=1400, height=640, style=style)
    assert layout == layout_diagram(spec, x=40, y=30, width=1400, height=640, style=style)
    assert (layout.kind, layout.direction) == ("architecture", "right")
    assert layout.layers == (("web", "app"), ("gw",), ("svc", "pay"), ("db",))
    nodes = {b.node_id: b for b in layout.boxes if b.node_id}
    groups = {b.group_id: b for b in layout.boxes if b.role == "diagram-group"}
    assert nodes["pay"].role == "diagram-node-emphasis"
    assert (nodes["gw"].level, nodes["db"].level) == (1, 3)
    assert all(40 <= b.x and b.x + b.w <= 1440 and 30 <= b.y and b.y + b.h <= 670
               and b.w >= style.node_min_w for b in nodes.values())
    items = list(nodes.values())
    assert all(not _box_overlap(a, b) for i, a in enumerate(items) for b in items[i + 1:])
    for gid, gbox in groups.items():
        members = [b for b in items if b.group_id == gid]
        assert members and all(gbox.x <= b.x and gbox.y <= b.y and b.x + b.w <= gbox.x + gbox.w
                               and b.y + b.h <= gbox.y + gbox.h for b in members)
    assert {s.edge_index for s in layout.segments if s.arrow_end} == set(range(6))
    assert any(s.dashed for s in layout.segments)


def test_same_layer_routes() -> None:
    style = _style()
    right = DiagramSpec("flow", (
        DiagramNode("a", "A", level=1), DiagramNode("b", "B", level=1),
        DiagramNode("c", "C", level=1), DiagramNode("d", "D", level=2)),
        edges=(DiagramEdge("a", "b"), DiagramEdge("a", "c"), DiagramEdge("c", "a"),
               DiagramEdge("d", "a")))
    lay = layout_diagram(right, x=0, y=0, width=1200, height=600, style=style)
    boxes = [b for b in lay.boxes if b.node_id]
    assert len(_clean(lay, 0, boxes)) == 1
    _clean(lay, 1, boxes)
    _clean(lay, 2, boxes)
    down = DiagramSpec("flow", (
        DiagramNode("a", "A", level=1), DiagramNode("b", "B", level=1),
        DiagramNode("c", "C", level=1), DiagramNode("d", "D", level=2),
        DiagramNode("e", "E", level=2), DiagramNode("f", "F", level=2)),
        edges=(DiagramEdge("a", "c"),), direction="down")
    dlay = layout_diagram(down, x=0, y=0, width=1200, height=600, style=style)
    dboxes = [b for b in dlay.boxes if b.node_id]
    assert len({b.y for b in dboxes[:3]}) == 1
    _clean(dlay, 0, dboxes)
    adj = DiagramSpec("flow", (
        DiagramNode("a", "A", level=1), DiagramNode("b", "B", level=1)),
        edges=(DiagramEdge("a", "b"),), direction="down")
    alay = layout_diagram(adj, x=0, y=0, width=800, height=400, style=style)
    asegs = _clean(alay, 0, [b for b in alay.boxes if b.node_id])
    assert len(asegs) == 1 and abs(asegs[0].y1 - asegs[0].y2) <= 0.02


def test_group_band_label() -> None:
    assert _style(layer_gap=80).layer_gap == 80
    with pytest.raises(DesignValidationError):
        _style(layer_gap=79)
    spec = DiagramSpec("architecture", (
        DiagramNode("a", "A", group="g1", level=1), DiagramNode("c", "C", group="g2", level=2)),
        edges=(DiagramEdge("a", "c"),), groups=(
            DiagramGroup("g1", "超长分组标签" * 5 + "超长分组标签超长分组"),
            DiagramGroup("g2", "G2")), direction="down")
    layout = layout_diagram(spec, x=0, y=0, width=800, height=620, style=_style())
    groups = {b.group_id: b for b in layout.boxes if b.role == "diagram-group"}
    nodes = [b for b in layout.boxes if b.node_id]
    assert all(0 <= g.x and g.x + g.w <= 800 and 0 <= g.y and g.y + g.h <= 620
               for g in groups.values())
    assert not _box_overlap(groups["g1"], groups["g2"])
    for gid, gbox in groups.items():
        assert all(_box_overlap(gbox, b) == (b.group_id == gid) for b in nodes)
    label = next(t for t in layout.texts
                 if t.role == "diagram-group-label" and t.group_id == "g1")
    assert label.text.endswith("…") and label.y + label.h <= groups["g1"].y + groups["g1"].h
    assert len(label.text.split("\n")) * label.size_px * label.line_height <= label.h + 0.05


def test_svg_resources() -> None:
    style, spec = _style(), _arch()
    svg = render_diagram_svg(spec, width=1400, height=640, style=style)
    assert svg == render_diagram_svg(spec, width=1400, height=640, style=style)
    assert ET.fromstring(svg).attrib["viewBox"] == "0 0 1400 640"
    assert all(bad not in svg for bad in ("<script", "foreignObject", "<image", "href=", "onload"))
    assert svg.count("http://") == 1 and "&lt;b&gt;" in svg and "<b>" not in svg
    assert all(f'data-pptf-role="{r}"' in svg for r in (
        "diagram-group", "diagram-node", "diagram-edge", "diagram-node-label"))
    assert 'marker-end="url(#pptf-diagram-arrow)"' in svg and "stroke-dasharray" in svg
