"""AESTH-011 确定性架构/流程图组件单测（无 skip）。"""
from __future__ import annotations

import xml.etree.ElementTree as ET

import pytest

from pptforge.design.diagram import DiagramEdge as E
from pptforge.design.diagram import DiagramGroup as G
from pptforge.design.diagram import DiagramNode as N
from pptforge.design.diagram import DiagramSpec as S
from pptforge.design.diagram import DiagramStyle
from pptforge.design.diagram import layout_diagram as LD
from pptforge.design.diagram import render_diagram_svg as rsvg
from pptforge.design.errors import DesignValidationError as Err
from pptforge.design.stylepacks import get_stylepack

_LONG = "超长分组标签" * 5 + "超长分组标签超长分组"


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


def _arch() -> S:
    return S("architecture", (
        N("web", "Web <b>"), N("app", "App"),
        N("gw", "GW", group="e", level=1),
        N("svc", "Svc", group="s", level=2),
        N("pay", "Pay", group="s", level=2),
        N("db", "DB", group="d", level=3)), edges=(
        E("web", "gw"), E("gw", "svc"),
        E("gw", "pay"), E("pay", "db"),
        E("pay", "svc")), groups=(
        G("e", "Entry"), G("s", "Service"), G("d", "Data")))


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
    lambda: S("nope", (N("a", "A"),)),
    lambda: S("flow", (N("a", "A", group="x"),),
                        groups=(G("g", "G"),)),
    lambda: N("a\n", "A"),
    lambda: N("a", "A\x00"),
    lambda: G("g", "G\x1b"),
])
def test_validation_errors(factory: object) -> None:
    with pytest.raises(Err):
        factory()  # type: ignore[operator]


def test_group_norm_min_w() -> None:
    assert N("a", "A", group=" svc ").group == "svc"
    assert N("a", "A", group=None).group == ""  # type: ignore[arg-type]
    spec = S("flow", (
        N("a", "A", group=" g ", level=1), N("b", "B", group="g", level=1)),
        edges=(E("a", "b"),), groups=(G("g", "G"),))
    layout = LD(spec, x=0, y=0, width=800, height=500, style=_style())
    assert {b.group_id for b in layout.boxes if b.node_id} == {"g"}
    with pytest.raises(Err):
        LD(spec, x=0, y=0, width=250, height=500, style=_style(node_min_w=200))
    for bad in ({"palette": None}, {"fonts": None}, {"weights": []}):
        with pytest.raises(Err):
            _style(**bad)
    mutated = _arch()
    mutated.edges = (E("ghost", "web"),)
    with pytest.raises(Err):
        LD(mutated, x=0, y=0, width=1400, height=640, style=_style())


def test_arch_layout() -> None:
    style, spec = _style(), _arch()
    layout = LD(spec, x=40, y=30, width=1400, height=640, style=style)
    assert layout == LD(spec, x=40, y=30, width=1400, height=640, style=style)
    assert (layout.kind, layout.direction) == ("architecture", "right")
    assert layout.layers == (("web", "app"), ("gw",), ("svc", "pay"), ("db",))
    nodes = {b.node_id: b for b in layout.boxes if b.node_id}
    groups = {b.group_id: b for b in layout.boxes if b.role == "diagram-group"}
    assert (nodes["gw"].level, nodes["db"].level) == (1, 3)
    assert all(b.w >= style.node_min_w for b in nodes.values())
    items = list(nodes.values())
    assert all(not _box_overlap(a, b) for i, a in enumerate(items) for b in items[i + 1:])
    for gid, gbox in groups.items():
        members = [b for b in items if b.group_id == gid]
        assert members and all(gbox.x <= b.x and gbox.y <= b.y and b.x + b.w <= gbox.x + gbox.w
                               and b.y + b.h <= gbox.y + gbox.h for b in members)
    assert {s.edge_index for s in layout.segments if s.arrow_end} == set(range(5))


def test_same_layer_routes() -> None:
    style = _style()
    right = S("flow", (
        N("a", "A", level=1), N("b", "B", level=1),
        N("c", "C", level=1)),
        edges=(E("a", "b"), E("a", "c"), E("c", "a")))
    lay = LD(right, x=0, y=0, width=1200, height=600, style=style)
    boxes = [b for b in lay.boxes if b.node_id]
    assert len(_clean(lay, 0, boxes)) == 1
    _clean(lay, 1, boxes)
    _clean(lay, 2, boxes)
    down = S("flow", (
        N("a", "A", level=1), N("b", "B", level=1),
        N("c", "C", level=1), N("d", "D", level=2),
        N("e", "E", level=2), N("f", "F", level=2)),
        edges=(E("a", "c"),), direction="down")
    dlay = LD(down, x=0, y=0, width=1200, height=600, style=style)
    dboxes = [b for b in dlay.boxes if b.node_id]
    assert len({b.y for b in dboxes[:3]}) == 1
    _clean(dlay, 0, dboxes)
    adj = S("flow", (
        N("a", "A", level=1), N("b", "B", level=1)),
        edges=(E("a", "b"),), direction="down")
    alay = LD(adj, x=0, y=0, width=800, height=400, style=style)
    asegs = _clean(alay, 0, [b for b in alay.boxes if b.node_id])
    assert len(asegs) == 1 and abs(asegs[0].y1 - asegs[0].y2) <= 0.02


def test_group_band_label() -> None:
    assert _style(layer_gap=80).layer_gap == 80
    with pytest.raises(Err):
        _style(layer_gap=79)
    spec = S("architecture", (
        N("a", "A", group="g1", level=1), N("c", "C", group="g2", level=2)),
        edges=(E("a", "c"),), groups=(
            G("g1", _LONG),
            G("g2", "G2")), direction="down")
    layout = LD(spec, x=0, y=0, width=800, height=620, style=_style())
    groups = {b.group_id: b for b in layout.boxes if b.role == "diagram-group"}
    nodes = [b for b in layout.boxes if b.node_id]
    for gid, gbox in groups.items():
        assert all(_box_overlap(gbox, b) == (b.group_id == gid) for b in nodes)
    label = next(t for t in layout.texts
                 if t.role == "diagram-group-label" and t.group_id == "g1")
    assert label.text.endswith("…") and label.y + label.h <= groups["g1"].y + groups["g1"].h
    assert len(label.text.split("\n")) * label.size_px * label.line_height <= label.h + 0.05
    tight = S("architecture", (
        N("a", "A", group="g1", level=1), N("b", "B", group="g2", level=2),
        N("c", "C", group="g2", level=2)),
        edges=(E("a", "b"), E("a", "c")),
        groups=(G("g1", "G1"), G("g2", "G2")), direction="down")
    tl = LD(tight, x=0, y=0, width=800, height=360, style=_style())
    gboxes = [b for b in tl.boxes if b.role == "diagram-group"]
    gtexts = [t for t in tl.texts if t.role == "diagram-group-label"]
    for seg in (s for s in tl.segments if abs(s.y1 - s.y2) <= 0.02):
        assert all(not _hits(seg, b) for b in gboxes + gtexts)


def test_wrap_and_tiny_group() -> None:
    tiny = _style(label_px=10, node_min_w=8, node_max_w=8, node_pad=1)
    with pytest.raises(Err):
        LD(S("flow", (N("a", "宽"),)),
                       x=0, y=0, width=100, height=200, style=tiny)
    tiny_g = _style(label_px=4, node_min_w=6, node_max_w=6, node_pad=1,
                    group_pad=0, group_gap=0, layer_gap=56)
    spec = S("architecture", (N("a", "A", group="g1", level=1),),
                       groups=(G("g1", _LONG),),
                       direction="down")
    lay = LD(spec, x=0, y=0, width=200, height=200, style=tiny_g)
    label = next(t for t in lay.texts if t.role == "diagram-group-label")
    assert label.text.endswith("…") and "……" not in label.text
    assert all(len(line) <= 1 for line in label.text.split("\n"))


def test_svg_resources() -> None:
    style, spec = _style(), _arch()
    svg = rsvg(spec, width=1400, height=640, style=style)
    assert svg == rsvg(spec, width=1400, height=640, style=style)
    assert ET.fromstring(svg).attrib["viewBox"] == "0 0 1400 640"
    assert all(bad not in svg for bad in ("<script", "foreignObject", "<image", "href=", "onload"))
    assert svg.count("http://") == 1 and "&lt;b&gt;" in svg and "<b>" not in svg
    assert all(f'data-pptf-role="{r}"' in svg for r in ("diagram-group", "diagram-edge"))
    assert 'marker-end="url(#pptf-diagram-arrow)"' in svg and "stroke-dasharray" in svg
