"""AESTH-011 确定性架构/流程图组件单测（无 skip）。"""
from __future__ import annotations

import xml.etree.ElementTree as ET
from dataclasses import replace as R

import pytest

from pptforge.design.diagram import DiagramEdge as E
from pptforge.design.diagram import DiagramGroup as G
from pptforge.design.diagram import DiagramNode as N
from pptforge.design.diagram import DiagramSpec as S
from pptforge.design.diagram import DiagramStyle
from pptforge.design.diagram import layout_diagram as LD
from pptforge.design.diagram import layout_to_svg as S2V
from pptforge.design.errors import DesignValidationError as Err
from pptforge.design.stylepacks import get_stylepack

_LONG = "超长分组标签" * 5 + "超长分组标签超长分组"


def _n(i, lv=None, g=""):
    return N(i, i, group=g, level=lv)


def _style(**kw):
    f = "Microsoft YaHei"
    d = dict(
        palette={k: "#" + v for k, v in get_stylepack("swiss").tokens.palette.items()},
        fonts={"display": f, "body": f, "mono": "IBM Plex Mono"},
        weights={"body": 400, "strong": 600, "label": 600, "display": 700},
        label_px=28, group_px=18, node_min_w=150, node_max_w=240, node_max_h=120,
        node_pad=12, node_gap=16, group_pad=12, group_gap=32, layer_gap=96, line_px=2)
    d.update(kw)
    return DiagramStyle(**d)


def _arch():
    return S("architecture", (
        N("web", "Web <b>"), _n("app"), _n("gw", 1, "e"), _n("svc", 2, "s"),
        _n("pay", 2, "s"), _n("db", 3, "d")),
        edges=(E("web", "gw"), E("gw", "svc"), E("gw", "pay"), E("pay", "db"),
               E("pay", "svc")),
        groups=(G("e", "Entry"), G("s", "Service"), G("d", "Data")))


def _hits(s, b, eps=0.6):
    assert abs(s.x1 - s.x2) <= 0.02 or abs(s.y1 - s.y2) <= 0.02
    if abs(s.x1 - s.x2) <= 0.02:
        lo, hi = sorted((s.y1, s.y2))
        return b.x + eps < s.x1 < b.x + b.w - eps and lo < b.y + b.h - eps and hi > b.y + eps
    lo, hi = sorted((s.x1, s.x2))
    return b.y + eps < s.y1 < b.y + b.h - eps and lo < b.x + b.w - eps and hi > b.x + eps


def _overlap(a, b):
    ax = min(max(a.x1, a.x2), max(b.x1, b.x2)) - max(min(a.x1, a.x2), min(b.x1, b.x2))
    ay = min(max(a.y1, a.y2), max(b.y1, b.y2)) - max(min(a.y1, a.y2), min(b.y1, b.y2))
    return (abs(ax) <= 0.5 and ay > 0.5) or (abs(ay) <= 0.5 and ax > 0.5)


def _clean(layout, idx, boxes):
    segs = [s for s in layout.segments if s.edge_index == idx]
    assert segs and all(not _hits(s, b) for s in segs for b in boxes)
    assert all(not _overlap(a, b) for i, a in enumerate(segs) for b in segs[i + 1:])
    return segs


def _no_cross(lay):
    segs = lay.segments
    assert all(not _overlap(a, b) for i, a in enumerate(segs)
               for b in segs[i + 1:] if a.edge_index != b.edge_index)


@pytest.mark.parametrize("bad", [
    lambda: S("nope", (N("a", "A"),)),
    lambda: S("flow", (N("a", "A", group="x"),), groups=(G("g", "G"),)),
    lambda: N("a\n", "A"),
    lambda: N("a", "A\x00"),
    lambda: N("a", "A\uffff"),
    lambda: G("g", "G\x1b"),
    lambda: G("g", "G\ud800"),
    lambda: S("flow", tuple(N(f"n{i}", "x") for i in range(121))),
    lambda: S("flow", ()),
    lambda: S("flow", (N("a", "A"),), edges=(E("a", "a"),)),
])
def test_invalid(bad):
    with pytest.raises(Err):
        bad()


def test_nested_and_types():
    assert N("a", "A", group=" svc ").group == "svc"
    assert N("a", "A", group=None).group == ""
    spec = S("flow", (_n("a", 1, " g "), _n("b", 1, "g")), edges=(E("a", "b"),),
             groups=(G("g", "G"),))
    lay = LD(spec, x=0, y=0, width=800, height=500, style=_style())
    assert {b.group_id for b in lay.boxes if b.node_id} == {"g"}
    with pytest.raises(Err):
        LD(spec, x=0, y=0, width=250, height=500, style=_style(node_min_w=200))
    for st in ({"palette": None}, {"fonts": None}, {"weights": []}):
        with pytest.raises(Err):
            _style(**st)
    for b in (float("nan"), float("inf")):
        with pytest.raises(Err):
            LD(S("flow", (_n("a"),)), x=b, y=0, width=200, height=100, style=_style())
    for attr, val in (("edges", (E("ghost", "a"),)), ("label", "A\x00"), ("level", "x")):
        s = S("flow", (_n("a"),))
        setattr(s, attr, val) if attr == "edges" else setattr(s.nodes[0], attr, val)
        with pytest.raises(Err):
            LD(s, x=0, y=0, width=200, height=100, style=_style())


def test_same_layer_routes():
    st = _style()
    right = S("flow", (_n("a", 1), _n("b", 1), _n("c", 1)),
              edges=(E("a", "b"), E("a", "c"), E("c", "a")))
    lay = LD(right, x=0, y=0, width=1200, height=600, style=st)
    boxes = [b for b in lay.boxes if b.node_id]
    assert len(_clean(lay, 0, boxes)) == 1
    _clean(lay, 1, boxes)
    _clean(lay, 2, boxes)
    _no_cross(lay)
    skip = S("flow", (_n("a", 1), _n("b", 1), _n("c", 2), _n("d", 3), _n("e", 3)),
             edges=(E("a", "e"), E("b", "d")))
    _no_cross(LD(skip, x=0, y=0, width=1200, height=600, style=st))
    down = S("flow", tuple(_n(c, 1 if c in "abc" else 2) for c in "abcdef"),
             edges=(E("a", "c"),), direction="down")
    dl = LD(down, x=0, y=0, width=1200, height=600, style=st)
    db = [b for b in dl.boxes if b.node_id]
    assert len({b.y for b in db[:3]}) == 1
    _clean(dl, 0, db)
    adj = S("flow", (_n("a", 1), _n("b", 1)), edges=(E("a", "b"),), direction="down")
    al = LD(adj, x=0, y=0, width=800, height=400, style=st)
    asegs = _clean(al, 0, [b for b in al.boxes if b.node_id])
    assert len(asegs) == 1 and abs(asegs[0].y1 - asegs[0].y2) <= 0.02
    dg = S("flow", (_n("a", 1, "g1"), _n("b", 1, "g2")), edges=(E("a", "b"),),
           groups=(G("g1", "G1"), G("g2", "G2")))
    dgl = LD(dg, x=0, y=0, width=800, height=400, style=st)
    assert all(not _hits(s, t) for s in dgl.segments for t in dgl.texts
               if t.role == "diagram-group-label")


def test_group_band_label():
    assert _style(layer_gap=84).layer_gap == 84
    with pytest.raises(Err):
        _style(layer_gap=83)
    spec = S("architecture", (_n("a", 1, "g1"), _n("c", 2, "g2")), edges=(E("a", "c"),),
             groups=(G("g1", _LONG), G("g2", "G2")), direction="down")
    lay = LD(spec, x=0, y=0, width=800, height=620, style=_style())
    groups = {b.group_id: b for b in lay.boxes if b.role == "diagram-group"}
    nodes = [b for b in lay.boxes if b.node_id]
    for gid, gb in groups.items():
        assert all((gb.x < b.x + b.w and b.x < gb.x + gb.w and gb.y < b.y + b.h
                    and b.y < gb.y + gb.h) == (b.group_id == gid) for b in nodes)
    label = next(t for t in lay.texts if t.role == "diagram-group-label" and t.group_id == "g1")
    assert label.text.endswith("…") and label.y + label.h <= groups["g1"].y + groups["g1"].h
    assert len(label.text.split("\n")) * label.size_px * 1.2 <= label.h + 0.05
    tight = S("architecture", (_n("a", 1, "g1"), _n("b", 2, "g2"), _n("c", 2, "g2")),
              edges=(E("a", "b"), E("a", "c")), groups=(G("g1", "G1"), G("g2", "G2")),
              direction="down")
    tl = LD(tight, x=0, y=0, width=800, height=360, style=_style())
    gbs = [b for b in tl.boxes if b.role == "diagram-group"]
    gts = [t for t in tl.texts if t.role == "diagram-group-label"]
    for seg in (s for s in tl.segments if abs(s.y1 - s.y2) <= 0.02):
        assert all(not _hits(seg, b) for b in gbs + gts)
    hs = [s for s in LD(tight, x=0, y=0, width=800, height=360,
                        style=_style(layer_gap=84)).segments if abs(s.y1 - s.y2) <= 0.02]
    assert all(not _overlap(a, b) for i, a in enumerate(hs) for b in hs[i + 1:])


def test_wrap_and_zero_gap():
    tiny = _style(label_px=10, node_min_w=8, node_max_w=8, node_pad=1)
    with pytest.raises(Err):
        LD(S("flow", (N("a", "宽"),)), x=0, y=0, width=100, height=200, style=tiny)
    tg = _style(label_px=4, node_min_w=6, node_max_w=6, node_pad=1,
                group_pad=0, group_gap=0, layer_gap=60)
    lay = LD(S("architecture", (_n("a", 1, "g1"),), groups=(G("g1", _LONG),),
               direction="down"), x=0, y=0, width=200, height=200, style=tg)
    label = next(t for t in lay.texts if t.role == "diagram-group-label")
    assert label.text.endswith("…") and "……" not in label.text
    assert all(len(x) <= 1 for x in label.text.split("\n"))
    zg = _style(node_min_w=5, node_pad=1, group_px=4, group_pad=0, group_gap=0,
                layer_gap=26, node_gap=0)
    zspec = S("architecture", tuple(_n(c, i, f"g{i}") for i, c in enumerate("abc")),
              groups=tuple(G(f"g{i}", "G") for i in range(3)), direction="down")
    with pytest.raises(Err):
        LD(zspec, x=0, y=0, width=200, height=70, style=zg)


def test_svg_resources():
    st, spec = _style(), _arch()
    svg = S2V(LD(spec, x=0, y=0, width=1400, height=640, style=st), st)
    assert ET.fromstring(svg).attrib["viewBox"] == "0 0 1400 640"
    assert svg.count("http://") == 1 and "href=" not in svg and "<script" not in svg
    assert "&lt;b&gt;" in svg and "##" not in svg and 'data-pptf-role="diagram-edge"' in svg
    assert st.palette["surface"] in svg
    p, f2, w2 = (dict(x) for x in (st.palette, st.fonts, st.weights))
    st2 = _style(palette=p, fonts=f2, weights=w2)
    unit = S("flow", (_n("a"),))
    f2["display"], w2["strong"], p["ink"] = 'x" onload="bad', 900, "#000000"
    s2 = S2V(LD(unit, x=0, y=0, width=200, height=100, style=st2), st2)
    assert 'font-weight="600"' in s2 and st2.palette["ink"] in s2
    assert "onload" not in s2
    lay2 = LD(S("flow", (_n("a"), _n("b", 1)), edges=(E("a", "b"),)),
              x=0, y=0, width=500, height=200, style=st)
    svg2 = S2V(lay2, st)

    def mid(text):
        root = ET.fromstring(text)
        m = next(e.attrib["id"] for e in root.iter() if e.tag.endswith("marker"))
        assert {e.attrib["marker-end"] for e in root.iter()
                if "marker-end" in e.attrib} == {f"url(#{m})"}
        return m

    assert mid(svg) != mid(svg2)
    good = LD(unit, x=0, y=0, width=200, height=100, style=st)
    for bad in (
        R(good, kind="bad"),
        R(good, boxes=(R(good.boxes[0], role="bad"),)),
        R(good, texts=(R(good.texts[0], role="bad"),)),
        R(good, bounds=(float("nan"), 0, 200, 100)),
        R(good, texts=(R(good.texts[0], size_px="12"),)),
        R(good, texts=(R(good.texts[0], text="A\x00"),)),
        R(good, bounds=(0, 0, 200)),
    ):
        with pytest.raises(Err):
            S2V(bad, st)
