import json
from pathlib import Path

import pptforge.design.html_template as ht
from pptforge.design.diagram import DiagramEdge as DE
from pptforge.design.diagram import DiagramGroup as DG
from pptforge.design.diagram import DiagramNode as DN
from pptforge.design.diagram import DiagramSpec as DS
from pptforge.design.diagram import _clip_lines, _fit_node, _width, layout_diagram
from pptforge.design.html_template import (
    DeckOutline,
    outline_to_snapshot,
)
from pptforge.design.html_template import LabelValue as L
from pptforge.design.html_template import SlideElement as E
from pptforge.design.html_template import SlideSpec as S
from pptforge.design.html_templates import load_html_template

FIX = Path(__file__).parent / "fixtures" / "aesth011_demo_outline.json"


def _rects_ok(rs, x, y, w, h):
    for i, (a, b, c, d) in enumerate(rs):
        assert a >= x - 0.5 and b >= y - 0.5 and a + c <= x + w + 0.5 and b + d <= y + h + 0.5
        for e, f, g, k in rs[i + 1:]:
            assert not (min(a + c, e + g) - max(a, e) > 0.5
                        and min(b + d, f + k) - max(b, f) > 0.5)


def _geom(snap):
    W, H = snap["width_px"], snap["height_px"]
    for p in snap["pages"]:
        bs = p["text_blocks"]
        assert all(b["text"].strip() and b["font_size_px"] >= 26 for b in bs)
        _rects_ok([(r["x"], r["y"], r["w"], r["h"]) for r in (b["rect"] for b in bs)], 0, 0, W, H)


def _spec(group="接入层", node="订单核心服务"):
    n = (DN(id="web", label="Web 前端入口"), DN(id="gw", label="统一网关", group="g", level=1),
         DN(id="svc", label=node, group="g", level=2))
    return DS(kind="architecture", nodes=n, edges=(DE(source="web", target="gw"),),
              groups=(DG(id="g", label=group),))


def _ctx(sid):
    return ht._build_context(
        sid, load_html_template(sid), density="standard", cover_density="standard"
    )


def _dense():
    d, t = json.loads(FIX.read_text(encoding="utf-8")), "标准画布正文密集排版验证"
    d["slides"][1]["elements"][0]["text"] = t * 2
    tl = d["slides"][2]["elements"][0]
    tl["pairs"] = [dict(p, note="较长备注用于验证多行时间线限高不重叠")
                   for p in (tl["pairs"] * 2)[:6]]
    d["slides"].append({"role": "content", "title": "点",
                        "elements": [{"kind": "bullets", "items": [t] * 8}]})
    return DeckOutline.from_dict(d)


def _layout_ok(lay, w, h):
    _rects_ok([(t.x, t.y, t.w, t.h) for t in lay.texts], 0, 0, w, h)
    for t in lay.texts:
        assert all(_width(line, t.size_px) <= t.w + 0.01 for line in t.text.split("\n"))
        role = "diagram-group" if t.role == "diagram-group-label" else "diagram-node"
        assert any(b.x <= t.x + 0.01 and b.y <= t.y + 0.01
                   and t.x + t.w <= b.x + b.w + 0.01 and t.y + t.h <= b.y + b.h + 0.51
                   for b in lay.boxes if b.role == role
                   and (not t.group_id or b.group_id == t.group_id))


def test_dense_editorial_geometry():
    _geom(outline_to_snapshot(_dense(), "editorial"))


def test_dense_swiss_technical_geometry():
    for st in ("swiss", "technical"):
        _geom(outline_to_snapshot(_dense(), st))


def test_compact_and_noncompact_diagram_geometry():
    ctx, sp = _ctx("swiss"), _spec("超长分组标签名称需要收缩截断",
                                   "超长节点标签内容需要收缩截断保持框内")
    for compact in (True, False):
        sty = ht._diagram_style(ctx, sp, compact=compact)
        if compact:
            assert sty.label_px < ctx.type_px["body"]
        _layout_ok(layout_diagram(sp, x=0, y=0, width=900, height=500, style=sty), 900, 500)
    sp1 = _spec("组")
    assert layout_diagram(sp1, x=0, y=0, width=680, height=420,
                          style=ht._diagram_style(ctx, sp1, compact=True)).texts
    tok = _spec("group: verylongtoken0123456789",
                "note: verylongtoken0123456789")
    for compact in (True, False):
        sty = ht._diagram_style(ctx, tok, compact=compact)
        _layout_ok(layout_diagram(tok, x=0, y=0, width=900, height=500, style=sty), 900, 500)
    assert _clip_lines("短", 100, 100, 20, 1.2) == ["短"]
    assert _clip_lines("  ", 100, 100, 20, 1.2) == []
    node_box = next(b for b in layout_diagram(sp, x=0, y=0, width=900, height=500,
                                               style=ht._diagram_style(ctx, sp, compact=True)).boxes
                    if b.role == "diagram-node")
    node = DN(id="a", label="A")
    object.__setattr__(node, "label", "")
    empty = _fit_node(node, node_box, ht._diagram_style(ctx, sp, compact=True))
    assert empty.text == "" and empty.h == 0.0 and empty.x >= node_box.x and empty.y >= node_box.y


def test_tiny_boxes_degrade_safely_without_overlap():
    sty = ht._STYLE_RENDERERS["swiss"](
        _ctx("swiss"), DeckOutline(title="T", slides=(S(role="cover", title="C"),)))
    c = ht._SlideCanvas("content", "content", "")
    ps = tuple(L(label=f"标签{i}内容较长", value="长值内容", note="长注释") for i in range(4))
    sty.statement_split(c, E(kind="text", text="主张正文"), E(kind="kv", pairs=ps),
                        100.0, 100.0, 420.0, 160.0)
    ts = [t for t in c.texts if t.role and t.role.startswith("statement-split-")
          and t.role != "statement-split-rule"]
    _rects_ok([(t.x, t.y, t.w, t.h) for t in ts], 100.0, 100.0, 420.0, 160.0)
    b, bp = ht._SlideCanvas("content", "content", ""), tuple(
        L(label=f"标签{i}", value="100%", note="备注") for i in range(4))
    sty.el_metric_band(b, E(kind="metric-band", text="指标", pairs=bp), 100.0, 100.0, 1000.0, 140.0)
    p = next(s for s in b.shapes if s.role == "metric-band-panel")
    bt = [t for t in b.texts if t.role and t.role.startswith("metric-band-")]
    _rects_ok([(t.x, t.y, t.w, t.h) for t in bt], p.x, p.y, p.w, p.h)
    se = ht._STYLE_RENDERERS["editorial"](
        _ctx("editorial"), DeckOutline(title="T", slides=(S(role="cover", title="C"),)))
    cb = ht._SlideCanvas("content", "content", "")
    be = E(kind="bullets", items=("条目一", "条目二"))
    object.__setattr__(be, "items", ("条目一", "", "条目三"))
    se.el_bullets(cb, be, 100.0, 100.0, 800.0, 120.0)
    bl = [t for t in cb.texts if t.role == "bullet"]
    assert bl[0].text.startswith("01 条目一") and "02 条目三" in bl[0].text
    assert "03 " not in bl[0].text
    _rects_ok([(t.x, t.y, t.w, t.h) for t in bl], 100.0, 100.0, 800.0, 120.0)


def test_fit_text_box_early_returns():
    sty = ht._STYLE_RENDERERS["swiss"](
        _ctx("swiss"), DeckOutline(title="T", slides=(S(role="cover", title="C"),)))
    cap, foot = sty.type["caption"], sty.type["footnote"]
    assert sty._fit_text_box("很长的文本", 40.0, 5.0, cap, foot, 1.2)[:2] == ("", 26)
    for h in (0.0, -2.0):
        assert sty._fit_text_box("文", 40.0, h, cap, foot, 1.2)[:2] == ("", cap)


def test_editorial_centered_bullets_use_full_row():
    sty = ht._STYLE_RENDERERS["editorial"](
        _ctx("editorial"), DeckOutline(title="T", slides=(S(role="cover", title="C"),)))
    c = ht._SlideCanvas("content", "content", "")
    sty.el_bullets(c, E(kind="bullets", items=("短一", "短二", "短三", "短四")),
                   100.0, 100.0, 1680.0, 584.0)
    ns = [t for t in c.texts if t.role == "bullet-number"]
    bs = [t for t in c.texts if t.role == "bullet"]
    assert len(ns) == len(bs) == 4 and all(t.valign == "middle" for t in bs)
    assert all(n.h == b.h for n, b in zip(ns, bs, strict=True))
