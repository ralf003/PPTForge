from __future__ import annotations

import json
from pathlib import Path

import pptforge.design.html_template as ht
from pptforge.design.diagram import DiagramEdge as DE
from pptforge.design.diagram import DiagramGroup as DG
from pptforge.design.diagram import DiagramNode as DN
from pptforge.design.diagram import DiagramSpec as DS
from pptforge.design.diagram import layout_diagram
from pptforge.design.html_template import (
    DeckOutline,
    outline_to_snapshot,
)
from pptforge.design.html_template import LabelValue as L
from pptforge.design.html_template import SlideElement as E
from pptforge.design.html_template import SlideSpec as S
from pptforge.design.html_templates import load_html_template

FIX = Path(__file__).parent / "fixtures" / "aesth011_demo_outline.json"


def _ov(a, b):
    return (min(a["x"] + a["w"], b["x"] + b["w"]) - max(a["x"], b["x"]) > 0.5
            and min(a["y"] + a["h"], b["y"] + b["h"]) - max(a["y"], b["y"]) > 0.5)


def _geom(snap):
    W, H = snap["width_px"], snap["height_px"]
    for p in snap["pages"]:
        bs = p["text_blocks"]
        for i, b in enumerate(bs):
            r, s = b["rect"], b["font_size_px"]
            assert b["text"].strip() and s >= 26 and r["w"] > 0 and r["h"] > 0
            assert r["x"] >= -0.5 and r["y"] >= -0.5
            assert r["x"] + r["w"] <= W + 0.5 and r["y"] + r["h"] <= H + 0.5
            assert all(not _ov(r, o["rect"]) for o in bs[i + 1:])


def _spec(group="接入层"):
    n = (DN(id="web", label="Web 前端入口"), DN(id="gw", label="统一网关", group="g", level=1),
         DN(id="svc", label="订单核心服务", group="g", level=2))
    return DS(kind="architecture", nodes=n, edges=(DE(source="web", target="gw"),),
              groups=(DG(id="g", label=group),))


def _ctx(sid):
    return ht._build_context(
        sid, load_html_template(sid), density="standard", cover_density="standard"
    )


def _dense():
    d, t = json.loads(FIX.read_text(encoding="utf-8")), "标准画布正文与密集排版验证"
    d["slides"][1]["elements"][0]["text"] = t * 2
    d["slides"].append({"role": "content", "title": "点",
                        "elements": [{"kind": "bullets", "items": [t] * 8}]})
    return DeckOutline.from_dict(d)


def _ok(ts, x, y, w, h):
    for i, t in enumerate(ts):
        assert t.size_px >= 26 and t.x >= x - 0.5 and t.y >= y - 0.5
        assert t.x + t.w <= x + w + 0.5 and t.y + t.h <= y + h + 0.5
        a = {"x": t.x, "y": t.y, "w": t.w, "h": t.h}
        assert all(not _ov(a, {"x": o.x, "y": o.y, "w": o.w, "h": o.h}) for o in ts[i + 1:])


def test_public_demo_standard_geometry():
    o = DeckOutline.from_dict(json.loads(FIX.read_text(encoding="utf-8")))
    for st in ("editorial", "swiss", "technical"):
        _geom(outline_to_snapshot(o, st))


def test_dense_elements_standard_geometry():
    for st in ("editorial", "swiss", "technical"):
        _geom(outline_to_snapshot(_dense(), st))


def test_compact_group_containment():
    sp, ctx = _spec("超长分组标签名称需要收缩或截断降级处理"), _ctx("swiss")
    sty = ht._diagram_style(ctx, sp, compact=True)
    assert sty.label_px < ctx.type_px["body"] and sty.group_px <= ctx.type_px["body"]
    lay = layout_diagram(sp, x=0, y=0, width=900, height=500, style=sty)
    for t in lay.texts:
        assert t.size_px >= 26 and t.x >= 0 and t.y >= 0
        assert t.x + t.w <= 900.5 and t.y + t.h <= 500.5
        role = "diagram-group" if t.role == "diagram-group-label" else "diagram-node"
        assert any(b.x <= t.x + 0.01 and b.y <= t.y + 0.01
                   and t.x + t.w <= b.x + b.w + 0.01 and t.y + t.h <= b.y + b.h + 0.51
                   for b in lay.boxes if b.role == role
                   and (not t.group_id or b.group_id == t.group_id))


def test_node_overflow_degrades_to_fallback():
    bad = DS(kind="architecture",
             nodes=tuple(DN(id=f"n{i}", label="超长节点标签" * 8, level=1) for i in range(6)))
    o = DeckOutline(title="T", slides=(
        S(role="content", title="图", elements=(E(kind="diagram", diagram=bad),)),))
    _geom(outline_to_snapshot(o, "swiss"))


def test_tiny_boxes_degrade_safely_without_overlap():
    sty = ht._STYLE_RENDERERS["swiss"](
        _ctx("swiss"), DeckOutline(title="T", slides=(S(role="cover", title="C"),)))
    assert sty._fit_text_box("很长的文本", 40.0, 5.0,
                             sty.type["caption"], sty.type["footnote"], 1.2)[:2] == ("", 26)
    c = ht._SlideCanvas("content", "content", "")
    ps = tuple(L(label=f"标签{i}内容较长", value="长值内容", note="长注释") for i in range(4))
    sty.statement_split(c, E(kind="text", text="主张正文"), E(kind="kv", pairs=ps),
                        100.0, 100.0, 420.0, 160.0)
    ts = [t for t in c.texts if t.role and t.role.startswith("statement-split-")
          and t.role != "statement-split-rule"]
    assert any(t.role == "statement-split-text" for t in ts)
    _ok(ts, 100.0, 100.0, 420.0, 160.0)
    b, bp = ht._SlideCanvas("content", "content", ""), tuple(
        L(label=f"标签{i}", value="100%", note="备注") for i in range(4))
    sty.el_metric_band(b, E(kind="metric-band", text="指标", pairs=bp), 100.0, 100.0, 1000.0, 140.0)
    p = next(s for s in b.shapes if s.role == "metric-band-panel")
    _ok([t for t in b.texts if t.role and t.role.startswith("metric-band-")], p.x, p.y, p.w, p.h)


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
