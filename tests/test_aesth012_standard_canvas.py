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

FIXTURE = Path(__file__).parent / "fixtures" / "aesth011_demo_outline.json"


def _geometry_ok(snap):
    W, H = snap["width_px"], snap["height_px"]
    for page in snap["pages"]:
        blocks = page["text_blocks"]
        for i, b in enumerate(blocks):
            r, s = b["rect"], b["font_size_px"]
            assert b["text"].strip() and s >= 26, (b["text"], s)
            assert r["w"] > 0 and r["h"] > 0
            assert r["x"] >= -0.5 and r["y"] >= -0.5
            assert r["x"] + r["w"] <= W + 0.5 and r["y"] + r["h"] <= H + 0.5
            for other in blocks[i + 1:]:
                o = other["rect"]
                overlap_x = min(r["x"] + r["w"], o["x"] + o["w"]) - max(r["x"], o["x"])
                overlap_y = min(r["y"] + r["h"], o["y"] + o["h"]) - max(r["y"], o["y"])
                assert overlap_x <= 0.5 or overlap_y <= 0.5, (b["text"], other["text"])


def _spec(group="接入层"):
    return DS(
        kind="architecture",
        nodes=(
            DN(id="web", label="Web 前端入口"),
            DN(id="gw", label="统一网关", group="g", level=1),
            DN(id="svc", label="订单核心服务", group="g", level=2),
        ),
        edges=(DE(source="web", target="gw"),), groups=(DG(id="g", label=group),),
    )


def _style(style_id, spec, compact=True):
    ctx = ht._build_context(
        style_id, load_html_template(style_id), density="standard", cover_density="standard"
    )
    return ctx, ht._diagram_style(ctx, spec, compact=compact)


def test_public_demo_standard_geometry():
    outline = DeckOutline.from_dict(json.loads(FIXTURE.read_text(encoding="utf-8")))
    for style in ("editorial", "swiss", "technical"):
        _geometry_ok(outline_to_snapshot(outline, style))


def test_dense_elements_standard_geometry():
    t = "标准画布正文与密集排版验证"
    pairs = tuple(L(label=f"标签{i}", value="100%", note="备注") for i in range(3))
    tl = tuple(L(label=f"Q{i}", value=t, note="备注") for i in range(6))
    rows = tuple((f"行{i}", "正文18pt", "正文27pt") for i in range(3))
    outline = DeckOutline(title="T", slides=(
        S(role="content", title="图", elements=(E(kind="diagram", diagram=_spec()),)),
        S(role="content", title="账", elements=(E(kind="text", text=t), E(kind="kv", pairs=pairs))),
        S(role="timeline", title="线", elements=(E(kind="timeline", pairs=tl),)),
        S(role="data", title="数", elements=(E(kind="metric-band", text=t, pairs=pairs),)),
        S(role="comparison", title="阵", elements=(E(
            kind="matrix", text=t, headers=("维度", "A", "B"), rows=rows),)),
        S(role="quote", title="引", elements=(E(
            kind="pull-quote", text=t + "：可读可编辑。", caption="— 评审记录"),)),
        S(role="content", title="点", elements=(E(kind="bullets", items=(t,) * 8),)),
    ))
    for style in ("editorial", "swiss", "technical"):
        _geometry_ok(outline_to_snapshot(outline, style))


def test_compact_and_group_long_labels_stay_in_boxes():
    spec = _spec("超长分组标签名称需要收缩或截断降级处理")
    ctx, style = _style("swiss", spec, compact=True)
    assert style.label_px < ctx.type_px["body"] and style.group_px <= ctx.type_px["body"]
    layout = layout_diagram(spec, x=0, y=0, width=900, height=500, style=style)
    for t in layout.texts:
        assert t.size_px >= 26, (t.role, t.size_px)
        assert t.x >= -0.5 and t.y >= -0.5
        assert t.x + t.w <= 900.5 and t.y + t.h <= 500.5
        boxes = [b for b in layout.boxes if b.role == (
            "diagram-group" if t.role == "diagram-group-label" else "diagram-node"
        ) and (not t.group_id or b.group_id == t.group_id)]
        assert any(
            b.x <= t.x + 0.01 and b.y <= t.y + 0.01
            and t.x + t.w <= b.x + b.w + 0.01 and t.y + t.h <= b.y + b.h + 0.51
            for b in boxes
        ), t.role


def test_diagram_node_overflow_degrades_to_fallback():
    bad = DS(
        kind="architecture",
        nodes=tuple(DN(id=f"n{i}", label="超长节点标签" * 8, level=1) for i in range(6)),
    )
    outline = DeckOutline(title="T", slides=(
        S(role="content", title="图", elements=(E(kind="diagram", diagram=bad),)),
    ))
    _geometry_ok(outline_to_snapshot(outline, "swiss"))


def test_small_boxes_never_drop_content():
    ctx = ht._build_context(
        "swiss", load_html_template("swiss"), density="standard", cover_density="standard"
    )
    style = ht._STYLE_RENDERERS["swiss"](
        ctx, DeckOutline(title="T", slides=(S(role="cover", title="C"),))
    )
    shown, _, shown_h = style._fit_text_box(
        "很长的文本", 40.0, 5.0, style.type["caption"], style.type["footnote"], 1.2
    )
    assert shown and shown_h > 0.0
    canvas = ht._SlideCanvas("content", "content", "")
    style.statement_split(canvas, E(kind="text", text="主张"), E(kind="kv", pairs=tuple(
        L(label=f"标签{i}内容较长需要截断", value="长值内容", note="长注释内容")
        for i in range(4)
    )), 100.0, 100.0, 420.0, 360.0)
    roles = ("statement-split-label", "statement-split-value", "statement-split-note")
    for role in roles:
        items = [t for t in canvas.texts if t.role == role]
        assert len(items) == 4 and all(t.text.strip() and t.h > 0 for t in items)
    band = ht._SlideCanvas("content", "content", "")
    style.el_metric_band(band, E(kind="metric-band", text="指标口径说明", pairs=tuple(
        L(label=f"指标标签{i}", value="100%", note="备注") for i in range(4)
    )), 100.0, 100.0, 1000.0, 220.0)
    assert any(t.role == "metric-band-context" and t.text.strip() for t in band.texts)
    assert len([t for t in band.texts if t.role == "metric-band-label" and t.text.strip()]) == 4


def test_editorial_centered_bullets_use_full_row_box():
    ctx = ht._build_context(
        "editorial", load_html_template("editorial"), density="standard", cover_density="standard"
    )
    style = ht._STYLE_RENDERERS["editorial"](
        ctx, DeckOutline(title="T", slides=(S(role="cover", title="C"),))
    )
    canvas = ht._SlideCanvas("content", "content", "")
    style.el_bullets(canvas, E(kind="bullets", items=("短一", "短二", "短三", "短四")),
                     100.0, 100.0, 1680.0, 584.0)
    nums = [t for t in canvas.texts if t.role == "bullet-number"]
    bodies = [t for t in canvas.texts if t.role == "bullet"]
    assert len(nums) == len(bodies) == 4
    assert all(t.valign == "middle" for t in bodies)
    assert all(n.h == b.h for n, b in zip(nums, bodies, strict=True))
