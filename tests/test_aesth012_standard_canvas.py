import json
import tempfile
from pathlib import Path

import pptforge.design.html_template as ht
from pptforge.design.diagram import DiagramEdge as DE
from pptforge.design.diagram import DiagramGroup as DG
from pptforge.design.diagram import DiagramNode as DN
from pptforge.design.diagram import DiagramSpec as DS
from pptforge.design.diagram import layout_diagram
from pptforge.design.html_native import convert_html_to_native
from pptforge.design.html_template import (
    DeckOutline,
    outline_to_snapshot,
)
from pptforge.design.html_template import LabelValue as L
from pptforge.design.html_template import SlideElement as E
from pptforge.design.html_template import SlideSpec as S
from pptforge.design.html_templates import load_html_template

FIXTURE = Path(__file__).parent / "fixtures" / "aesth011_demo_outline.json"


def _w(ch):
    if ord(ch) >= 0x2E80:
        return 1.0
    if ch in " ilI.,:;'|!()[]{}":
        return 0.32
    return 0.88 if ch in "MW@%" else (0.68 if ch.isupper() else 0.56)


def _fits(snap):
    W, H = snap["width_px"], snap["height_px"]
    for p in snap["pages"]:
        for b in p["text_blocks"]:
            r, s = b["rect"], b["font_size_px"]
            assert s >= 26 and r["x"] >= -0.5 and r["y"] >= -0.5
            assert r["x"] + r["w"] <= W + 0.5 and r["y"] + r["h"] <= H + 0.5
            lim, total = max(1.0, r["w"] * 0.96), 0
            for para in b["text"].split("\n"):
                n, used = 1, 0.0
                for ch in para:
                    cw = _w(ch) * s
                    if used > 0.0 and used + cw > lim:
                        n, used = n + 1, cw
                    else:
                        used += cw
                total += n
            assert max(1, total) * s * b.get("line_height", 1.3) <= r["h"] + 1.0, b["text"]


def _spec():
    return DS(
        kind="architecture",
        nodes=(
            DN(id="web", label="Web 前端入口"),
            DN(id="gw", label="统一网关", group="g", level=1),
            DN(id="svc", label="订单核心服务", group="g", level=2),
        ),
        edges=(DE(source="web", target="gw"),), groups=(DG(id="g", label="接入层"),),
    )


def test_public_demo_standard_fit_and_native_gates():
    outline = DeckOutline.from_dict(json.loads(FIXTURE.read_text(encoding="utf-8")))
    for style in ("editorial", "swiss", "technical"):
        snap = outline_to_snapshot(outline, style)
        _fits(snap)
        with tempfile.TemporaryDirectory() as tmp:
            out = Path(tmp) / "deck.pptx"
            res = convert_html_to_native(snap, out, canvas="standard")
            g = res.report["gates"]
            assert g["static_ok"] and g["ooxml_ok"] and g["semantic_ok"]
            assert g["editability_ok"] and g["editability_min_font_pt"] >= 13.0
            assert res.report["canvas"]["mode"] == "standard"
            assert abs(res.report["canvas"]["width_in"] - 13.333) <= 0.01


def test_dense_elements_standard_snapshot_fits():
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
        _fits(outline_to_snapshot(outline, style))


def test_compact_diagram_labels_shrink_within_box():
    ctx = ht._build_context(
        "swiss", load_html_template("swiss"), density="standard", cover_density="standard"
    )
    style = ht._diagram_style(ctx, _spec(), compact=True)
    assert style.label_px < ctx.type_px["body"]
    layout = layout_diagram(_spec(), x=0, y=0, width=680, height=420, style=style)
    for t in layout.texts:
        assert 26 <= t.size_px <= style.label_px
        assert t.x >= -0.5 and t.y >= -0.5 and t.x + t.w <= 680.5 and t.y + t.h <= 420.5
        lh, lines = (1.22 if t.role == "diagram-node-label" else 1.2), t.text.split("\n")
        lim = max(1.0, t.w * 0.96)
        assert all(sum(_w(ch) * t.size_px for ch in ln) <= lim + 0.01 for ln in lines)
        assert len(lines) * t.size_px * lh <= t.h + 0.51
