"""AESTH-011 第三片非卡片版式回归。"""

from __future__ import annotations

import json
from dataclasses import replace
from pathlib import Path

import pptforge.design.html_template as ht
from pptforge.design.html_native import convert_html_to_native
from pptforge.design.html_template import (
    DeckOutline,
    LabelValue,
    SlideElement,
    SlideSpec,
    outline_to_snapshot,
    render_html_deck,
)
from pptforge.design.html_templates import load_html_template
from pptforge.design.stylepacks import get_stylepack
from pptforge.design.tokens import contrast_ratio

_FIXTURE = Path(__file__).parent / "fixtures" / "aesth011_demo_outline.json"


def _outline() -> DeckOutline:
    return DeckOutline.from_dict(json.loads(_FIXTURE.read_text(encoding="utf-8")))


def _slide(role, title, *elements):
    return SlideSpec(role=role, title=title, elements=elements)


def _inside(page) -> None:
    for item in [*page["shapes"], *page["text_blocks"]]:
        r = item["rect"]
        assert r["x"] >= 0 and r["y"] >= 0 and r["w"] > 0 and r["h"] > 0
        assert r["x"] + r["w"] <= 1920.5 and r["y"] + r["h"] <= 1080.5


def _cols(layouts, key):
    return {s["slot"]: s["color_token"] for s in layouts[key]["slots"]}


def _snap(outline, style="swiss"):
    return outline_to_snapshot(outline, style)


def test_layouts3_fixture_and_tokens() -> None:
    kv = {"editorial": "accent", "swiss": "muted", "technical": "accent_alt"}
    for style in ("editorial", "swiss", "technical"):
        ly = get_stylepack(style).layouts
        assert _cols(ly, "diagram") == {"group": "on_accent", "node": "ink"}
        assert _cols(ly, "timeline") == {"time": "ink", "step": "ink"}
        assert _cols(ly, "statement-split") == {"label": "ink", "note": "ink"}
        assert _cols(ly, "kv") == {"label": kv[style], "value": "ink"}


def test_layouts3_render_snapshot_native_all_styles(tmp_path, monkeypatch) -> None:
    outline = _outline()
    for style in ("editorial", "swiss", "technical"):
        html = render_html_deck(outline, style).html
        for role in ("diagram-node", "diagram-arrow", "statement-split-text", "timeline-step",
                     "metric-band-value", "matrix-cell", "pull-quote-attribution"):
            assert f'data-pptf-role="{role}"' in html, (style, role)
        assert "<svg" not in html.lower() and "<img" not in html.lower()
        snap = _snap(outline, style)
        for page in snap["pages"]:
            _inside(page)
        dpage = snap["pages"][1]
        assert len({s.get("fill") for s in dpage["shapes"] if s.get("fill")}) >= 2
        gfill = next(s["fill"] for s in dpage["shapes"] if s.get("dashed"))
        gcolor = next(b["color"] for b in dpage["text_blocks"] if b["text"] == "接入层")
        assert contrast_ratio(gcolor, gfill) >= 4.5
        assert sum("设计系统团队" in b["text"] for b in snap["pages"][6]["text_blocks"]) == 1
        gates = convert_html_to_native(snap, tmp_path / style, canvas="wide").report["gates"]
        assert gates["static_ok"] and gates["ooxml_ok"] and gates["semantic_ok"]
        assert gates["editability_ok"] and gates["editability_native_object_ratio"] == 1.0
    def probe(n):
        page = _snap(DeckOutline(title="T", slides=(_slide(
            "content", "W", SlideElement(kind="text", text="说明文字"),
            SlideElement(kind="metric-band", pairs=tuple(
                LabelValue(label=f"L{i}", value=str(i)) for i in range(n))),
        ),)))["pages"][0]
        return next(b["rect"] for b in page["text_blocks"] if b["text"] == "说明文字"), page
    assert probe(2)[0] == probe(5)[0]
    mb = DeckOutline(title="T", slides=(_slide(
        "content", "六指标", SlideElement(kind="metric-band", pairs=tuple(
            LabelValue(label=f"L{i}", value=str(i), note="n") for i in range(6))),
    ),))
    mp = _snap(mb)["pages"][0]
    _inside(mp)
    panel = next(s["rect"] for s in mp["shapes"] if s.get("fill"))
    for b in mp["text_blocks"]:
        if b["text"] in {f"L{i}" for i in range(6)} | {"n"}:
            r = b["rect"]
            assert panel["x"] <= r["x"] and r["x"] + r["w"] <= panel["x"] + panel["w"] + 0.5
            assert panel["y"] <= r["y"] and r["y"] + r["h"] <= panel["y"] + panel["h"] + 0.5
    long_head = "维度与口径说明及对比项目清单与验收标准汇总说明"
    tight = DeckOutline(title="T", slides=(
        _slide("content", "紧", SlideElement(
            kind="metric-band", pairs=(LabelValue(label="L", value="1", note="n"),)),
            *(SlideElement(kind="text", text="行") for _ in range(16))),
        _slide("comparison", "宽矩阵", SlideElement(
            kind="matrix", headers=(long_head, *(f"C{i}" for i in range(6))),
            rows=(("R", *(f"v{i}" for i in range(6))),))),
    ))
    pages = _snap(tight)["pages"]
    for page in pages:
        _inside(page)
    head = next(b for b in pages[1]["text_blocks"] if long_head in b["text"])
    assert head["font_size_px"] < 28
    ctx = ht._build_context(
        "swiss", load_html_template("swiss"), density="standard", cover_density="standard"
    )
    style = ht._STYLE_RENDERERS["swiss"](ctx, DeckOutline(title="T", slides=(
        SlideSpec(role="cover", title="C"),)))
    canvas = ht._SlideCanvas("content", "content", "")
    style.el_pull_quote(canvas, SlideElement(
        kind="pull-quote", title="很长的窄栏标题需要拟合", text="引语", caption="— 出处"),
        100.0, 100.0, 220.0, 400.0)
    label = next(t for t in canvas.texts if t.role == "pull-quote-label")
    quote = next(t for t in canvas.texts if t.role == "pull-quote-text")
    attr = next(t for t in canvas.texts if t.role == "pull-quote-attribution")
    assert label.y + label.h < quote.y
    assert label.x + label.w <= 320.5 and quote.x + quote.w <= 320.5
    assert attr.y + attr.h <= 500.5 and attr.x + attr.w <= 320.5
    orig = ht.layout_diagram
    def rev(spec, **kw):
        lay = orig(spec, **kw)
        return replace(lay, boxes=tuple(reversed(lay.boxes)))
    monkeypatch.setattr(ht, "layout_diagram", rev)
    zout = DeckOutline(title="T", slides=(_slide("content", "Z", SlideElement(
        kind="diagram", diagram={"kind": "flow", "nodes": [
            {"id": "a", "label": "A", "group": "g"}, {"id": "b", "label": "B", "group": "g"}],
            "groups": [{"id": "g", "label": "G"}]})),))
    shapes = _snap(zout)["pages"][0]["shapes"]
    pal = get_stylepack("swiss").tokens.palette
    assert shapes[0]["fill"] == "#" + pal["accent"]
    assert shapes[-1]["fill"] == "#" + pal["rule"]
