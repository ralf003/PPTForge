"""AESTH-011 第三片非卡片版式回归。"""

from __future__ import annotations

import json
from pathlib import Path

import pytest

from pptforge.design.errors import DesignValidationError
from pptforge.design.html_native import convert_html_to_native
from pptforge.design.html_template import (
    DeckOutline,
    LabelValue,
    SlideElement,
    SlideSpec,
    outline_to_snapshot,
    render_html_deck,
)
from pptforge.design.stylepacks import get_stylepack
from pptforge.design.tokens import contrast_ratio

_FIXTURE = Path(__file__).parent / "fixtures" / "aesth011_demo_outline.json"
_NEW_ROLES = (
    "metric-band-value", "metric-band-rule", "matrix-header", "matrix-cell",
    "matrix-divider", "matrix-row-label", "pull-quote-text", "pull-quote-attribution",
)
_EXISTING_ROLES = (
    "diagram-node", "diagram-edge", "diagram-arrow", "statement-split-text", "timeline-step",
)


def _outline() -> DeckOutline:
    return DeckOutline.from_dict(json.loads(_FIXTURE.read_text(encoding="utf-8")))


def _inside(page) -> None:
    for item in [*page["shapes"], *page["text_blocks"]]:
        r = item["rect"]
        assert r["x"] >= 0 and r["y"] >= 0 and r["w"] > 0 and r["h"] > 0
        assert r["x"] + r["w"] <= 1920.5 and r["y"] + r["h"] <= 1080.5


def test_layouts3_fixture_and_validation() -> None:
    outline = _outline()
    kinds = {e.kind for s in outline.slides for e in s.elements}
    assert {"diagram", "text", "kv", "timeline", "metric-band", "matrix", "pull-quote"} <= kinds
    for style in ("editorial", "swiss", "technical"):
        layouts = get_stylepack(style).layouts
        assert {"metric-band", "matrix", "pull-quote"} <= set(layouts)
        colors = {k: {s["slot"]: s["color_token"] for s in layouts[k]["slots"]}
                  for k in ("metric-band", "matrix", "pull-quote")}
        assert colors["metric-band"]["value"] == colors["metric-band"]["label"] == "on_accent"
        assert colors["matrix"]["dimension"] == colors["pull-quote"]["attribution"] == "ink"
    for kwargs in (
        {"kind": "metric-band"},
        {"kind": "pull-quote"},
        {"kind": "pull-quote", "text": "引语"},
    ):
        with pytest.raises(DesignValidationError):
            SlideElement(**kwargs)


def test_layouts3_render_snapshot_native_all_styles(tmp_path) -> None:
    outline = _outline()
    for style in ("editorial", "swiss", "technical"):
        html = render_html_deck(outline, style).html
        for role in _NEW_ROLES + _EXISTING_ROLES:
            assert f'data-pptf-role="{role}"' in html, (style, role)
        assert "<svg" not in html.lower() and "<img" not in html.lower()
        assert 'data-pptf-role="card-panel"' not in html
        snap = outline_to_snapshot(outline, style)
        for page in snap["pages"]:
            _inside(page)
        diagram_page = snap["pages"][1]
        assert diagram_page["lines"]
        assert len({s.get("fill") for s in diagram_page["shapes"] if s.get("fill")}) >= 2
        gfill = next(s["fill"] for s in diagram_page["shapes"] if s.get("dashed"))
        gcolor = next(b["color"] for b in diagram_page["text_blocks"] if b["text"] == "接入层")
        assert contrast_ratio(gcolor, gfill) >= 4.5
        assert 'data-pptf-role="statement-split-ledger"' in html
        assert 'data-pptf-role="timeline-band"' in html
        for page in snap["pages"][1:]:
            assert page["lines"]
            assert all(s.get("radius_px", 0.0) == 0.0 for s in page["shapes"])
        for page in snap["pages"][4:]:
            assert len([s for s in page["shapes"] if s.get("fill")]) == 1
        matrix_text = " ".join(b["text"] for b in snap["pages"][5]["text_blocks"])
        assert "维度" in matrix_text and "原生桥接" in matrix_text
        quote_page = snap["pages"][6]
        quote_text = " ".join(b["text"] for b in quote_page["text_blocks"])
        assert "版式不是装饰" in quote_text and "设计系统团队" in quote_text
        assert sum("设计系统团队" in b["text"] for b in quote_page["text_blocks"]) == 1
        assert html.count('data-pptf-role="pull-quote-attribution"') == 1
        rail = next(s["rect"] for s in quote_page["shapes"] if s.get("fill"))
        attr = next(b["rect"] for b in quote_page["text_blocks"] if "设计系统团队" in b["text"])
        assert attr["x"] >= rail["x"] - 0.5 and attr["x"] + attr["w"] <= rail["x"] + rail["w"] + 0.5
        assert attr["y"] + attr["h"] <= rail["y"] + rail["h"] + 0.5
        result = convert_html_to_native(snap, tmp_path / style, canvas="wide")
        gates = result.report["gates"]
        assert gates["static_ok"] and gates["ooxml_ok"] and gates["semantic_ok"]
        assert gates["editability_ok"] and gates["editability_native_object_ratio"] == 1.0
    dense = DeckOutline(title="T", slides=(SlideSpec(
        role="timeline", title="密集密集", elements=(
            SlideElement(kind="timeline", pairs=tuple(
                LabelValue(label=f"P{i + 1}", value="较长阶段说明" * 2, note="注记" * 4)
                for i in range(4))),
            SlideElement(kind="callout", title="结论", text="保持几何不溢出"),
        )),))
    dp = outline_to_snapshot(dense, "swiss")["pages"][0]
    bottom = max(s["rect"]["y"] for s in dp["shapes"] if s.get("fill"))
    notes = [b["rect"] for b in dp["text_blocks"] if "注记" in b["text"]]
    assert notes and all(r["y"] + r["h"] <= bottom + 0.5 for r in notes)
    def probe(n):
        o = DeckOutline(title="T", slides=(SlideSpec(role="content", title="W", elements=(
            SlideElement(kind="text", text="说明文字"),
            SlideElement(kind="metric-band", pairs=tuple(
                LabelValue(label=f"L{i}", value=str(i)) for i in range(n))),
        )),))
        page = outline_to_snapshot(o, "swiss")["pages"][0]
        return next(b["rect"] for b in page["text_blocks"] if b["text"] == "说明文字"), page
    r2, p2 = probe(2)
    r5, p5 = probe(5)
    assert r2 == r5
    _inside(p5)
    mb = DeckOutline(title="T", slides=(SlideSpec(role="content", title="六指标", elements=(
        SlideElement(kind="metric-band", pairs=tuple(
            LabelValue(label=f"L{i}", value=str(i), note="n") for i in range(6))),
    )),))
    mp = outline_to_snapshot(mb, "swiss")["pages"][0]
    _inside(mp)
    panel = next(s["rect"] for s in mp["shapes"] if s.get("fill"))
    for b in mp["text_blocks"]:
        if b["text"] in {f"L{i}" for i in range(6)} | {str(i) for i in range(6)} | {"n"}:
            r = b["rect"]
            assert r["x"] >= panel["x"] - 0.5 and r["x"] + r["w"] <= panel["x"] + panel["w"] + 0.5
            assert r["y"] >= panel["y"] - 0.5 and r["y"] + r["h"] <= panel["y"] + panel["h"] + 0.5
    tight = DeckOutline(title="T", slides=(
        SlideSpec(role="content", title="紧", elements=(
            SlideElement(kind="metric-band", pairs=(LabelValue(label="L", value="1", note="n"),)),
            *(SlideElement(kind="text", text="行") for _ in range(16)),
        )),
        SlideSpec(role="comparison", title="宽矩阵", elements=(
            SlideElement(kind="matrix", headers=("维", *(f"C{i}" for i in range(6))),
                         rows=(("R", *(f"v{i}" for i in range(6))),)),
        )),
    ))
    for page in outline_to_snapshot(tight, "swiss")["pages"]:
        _inside(page)
