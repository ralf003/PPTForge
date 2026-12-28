"""AESTH-011 第三片：metric-band / matrix / pull-quote 非卡片版式回归与 demo fixture。"""

from __future__ import annotations

import json
from pathlib import Path

import pytest

from pptforge.design.errors import DesignValidationError
from pptforge.design.html_native import convert_html_to_native
from pptforge.design.html_template import (
    DeckOutline,
    SlideElement,
    outline_to_snapshot,
    render_html_deck,
)
from pptforge.design.stylepacks import get_stylepack

_FIXTURE = Path(__file__).parent / "fixtures" / "aesth011_demo_outline.json"
_NEW_ROLES = (
    "metric-band-value",
    "metric-band-rule",
    "metric-band-divider",
    "metric-band-label",
    "metric-band-context",
    "matrix-header",
    "matrix-cell",
    "matrix-divider",
    "matrix-rule",
    "matrix-row-label",
    "pull-quote-text",
    "pull-quote-rule",
    "pull-quote-label",
    "pull-quote-attribution",
)
_EXISTING_ROLES = (
    "diagram-node",
    "diagram-edge",
    "diagram-arrow",
    "statement-split-text",
    "timeline-step",
)


def _outline() -> DeckOutline:
    return DeckOutline.from_dict(json.loads(_FIXTURE.read_text(encoding="utf-8")))


def test_layouts3_fixture_and_validation() -> None:
    outline = _outline()
    assert DeckOutline.from_dict(outline.to_dict()) == outline
    kinds = {element.kind for slide in outline.slides for element in slide.elements}
    assert {"diagram", "text", "kv", "timeline", "metric-band", "matrix", "pull-quote"} <= kinds
    for style in ("editorial", "swiss", "technical"):
        layouts = get_stylepack(style).layouts
        assert {"metric-band", "matrix", "pull-quote"} <= set(layouts)
    with pytest.raises(DesignValidationError):
        SlideElement(kind="metric-band")
    with pytest.raises(DesignValidationError):
        SlideElement(kind="matrix", headers=("A",), rows=(("x",),))
    with pytest.raises(DesignValidationError):
        SlideElement(kind="pull-quote")


def test_layouts3_render_snapshot_native_all_styles(tmp_path) -> None:
    outline = _outline()
    for style in ("editorial", "swiss", "technical"):
        html = render_html_deck(outline, style).html
        assert html == render_html_deck(outline, style).html
        for role in _NEW_ROLES + _EXISTING_ROLES:
            assert f'data-pptf-role="{role}"' in html, (style, role)
        assert "<svg" not in html.lower() and "<img" not in html.lower()
        assert 'data-pptf-role="card-panel"' not in html
        snap = outline_to_snapshot(outline, style)
        for page in snap["pages"][4:]:
            assert page["lines"]
            filled = [shape for shape in page["shapes"] if shape.get("fill")]
            assert len(filled) == 1
            assert all(shape.get("radius_px", 0.0) == 0.0 for shape in page["shapes"])
        matrix_page = snap["pages"][5]
        matrix_text = " ".join(block["text"] for block in matrix_page["text_blocks"])
        for text in ("维度", "方案 A", "定位", "原生桥接"):
            assert text in matrix_text
        quote_page = snap["pages"][6]
        quote_text = " ".join(block["text"] for block in quote_page["text_blocks"])
        assert "版式不是装饰" in quote_text and "设计系统团队" in quote_text
        result = convert_html_to_native(snap, tmp_path / style, canvas="wide")
        gates = result.report["gates"]
        assert gates["static_ok"] and gates["ooxml_ok"] and gates["semantic_ok"]
        assert gates["editability_ok"] and gates["editability_native_object_ratio"] == 1.0
