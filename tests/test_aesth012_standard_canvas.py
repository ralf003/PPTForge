from __future__ import annotations

import json
import tempfile
from pathlib import Path

import pptforge.design.html_template as ht
from pptforge.design.diagram import DiagramEdge, DiagramGroup, DiagramNode, DiagramSpec
from pptforge.design.html_native import convert_html_to_native
from pptforge.design.html_template import DeckOutline, LabelValue, SlideElement, SlideSpec

FIXTURE = Path(__file__).parent / "fixtures" / "aesth011_demo_outline.json"
BODY_ROLES = {
    "diagram-node-label", "statement-split-text", "statement-split-value",
    "timeline-body", "metric-band-label", "metric-band-context", "matrix-header",
    "matrix-row-label", "matrix-cell", "pull-quote-text", "pull-quote-attribution",
    "bullet", "point", "step",
}


def _check_standard_typography(outline: DeckOutline) -> None:
    for style in ("editorial", "swiss", "technical"):
        layouts = ht._build_layouts(
            outline, style, density="standard", cover_density="standard"
        )[1]
        roles: dict[str, list[int]] = {}
        for canvas in layouts:
            for item in canvas.texts:
                roles.setdefault(item.role, []).append(item.size_px)
                assert item.size_px >= 26, (style, item.role, item.size_px)
        for role in BODY_ROLES & roles.keys():
            assert min(roles[role]) >= 36, (style, role, min(roles[role]))
        assert not any(
            item.role == "diagram-fallback" for canvas in layouts for item in canvas.texts
        )


def test_public_demo_standard_typography() -> None:
    outline = DeckOutline.from_dict(json.loads(FIXTURE.read_text(encoding="utf-8")))
    _check_standard_typography(outline)


def test_dense_elements_standard_typography() -> None:
    long_text = "标准画布正文字号下限与密集排版边界验证"
    pairs = tuple(
        LabelValue(label=f"标签{i}", value="100%", note="备注") for i in range(4)
    )
    outline = DeckOutline(title="T", slides=(
        SlideSpec(role="content", title="图", elements=(SlideElement(
            kind="diagram",
            diagram=DiagramSpec(
                kind="architecture",
                nodes=(
                    DiagramNode(id="web", label="Web 前端入口"),
                    DiagramNode(id="gw", label="统一网关", group="g", level=1),
                    DiagramNode(id="svc", label="订单核心服务", group="g", level=2),
                ),
                edges=(DiagramEdge(source="web", target="gw"),),
                groups=(DiagramGroup(id="g", label="接入层"),),
            ),
        ),)),
        SlideSpec(role="content", title="账", elements=(
            SlideElement(kind="text", text=long_text),
            SlideElement(kind="kv", pairs=pairs),
        )),
        SlideSpec(role="timeline", title="线", elements=(SlideElement(
            kind="timeline",
            pairs=tuple(
                LabelValue(label=f"Q{i}", value=long_text, note="备注") for i in range(6)
            ),
        ),)),
        SlideSpec(role="data", title="数", elements=(SlideElement(
            kind="metric-band", text=long_text, pairs=pairs
        ),)),
        SlideSpec(role="comparison", title="阵", elements=(SlideElement(
            kind="matrix", text=long_text, headers=("维度", "A", "B"),
            rows=tuple((f"行{i}", "正文十八磅", "正文二十七磅") for i in range(4)),
        ),)),
        SlideSpec(role="quote", title="引", elements=(SlideElement(
            kind="pull-quote", text=long_text + "：可读可编辑。", caption="— 团队评审记录"
        ),)),
        SlideSpec(role="content", title="点", elements=(SlideElement(
            kind="bullets", items=tuple(long_text for _ in range(8))
        ),)),
    ))
    _check_standard_typography(outline)


def test_standard_native_gates_and_dimensions() -> None:
    outline = DeckOutline.from_dict(json.loads(FIXTURE.read_text(encoding="utf-8")))
    for style in ("editorial", "swiss", "technical"):
        with tempfile.TemporaryDirectory() as tmp:
            out = Path(tmp) / "deck.pptx"
            result = convert_html_to_native(
                ht.outline_to_snapshot(outline, style), out, canvas="standard"
            )
            gates = result.report["gates"]
            assert gates["static_ok"] and gates["ooxml_ok"] and gates["semantic_ok"]
            assert gates["editability_ok"]
            assert gates["editability_min_font_pt"] >= 13.0
            assert result.report["canvas"]["mode"] == "standard"
            assert abs(result.report["canvas"]["width_in"] - 13.333) <= 0.01
            assert out.exists()
