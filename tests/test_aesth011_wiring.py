"""AESTH-011 第二片：diagram 元素接线与三类非卡片版式回归。"""

from __future__ import annotations

import pytest

from pptforge.design.diagram import DiagramSpec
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


def _spec_data() -> dict[str, object]:
    return {
        "kind": "architecture",
        "nodes": [
            {"id": "web", "label": "Web 端"},
            {"id": "app", "label": "App 端"},
            {"id": "gw", "label": "网关", "group": "entry", "level": 1},
            {"id": "svc", "label": "订单服务", "group": "svc", "level": 2},
            {"id": "pay", "label": "支付服务", "group": "svc", "level": 2},
            {"id": "db", "label": "主库", "group": "data", "level": 3},
        ],
        "edges": [
            {"source": "web", "target": "gw"},
            {"source": "app", "target": "gw"},
            {"source": "gw", "target": "svc"},
            {"source": "gw", "target": "pay"},
            {"source": "svc", "target": "db"},
            {"source": "pay", "target": "db"},
        ],
        "groups": [
            {"id": "entry", "label": "接入层"},
            {"id": "svc", "label": "服务层"},
            {"id": "data", "label": "数据层"},
        ],
    }


def _outline() -> DeckOutline:
    return DeckOutline(
        title="AESTH-011 接线",
        slides=(
            SlideSpec(role="cover", title="封面"),
            SlideSpec(
                role="content",
                title="架构画布",
                action_title="从入口到数据层",
                elements=(
                    SlideElement(kind="diagram", title="系统架构", diagram=_spec_data()),
                ),
            ),
            SlideSpec(
                role="content",
                title="核心主张",
                elements=(
                    SlideElement(kind="text", text="一次接线，把语义图变成可编辑原生对象。"),
                    SlideElement(
                        kind="kv",
                        pairs=(
                            LabelValue(label="节点", value="6 个", note="可编辑"),
                            LabelValue(label="边", value="6 条", note="正交路由"),
                            LabelValue(label="分组", value="3 层", note="容器"),
                        ),
                    ),
                ),
            ),
            SlideSpec(
                role="timeline",
                title="推进路径",
                elements=(
                    SlideElement(
                        kind="timeline",
                        pairs=(
                            LabelValue(label="Q1", value="组件与布局引擎", note="diagram.py"),
                            LabelValue(label="Q2", value="模板接线", note="html_template"),
                            LabelValue(label="Q3", value="原生转换验证", note="html_native"),
                        ),
                    ),
                ),
            ),
            SlideSpec(
                role="roadmap",
                title="长流程",
                elements=(
                    SlideElement(
                        kind="timeline",
                        pairs=tuple(
                            LabelValue(label=f"S{i + 1}", value=f"阶段 {i + 1}", note="注记")
                            for i in range(6)
                        ),
                    ),
                ),
            ),
        ),
    )


def test_diagram_element_roundtrip_and_validation() -> None:
    spec = DiagramSpec.from_dict(_spec_data())
    assert DiagramSpec.from_dict(spec.to_dict()) == spec
    element = SlideElement.from_dict({"kind": "diagram", "title": "图", "diagram": _spec_data()})
    assert isinstance(element.diagram, DiagramSpec)
    assert SlideElement.from_dict(element.to_dict()).diagram == element.diagram
    with pytest.raises(DesignValidationError):
        SlideElement(kind="diagram")
    with pytest.raises(DesignValidationError):
        SlideElement(kind="diagram", diagram={"kind": "architecture", "nodes": []})
    with pytest.raises(DesignValidationError):
        SlideElement(kind="text", text="x", diagram=_spec_data())
    with pytest.raises(DesignValidationError):
        SlideElement.from_dict(
            {
                "kind": "diagram",
                "diagram": {
                    "kind": "architecture",
                    "nodes": [{"id": "a", "label": "A", "extra": 1}],
                },
            }
        )


def test_wiring_layouts_snapshot_and_native_gates(tmp_path) -> None:
    outline = _outline()
    for style in ("editorial", "swiss", "technical"):
        first = render_html_deck(outline, style).html
        for role in (
            "diagram-node",
            "diagram-group",
            "diagram-edge",
            "diagram-arrow",
            "diagram-node-label",
            "diagram-group-label",
            "statement-split-text",
            "statement-split-rule",
            "statement-split-value",
            "timeline-step",
            "timeline-time",
            "timeline-rule",
        ):
            assert f'data-pptf-role="{role}"' in first, (style, role)
        assert "<svg" not in first.lower() and "<img" not in first.lower()
        assert 'data-pptf-role="card-panel"' not in first
        snap = outline_to_snapshot(outline, style)
        diagram_page = snap["pages"][1]
        assert diagram_page["shapes"]
        lines = diagram_page["lines"]
        assert lines and any(
            abs(line["x1"] - line["x2"]) <= 0.02 or abs(line["y1"] - line["y2"]) <= 0.02
            for line in lines
        )
        assert any(
            abs(line["x1"] - line["x2"]) > 0.02 and abs(line["y1"] - line["y2"]) > 0.02
            for line in lines
        )
        diagram_text = " ".join(block["text"] for block in diagram_page["text_blocks"])
        for label in ("Web 端", "网关", "订单服务", "接入层", "服务层", "数据层"):
            assert label in diagram_text
        split_page = snap["pages"][2]
        assert len(split_page["lines"]) >= 2
        split_text = " ".join(block["text"] for block in split_page["text_blocks"])
        for text in ("一次接线，把语义图变成可编辑原生对象。", "节点", "6 个", "可编辑"):
            assert text in split_text
        timeline_page = snap["pages"][3]
        assert len(timeline_page["shapes"]) >= 3 and timeline_page["lines"]
        assert len(snap["pages"][4]["shapes"]) >= 6
        result = convert_html_to_native(snap, tmp_path / style, canvas="wide")
        gates = result.report["gates"]
        assert gates["static_ok"] and gates["ooxml_ok"] and gates["semantic_ok"]
        assert gates["editability_ok"] and gates["editability_native_object_ratio"] == 1.0
        assert result.report["pages"][1]["lines"] == len(lines)
    kv = DeckOutline(title="T", slides=(SlideSpec(role="content", title="KV", elements=(
        SlideElement(kind="text", text="主主张"),
        SlideElement(kind="kv", title="关键参数", caption="口径说明",
                     pairs=(LabelValue(label="A", value="1"),)),
    )),))
    kv_html = render_html_deck(kv, "swiss").html
    assert "关键参数" in kv_html and "口径说明" in kv_html
    assert 'data-pptf-role="statement-split-text"' not in kv_html
    chain = {"kind": "flow", "nodes": [{"id": f"n{i}", "label": f"N{i}"} for i in range(120)]}
    tight = DeckOutline(title="T", slides=(SlideSpec(role="content", title="紧凑画布", elements=(
        SlideElement(kind="diagram", title="链", text="短导语", diagram=chain),)),))
    tight_html = render_html_deck(tight, "swiss").html
    assert 'data-pptf-role="diagram-fallback"' in tight_html
    assert 'data-pptf-reason="layout-overflow"' in tight_html
    one = DeckOutline(title="T", slides=(SlideSpec(role="timeline", title="单步", elements=(
        SlideElement(kind="timeline", pairs=(LabelValue(label="Q1", value="唯一阶段"),)),)),))
    assert 'data-pptf-role="timeline-step"' in render_html_deck(one, "swiss").html
    one_lines = outline_to_snapshot(one, "swiss")["pages"][0]["lines"]
    assert all(
        abs(line["x1"] - line["x2"]) > 0.01 or abs(line["y1"] - line["y2"]) > 0.01
        for line in one_lines
    )
    for role, count in (("summary", 2), ("content", 5)):
        pairs = tuple(LabelValue(label=f"K{i}", value=str(i)) for i in range(count))
        guard = DeckOutline(title="T", slides=(SlideSpec(role=role, title="R", elements=(
            SlideElement(kind="text", text="主张"), SlideElement(kind="kv", pairs=pairs),
        )),))
        assert 'statement-split-text' not in render_html_deck(guard, "swiss").html
    flow_page = DeckOutline(title="T", slides=(SlideSpec(role="content", title="流程", elements=(
        SlideElement(kind="timeline", pairs=(LabelValue(label="A", value="1"),)),
    )),))
    assert 'data-pptf-role="timeline-step"' in render_html_deck(flow_page, "swiss").html
