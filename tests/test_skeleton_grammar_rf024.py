"""RF-024 视觉语法扩展回归：flow / matrix 骨架结构、契约与真实渲染视觉门。"""

from __future__ import annotations

import shutil
from pathlib import Path

import pytest
from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE

from pptforge.engine.preview import preview_pptx
from pptforge.engine.renderer import Renderer, render_deck
from pptforge.engine.skeletons import (
    SKELETON_CAPACITY,
    SKELETON_MIN_ITEMS,
    render_skeleton,
)
from pptforge.gates.checks import run_gates
from pptforge.gates.visual import run_visual_gates
from pptforge.models import Deck, Item, Page
from pptforge.theme import Theme

HAS_RENDER_TOOLS = (
    shutil.which("soffice") is not None and shutil.which("pdftoppm") is not None
)


def _auto_shape(shape):
    try:
        return shape.auto_shape_type
    except (AttributeError, ValueError):
        return None


def _flow_page(
    count: int,
    *,
    claim: str | None = "流程结论：把每一步判定固化为可执行门禁。",
    subtitle: str | None = None,
) -> Page:
    return Page(
        role="content",
        skeleton="flow",
        title=f"流程骨架：{count} 步交付路径",
        subtitle=subtitle,
        items=[
            Item(name=f"步骤{i + 1}", desc=f"第 {i + 1} 步的关键动作与产出说明")
            for i in range(count)
        ],
        claim=claim,
        note="流程步骤口径与来源留档。",
    )


def _matrix_page(
    count: int,
    *,
    claim: str | None = "矩阵结论：四类风险必须在交付前被硬门拦截。",
) -> Page:
    return Page(
        role="content",
        skeleton="matrix",
        title=f"矩阵骨架：{count} 条要点对照",
        items=[
            Item(name=f"要点{i + 1}", desc=f"第 {i + 1} 条要点的判断依据与说明")
            for i in range(count)
        ],
        claim=claim,
        note="矩阵要点口径与来源留档。",
    )


def test_flow_matrix_capacity_contract() -> None:
    assert SKELETON_CAPACITY["flow"] == 5
    assert SKELETON_CAPACITY["matrix"] == 6
    assert SKELETON_MIN_ITEMS["flow"] == 3
    assert SKELETON_MIN_ITEMS["matrix"] == 4


def test_render_skeleton_rejects_insufficient_items_directly() -> None:
    flow = Page(
        role="content",
        skeleton="flow",
        title="流程不足",
        items=[Item(name="一"), Item(name="二")],
        note="备注",
    )
    with pytest.raises(ValueError, match="条目不足"):
        render_skeleton(Renderer(), flow)

    matrix = Page(
        role="content",
        skeleton="matrix",
        title="矩阵不足",
        items=[Item(name="一"), Item(name="二"), Item(name="三")],
        note="备注",
    )
    with pytest.raises(ValueError, match="条目不足"):
        render_skeleton(Renderer(), matrix)


def test_flow_structure_arrows_numbers_and_claim_band(tmp_path: Path) -> None:
    page = _flow_page(4)
    out = render_deck(Deck(title="t", pages=[page]), tmp_path / "flow.pptx")
    prs = Presentation(str(out))
    slide = prs.slides[0]
    shapes = list(slide.shapes)
    cards = [s for s in shapes if _auto_shape(s) == MSO_SHAPE.ROUNDED_RECTANGLE]
    arrows = [s for s in shapes if _auto_shape(s) == MSO_SHAPE.RIGHT_ARROW]
    badges = [s for s in shapes if _auto_shape(s) == MSO_SHAPE.OVAL]
    assert len(cards) == 4
    assert len(arrows) == 3
    assert len(badges) == 4
    texts = [s.text_frame.text for s in shapes if s.has_text_frame]
    for i in range(4):
        assert f"步骤{i + 1}" in texts
    assert any("流程结论" in text for text in texts)
    bands = [
        s
        for s in shapes
        if s.width > prs.slide_width * 0.95 and s.height > 914400
    ]
    assert bands, "flow 未渲染整幅结论带"
    assert slide.notes_slide.notes_text_frame.text == page.note


@pytest.mark.parametrize("count", [4, 5, 6])
def test_matrix_structure_cards_numbers_and_claim_band(count: int, tmp_path: Path) -> None:
    page = _matrix_page(count)
    out = render_deck(Deck(title="t", pages=[page]), tmp_path / f"matrix_{count}.pptx")
    prs = Presentation(str(out))
    slide = prs.slides[0]
    shapes = list(slide.shapes)
    cards = [s for s in shapes if _auto_shape(s) == MSO_SHAPE.ROUNDED_RECTANGLE]
    badges = [s for s in shapes if _auto_shape(s) == MSO_SHAPE.OVAL]
    arrows = [s for s in shapes if _auto_shape(s) == MSO_SHAPE.RIGHT_ARROW]
    assert len(cards) == count
    assert len(badges) == count
    assert arrows == []
    if count == 5:
        widths = sorted(card.width for card in cards)
        assert widths[-1] > widths[0] * 1.8, "5 条矩阵末行应为通栏卡片"
    else:
        assert len({card.width for card in cards}) == 1
    texts = [s.text_frame.text for s in shapes if s.has_text_frame]
    for i in range(count):
        assert f"要点{i + 1}" in texts
    assert any("矩阵结论" in text for text in texts)
    bands = [
        s
        for s in shapes
        if s.width > prs.slide_width * 0.95 and s.height > 914400
    ]
    assert bands, "matrix 未渲染整幅结论带"
    assert slide.notes_slide.notes_text_frame.text == page.note


def _geometry_signature(prs: Presentation) -> list[tuple[object, ...]]:
    return [
        (
            _auto_shape(shape),
            shape.left,
            shape.top,
            shape.width,
            shape.height,
            shape.text_frame.text if shape.has_text_frame else "",
        )
        for shape in prs.slides[0].shapes
    ]


@pytest.mark.parametrize(
    "page",
    [_flow_page(5), _matrix_page(6), _matrix_page(5, claim=None)],
)
def test_flow_matrix_geometry_is_deterministic(page: Page, tmp_path: Path) -> None:
    first = Presentation(
        str(render_deck(Deck(title="t", pages=[page]), tmp_path / "first.pptx"))
    )
    second = Presentation(
        str(render_deck(Deck(title="t", pages=[page]), tmp_path / "second.pptx"))
    )
    assert _geometry_signature(first) == _geometry_signature(second)


@pytest.mark.parametrize(
    "page",
    [
        _flow_page(5, subtitle="口径句"),
        _matrix_page(6),
        _matrix_page(4, claim=None),
    ],
)
def test_flow_matrix_cross_canvas_passes_static_gates(page: Page, tmp_path: Path) -> None:
    theme = Theme(slide_width_in=10.0, slide_height_in=7.5)
    out = render_deck(Deck(title="t", pages=[page]), tmp_path / "4x3.pptx", theme)
    report = run_gates(Presentation(str(out)))
    assert report.ok, report.issues


def test_flow_matrix_yaml_spec_roundtrip(tmp_path: Path) -> None:
    spec = tmp_path / "grammar.yaml"
    spec.write_text(
        "title: 视觉语法\npages:\n"
        "  - role: content\n    skeleton: flow\n    title: 流程\n"
        "    claim: 流程结论\n    note: 备注\n    items:\n"
        "      - name: 摄取\n        desc: 解析素材\n"
        "      - name: 规划\n        desc: 冻结大纲\n"
        "      - name: 出片\n        desc: 门禁验收\n"
        "  - role: content\n    skeleton: matrix\n    title: 矩阵\n"
        "    claim: 矩阵结论\n    note: 备注\n    items:\n"
        "      - name: 风险一\n        desc: 说明一\n"
        "      - name: 风险二\n        desc: 说明二\n"
        "      - name: 风险三\n        desc: 说明三\n"
        "      - name: 风险四\n        desc: 说明四\n",
        encoding="utf-8",
    )
    deck = Deck.load(spec)
    assert deck.validate() == []
    out = render_deck(deck, tmp_path / "grammar.pptx")
    report = run_gates(Presentation(str(out)))
    assert report.ok, report.issues


def test_flow_matrix_real_render_passes_content_visual_gates(
    tmp_path: Path, monkeypatch
) -> None:
    pages = [
        _flow_page(3),
        _flow_page(5, claim=None),
        _flow_page(4, subtitle="口径句"),
        _matrix_page(4),
        _matrix_page(5, claim=None),
        _matrix_page(6),
    ]
    deck = Deck(title="视觉语法渲染验证", pages=pages)
    out = render_deck(deck, tmp_path / "grammar_visual.pptx")
    prs = Presentation(str(out))
    gate_report = run_gates(prs)
    assert gate_report.ok, gate_report.issues
    if not HAS_RENDER_TOOLS:
        # 无 LibreOffice/poppler 的 CI 环境只验证静态门；真实渲染证据见
        # docs/design/skeleton-grammar-rf024.md。
        return
    # 隔离 LibreOffice 用户配置，避免与并行/前序渲染任务争用锁文件
    home = tmp_path / "home"
    home.mkdir()
    monkeypatch.setenv("HOME", str(home))
    monkeypatch.setenv("XDG_CONFIG_HOME", str(home / ".config"))
    pngs = preview_pptx(out, tmp_path / "preview")
    assert len(pngs) == len(pages)
    visual = run_visual_gates(pngs, roles=["content"] * len(pngs))
    assert visual.ok, visual.issues
    for page_visual in visual.pages:
        assert page_visual.ink_ratio >= 0.15
        assert page_visual.max_empty_ratio <= 0.28
