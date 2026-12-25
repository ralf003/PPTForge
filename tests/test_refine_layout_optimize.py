"""RF-023 regression: mixed/card/multi-column optimize with preserve-layout."""

from __future__ import annotations

import hashlib
import json
from pathlib import Path

import pytest
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.oxml import parse_xml
from pptx.oxml.ns import qn
from pptx.util import Inches, Pt

from pptforge import cli
from pptforge.engine.shapes import strip_theme_style
from pptforge.gates.checks import run_gates
from pptforge.gates.ooxml import validate_pptx_package
from pptforge.refine import cli as refine_cli
from pptforge.refine.extract import extract_deck
from pptforge.refine.ir import SourceElement, TextParagraph, TextRun
from pptforge.refine.optimize import (
    LAYOUT_OPTIMIZE_MODE,
    LAYOUT_OPTIMIZE_SKELETON,
    LayoutPlacement,
)
from pptforge.refine.plan import plan_deck, plan_from_dict
from pptforge.refine.transform import (
    _place_element,
    _render_layout_optimized_page,
    transform_deck,
)


def _sha(path: Path) -> str:
    return hashlib.sha256(path.read_bytes()).hexdigest()


def _set_para(
    para,
    runs: list[tuple[str, str, float, str | None, bool]],
    *,
    alignment: PP_ALIGN | None = None,
    space_after: float | None = None,
    line_spacing: float | None = None,
) -> None:
    if alignment is not None:
        para.alignment = alignment
    if space_after is not None:
        para.space_after = Pt(space_after)
    if line_spacing is not None:
        para.line_spacing = line_spacing
    for text, font, size, color, bold in runs:
        run = para.add_run()
        run.text = text
        run.font.name = font
        run.font.size = Pt(size)
        run.font.bold = bold
        if color:
            run.font.color.rgb = RGBColor.from_string(color)


def _shape_card(
    slide,
    name: str,
    left: float,
    top: float,
    width: float,
    height: float,
    *,
    shape_type=MSO_SHAPE.ROUNDED_RECTANGLE,
    fill: str | None,
    line: str | None,
    paragraphs: list[list[tuple[str, str, float, str | None, bool]]] | None = None,
    alignment: PP_ALIGN = PP_ALIGN.LEFT,
    anchor: MSO_ANCHOR | None = None,
    margins: tuple[float, float, float, float] | None = None,
    space_after: float | None = None,
    line_spacing: float | None = None,
):
    shape = slide.shapes.add_shape(
        shape_type, Inches(left), Inches(top), Inches(width), Inches(height)
    )
    shape.name = name
    if fill is not None:
        shape.fill.solid()
        shape.fill.fore_color.rgb = RGBColor.from_string(fill)
    else:
        shape.fill.background()
    if line is not None:
        shape.line.color.rgb = RGBColor.from_string(line)
        shape.line.width = Pt(1.0)
    else:
        shape.line.fill.background()
    shape.shadow.inherit = False
    frame = shape.text_frame
    frame.word_wrap = True
    if anchor is not None:
        frame.vertical_anchor = anchor
    if margins is not None:
        left_m, right_m, top_m, bottom_m = margins
        frame.margin_left = Inches(left_m)
        frame.margin_right = Inches(right_m)
        frame.margin_top = Inches(top_m)
        frame.margin_bottom = Inches(bottom_m)
    for idx, runs in enumerate(paragraphs or []):
        para = frame.paragraphs[0] if idx == 0 else frame.add_paragraph()
        _set_para(
            para,
            runs,
            alignment=alignment,
            space_after=space_after,
            line_spacing=line_spacing,
        )
    return shape


def _textbox(
    slide,
    name: str,
    left: float,
    top: float,
    width: float,
    height: float,
    text: str,
    *,
    font: str = "微软雅黑",
    size: float = 9.5,
    color: str = "5C6B7A",
    bold: bool = False,
    alignment: PP_ALIGN | None = None,
    anchor: MSO_ANCHOR | None = None,
):
    box = slide.shapes.add_textbox(
        Inches(left), Inches(top), Inches(width), Inches(height)
    )
    box.name = name
    frame = box.text_frame
    frame.word_wrap = True
    if anchor is not None:
        frame.vertical_anchor = anchor
    para = frame.paragraphs[0]
    _set_para(para, [(text, font, size, color, bold)], alignment=alignment)
    return box


def _cards_source(tmp_path: Path) -> Path:
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)

    cover = prs.slides.add_slide(prs.slide_layouts[6])
    _shape_card(
        cover,
        "封面底色",
        0.0,
        0.0,
        13.333,
        7.5,
        shape_type=MSO_SHAPE.RECTANGLE,
        fill="10243E",
        line=None,
    )
    _textbox(
        cover,
        "封面标题",
        0.9,
        2.4,
        11.0,
        1.2,
        "架构总览演示",
        font="Microsoft YaHei",
        size=32,
        color="FFFFFF",
        bold=True,
    )
    _textbox(
        cover,
        "封面副标题",
        0.9,
        3.8,
        11.0,
        0.6,
        "合成测试样例 · 无真实内容",
        font="Microsoft YaHei",
        size=16,
        color="22D3EE",
    )
    cover.notes_slide.notes_text_frame.text = "封面备注"

    content = prs.slides.add_slide(prs.slide_layouts[6])
    _shape_card(
        content,
        "顶部色条",
        0.0,
        0.0,
        13.333,
        0.09,
        shape_type=MSO_SHAPE.RECTANGLE,
        fill="0B5CA8",
        line=None,
    )
    _textbox(
        content,
        "眉题",
        0.62,
        0.3,
        6.0,
        0.26,
        "概览",
        size=10.5,
        color="2E86D0",
        bold=True,
        alignment=PP_ALIGN.LEFT,
    )
    _textbox(
        content,
        "页标题",
        0.62,
        0.56,
        11.49,
        0.62,
        "卡片布局优化示例",
        size=25,
        color="1B2B3A",
        bold=True,
        alignment=PP_ALIGN.LEFT,
    )
    _textbox(
        content,
        "页脚",
        0.62,
        7.1,
        8.0,
        0.26,
        "页脚说明：9pt 标签",
        size=9,
        color="8C99A6",
        alignment=PP_ALIGN.LEFT,
    )
    _shape_card(
        content,
        "外框卡片",
        0.62,
        1.5,
        6.0,
        2.6,
        fill="EFF4FA",
        line="AE3535",
        paragraphs=[[("容器标题：说明文字", "微软雅黑", 11, "AE3535", True)]],
        alignment=PP_ALIGN.LEFT,
        anchor=MSO_ANCHOR.TOP,
        margins=(0.16, 0.1, 0.1, 0.04),
        space_after=3,
        line_spacing=1.25,
    )
    for idx, x in enumerate((0.8, 2.55, 4.3), start=1):
        _shape_card(
            content,
            f"内卡片{idx}",
            x,
            2.55,
            1.55,
            0.75,
            fill="FFFFFF",
            line="D2DDE8",
            paragraphs=[[(f"标签{idx}", "微软雅黑", 10, "1B2B3A", False)]],
            alignment=PP_ALIGN.CENTER,
            anchor=MSO_ANCHOR.MIDDLE,
            margins=(0.08, 0.08, 0.04, 0.04),
        )
    code_lines = [
        "line 1: config value 12.5%",
        "line 2: keep numbers 42",
        "line 3: quote stays unchanged",
        "line 4: second block entry",
        "line 5: third block entry",
        "line 6: fourth block entry",
        "line 7: final line intact",
    ]
    _shape_card(
        content,
        "代码卡片",
        6.95,
        1.5,
        5.76,
        2.6,
        shape_type=MSO_SHAPE.RECTANGLE,
        fill="1E2833",
        line=None,
        paragraphs=[
            [(line, "Consolas", 9, "E6EDF3", False)] for line in code_lines
        ],
        alignment=PP_ALIGN.LEFT,
        anchor=MSO_ANCHOR.TOP,
        margins=(0.15, 0.1, 0.1, 0.06),
        space_after=3,
        line_spacing=1.25,
    )
    card_specs = (
        ("要点卡片1", 0.62, "2C7A4E", "要点一：指标 42%", "说明文字保留 12.5% 数字与引用。"),
        ("要点卡片2", 4.7, "2E86D0", "要点二：成本下降", "说明文字保留 8% 数字与引用。"),
        ("要点卡片3", 8.78, "5C6B7A", "要点三：周期缩短", "说明文字保留 30% 数字与引用。"),
    )
    for name, x, line_color, heading, body in card_specs:
        _shape_card(
            content,
            name,
            x,
            4.4,
            3.93,
            1.15,
            fill="F7F9FC",
            line=line_color,
            paragraphs=[
                [(heading, "微软雅黑", 12, line_color, True)],
                [(body, "微软雅黑", 9.5, "5C6B7A", False)],
            ],
            alignment=PP_ALIGN.LEFT,
            anchor=MSO_ANCHOR.MIDDLE,
            margins=(0.18, 0.12, 0.06, 0.06),
            space_after=3,
            line_spacing=1.25,
        )
    _shape_card(
        content,
        "结论色带",
        0.62,
        5.8,
        12.09,
        0.62,
        fill="0B5CA8",
        line=None,
        paragraphs=[
            [("结论：数字 12.5% 与引用保持不变", "微软雅黑", 11.5, "FFFFFF", True)]
        ],
        alignment=PP_ALIGN.LEFT,
        anchor=MSO_ANCHOR.MIDDLE,
        margins=(0.2, 0.1, 0.04, 0.04),
    )
    _shape_card(
        content,
        "说明底栏",
        0.62,
        6.52,
        12.09,
        0.4,
        fill="EFF4FA",
        line=None,
        paragraphs=[
            [("保留所有原始文字，不改写内容与数字。", "微软雅黑", 10.5, "5C6B7A", False)]
        ],
        alignment=PP_ALIGN.LEFT,
        anchor=MSO_ANCHOR.MIDDLE,
        margins=(0.2, 0.1, 0.04, 0.04),
    )
    content.notes_slide.notes_text_frame.text = "卡片页备注"

    multi = prs.slides.add_slide(prs.slide_layouts[6])
    _textbox(
        multi,
        "多栏标题",
        0.62,
        0.5,
        11.5,
        0.62,
        "多栏文本页",
        size=24,
        color="1B2B3A",
        bold=True,
        alignment=PP_ALIGN.LEFT,
    )
    for idx in range(6):
        col = idx % 2
        row = idx // 2
        item = _textbox(
            multi,
            f"多栏条目{idx + 1}",
            0.62 + col * 6.13,
            1.7 + row * 1.2,
            5.7,
            0.8,
            f"条目{idx + 1}：保留数字 {idx + 1}2.5% 与引用",
            size=9.5,
            color="5C6B7A",
            alignment=PP_ALIGN.LEFT,
        )
        if idx == 0:
            pPr = item.text_frame.paragraphs[0]._p.get_or_add_pPr()
            pPr.set("marL", "200025")
            pPr.set("indent", "-200025")
            pPr.append(pPr.makeelement(qn("a:buFont"), {"typeface": "Arial"}))
            pPr.append(pPr.makeelement(qn("a:buChar"), {"char": "▪"}))
    multi.notes_slide.notes_text_frame.text = "多栏备注"

    path = tmp_path / "synthetic_ugly_cards.pptx"
    prs.save(str(path))
    return path


def _multicol_only_source(tmp_path: Path) -> Path:
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    cover = prs.slides.add_slide(prs.slide_layouts[6])
    _textbox(
        cover,
        "封面",
        1.0,
        2.0,
        8.0,
        1.0,
        "多栏测试",
        font="Microsoft YaHei",
        size=30,
        color="1B2B3A",
        bold=True,
    )
    multi = prs.slides.add_slide(prs.slide_layouts[6])
    _textbox(
        multi,
        "多栏标题",
        0.62,
        0.5,
        11.5,
        0.62,
        "多栏文本页",
        size=24,
        color="1B2B3A",
        bold=True,
        alignment=PP_ALIGN.LEFT,
    )
    for idx in range(6):
        col = idx % 2
        row = idx // 2
        _textbox(
            multi,
            f"多栏条目{idx + 1}",
            0.62 + col * 6.13,
            1.7 + row * 1.2,
            5.7,
            0.8,
            f"条目{idx + 1}：保留数字 {idx + 1}2.5% 与引用",
            size=9.5,
            color="5C6B7A",
            alignment=PP_ALIGN.LEFT,
        )
    path = tmp_path / "multicol_only.pptx"
    prs.save(str(path))
    return path


def _complex_table_source(tmp_path: Path) -> Path:
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    cover = prs.slides.add_slide(prs.slide_layouts[6])
    _textbox(
        cover,
        "封面",
        1.0,
        2.0,
        8.0,
        1.0,
        "复杂页测试",
        font="Microsoft YaHei",
        size=30,
        color="1B2B3A",
        bold=True,
    )
    content = prs.slides.add_slide(prs.slide_layouts[6])
    _textbox(
        content,
        "标题",
        0.8,
        0.5,
        8.0,
        0.6,
        "含表格页",
        font="Microsoft YaHei",
        size=24,
        color="1B2B3A",
        bold=True,
    )
    table = content.shapes.add_table(
        2, 2, Inches(0.8), Inches(2.0), Inches(5.0), Inches(1.5)
    ).table
    table.cell(0, 0).text = "指标"
    table.cell(0, 1).text = "值"
    table.cell(1, 0).text = "成功率"
    table.cell(1, 1).text = "68%"
    _textbox(
        content,
        "说明",
        6.5,
        2.2,
        5.0,
        0.8,
        "保留表格与文字",
        font="Microsoft YaHei",
        size=18,
        color="1B2B3A",
    )
    path = tmp_path / "complex_table.pptx"
    prs.save(str(path))
    return path


def _overlap_source(tmp_path: Path) -> Path:
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    cover = prs.slides.add_slide(prs.slide_layouts[6])
    _textbox(
        cover,
        "封面",
        1.0,
        2.0,
        8.0,
        1.0,
        "重叠页测试",
        font="Microsoft YaHei",
        size=30,
        color="1B2B3A",
        bold=True,
    )
    content = prs.slides.add_slide(prs.slide_layouts[6])
    _shape_card(
        content,
        "装饰卡片",
        0.5,
        1.0,
        3.0,
        1.2,
        fill="FFF7E6",
        line="0B5CA8",
    )
    _textbox(
        content,
        "重叠甲",
        4.0,
        1.0,
        3.0,
        1.0,
        "保留甲",
        font="Microsoft YaHei",
        size=24,
        color="1B2B3A",
    )
    _textbox(
        content,
        "重叠乙",
        5.0,
        1.5,
        3.0,
        1.0,
        "保留乙",
        font="Microsoft YaHei",
        size=24,
        color="1B2B3A",
    )
    path = tmp_path / "overlap.pptx"
    prs.save(str(path))
    return path


def _explicit_autoshape_source(tmp_path: Path) -> Path:
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    cover = prs.slides.add_slide(prs.slide_layouts[6])
    _textbox(
        cover,
        "封面",
        1.0,
        2.0,
        8.0,
        1.0,
        "显式形状测试",
        font="Microsoft YaHei",
        size=30,
        color="1B2B3A",
        bold=True,
    )
    content = prs.slides.add_slide(prs.slide_layouts[6])
    shape = content.shapes.add_shape(
        MSO_SHAPE.ROUNDED_RECTANGLE, Inches(1), Inches(1.5), Inches(4), Inches(1.5)
    )
    shape.name = "显式卡片"
    strip_theme_style(shape)
    shape.fill.solid()
    shape.fill.fore_color.rgb = RGBColor.from_string("EFF4FA")
    shape.line.color.rgb = RGBColor.from_string("AE3535")
    shape.line.width = Pt(1)
    shape.shadow.inherit = False
    _set_para(
        shape.text_frame.paragraphs[0],
        [("显式卡片文字 42%", "Microsoft YaHei", 24, "1B2B3A", True)],
        alignment=PP_ALIGN.CENTER,
    )
    path = tmp_path / "explicit_autoshape.pptx"
    prs.save(str(path))
    return path


def _template_source(tmp_path: Path) -> Path:
    prs = Presentation()
    prs.slide_width = Inches(10)
    prs.slide_height = Inches(7.5)
    prs.slides.add_slide(prs.slide_layouts[6])
    path = tmp_path / "template_10x75.pptx"
    prs.save(str(path))
    return path


def _all_texts(path: Path) -> list[str]:
    ir = extract_deck(path, preserve_theme_shapes=True)
    return [
        element.all_text().strip()
        for element in ir.all_elements()
        if element.all_text().strip()
    ]


def test_synthetic_fixture_opt_in_extract_preserves_cards(tmp_path: Path) -> None:
    src = _cards_source(tmp_path)
    ir = extract_deck(src, preserve_theme_shapes=True)
    assert ir.validate() == []
    elements = ir.all_elements()
    assert len(elements) == 24
    assert sum(1 for e in elements if e.theme_style_xml) == 12
    assert sum(1 for e in elements if e.unsupported_reason) == 0
    assert sum(1 for e in elements if e.degradation_note) == 0
    assert any(e.paragraphs and e.paragraphs[0].runs[0].font_name == "微软雅黑" for e in elements)
    assert any(
        e.paragraphs and e.paragraphs[0].runs[0].size_pt in (9.0, 9.5, 10.5)
        for e in elements
    )


def test_optimize_cards_and_multicolumn_preserve_layout_and_gates(tmp_path: Path) -> None:
    src = _cards_source(tmp_path)
    before = _sha(src)
    plan = plan_deck(src, strategy="optimize", preserve_theme_shapes=True)
    assert plan.preserve_theme_shapes is True
    assert plan.unsupported == []
    assert plan.fallbacks == []
    assert plan.pages[0].action == "redesign"
    assert plan.pages[0].optimized_page is not None
    assert plan.pages[0].optimized_page["skeleton"] == LAYOUT_OPTIMIZE_SKELETON
    card_page = plan.pages[1]
    multi_page = plan.pages[2]
    assert card_page.action == "redesign"
    assert card_page.optimized_page is not None
    assert card_page.optimized_page["skeleton"] == LAYOUT_OPTIMIZE_SKELETON
    assert card_page.optimized_page["mode"] == LAYOUT_OPTIMIZE_MODE
    spec = card_page.optimized_page
    entries = {entry["source_id"]: entry for entry in spec["elements"]}
    container_entry = next(
        entry for entry in entries.values() if entry["role"] == "container"
    )
    assert container_entry["detach_text"] is True
    assert container_entry["text_box"] is not None
    assert "detach_text" in container_entry["actions"]
    assert spec["stats"]["detached_text"] == 1
    assert spec["stats"]["font_normalized"] >= 10
    assert spec["stats"]["size_changed"] >= 10
    assert spec["stats"]["contrast_fixed"] >= 2
    assert spec["stats"]["spacing_normalized"] >= 8
    assert multi_page.action == "redesign"
    assert multi_page.optimized_page is not None
    assert multi_page.optimized_page["skeleton"] == LAYOUT_OPTIMIZE_SKELETON
    assert plan.pages[1].optimized_page == plan_deck(
        src, strategy="optimize", preserve_theme_shapes=True
    ).pages[1].optimized_page

    out = tmp_path / "out" / "cards_optimized.pptx"
    report = transform_deck(
        src, out, plan=plan, strategy="optimize", preserve_theme_shapes=True
    )
    assert report.coverage == {
        "total": 24,
        "preserved": 24,
        "unsupported": 0,
        "needs_user": 0,
    }
    assert report.fallbacks == []
    assert report.notes_migrated == 3
    assert validate_pptx_package(out).ok
    assert _sha(src) == before

    container_mapping = next(
        mapping
        for mapping in report.mappings
        if "容器" in mapping.note and mapping.source_page == 2
    )
    assert "拆分" in container_mapping.note
    assert "内容保留" in container_mapping.note
    font_mapping = next(
        mapping for mapping in report.mappings if "字体统一 Microsoft YaHei" in mapping.note
    )
    assert "投影级字号调整" in font_mapping.note
    contrast_mapping = next(
        mapping for mapping in report.mappings if "对比度修复" in mapping.note
    )
    assert contrast_mapping.status == "preserved"

    source_texts = _all_texts(src)
    output_texts = _all_texts(out)
    for text in source_texts:
        assert text in output_texts
    assert "指标 42%" in " ".join(output_texts)
    assert "12.5%" in " ".join(output_texts)

    rebuilt = extract_deck(out, preserve_theme_shapes=True)
    rebuilt_elements = rebuilt.all_elements()
    assert len(rebuilt_elements) == 25
    detached = next(
        element for element in rebuilt_elements if element.name == "外框卡片 文本"
    )
    assert detached.kind == "text"
    assert "容器标题" in detached.all_text()
    container_shape = next(
        element for element in rebuilt_elements if element.name == "外框卡片"
    )
    assert container_shape.kind == "autoshape"
    assert not container_shape.all_text()
    assert container_shape.theme_style_xml is not None
    assert container_shape.fill_color == "EFF4FA"
    assert container_shape.line_color == "AE3535"

    bullet_count = sum(
        1
        for element in rebuilt_elements
        for para in element.paragraphs
        if para.bullet_char == "▪"
    )
    assert bullet_count == 1
    for element in rebuilt_elements:
        for para in element.paragraphs:
            for run in para.runs:
                if run.font_name is not None:
                    assert run.font_name == "Microsoft YaHei"
                if run.size_pt is not None:
                    assert run.size_pt >= 13.0
            if para.line_spacing_pct is not None:
                assert para.line_spacing_pct == pytest.approx(100.0)

    prs = Presentation(str(out))
    for slide in prs.slides:
        for shape in slide.shapes:
            if not shape.has_text_frame:
                continue
            for para in shape.text_frame.paragraphs:
                for run in para.runs:
                    rPr = run._r.find(qn("a:rPr"))
                    assert rPr is not None
                    for tag in ("a:latin", "a:ea", "a:cs"):
                        node = rPr.find(qn(tag))
                        if node is not None:
                            assert node.get("typeface") == "Microsoft YaHei"

    gates = run_gates(prs)
    assert gates.ok, gates.issues

    multi_source = extract_deck(src, preserve_theme_shapes=True).slides[2]
    multi_rebuilt = rebuilt.slides[2]
    source_positions = {
        element.name: (
            round(float(element.left_in), 2),
            round(float(element.top_in), 2),
            round(float(element.width_in), 2),
            round(float(element.height_in), 2),
        )
        for element in multi_source.elements
    }
    rebuilt_positions = {
        element.name: (
            round(float(element.left_in), 2),
            round(float(element.top_in), 2),
            round(float(element.width_in), 2),
            round(float(element.height_in), 2),
        )
        for element in multi_rebuilt.elements
    }
    assert rebuilt_positions == source_positions
    assert rebuilt.slides[1].notes == "卡片页备注"
    assert rebuilt.slides[2].notes == "多栏备注"

    loaded = plan_from_dict(json.loads(plan.to_json()))
    report2 = transform_deck(
        src,
        tmp_path / "out" / "cards_optimized_reloaded.pptx",
        plan=loaded,
        strategy="optimize",
        preserve_theme_shapes=True,
    )
    assert report2.coverage["preserved"] == 24


def test_optimize_default_compat_boundary_and_safe_fallbacks(tmp_path: Path) -> None:
    src = _cards_source(tmp_path)
    default_plan = plan_deck(src, strategy="optimize")
    assert default_plan.preserve_theme_shapes is False
    default_multi = default_plan.pages[2]
    assert default_multi.action == "layout"
    assert any(
        "未应用 optimize 重排" in note["message"]
        and "超过 track 容量上限" in note["message"]
        for note in default_plan.fallbacks
    )
    out_default = tmp_path / "out" / "default" / "out.pptx"
    report_default = transform_deck(src, out_default, strategy="optimize")
    assert report_default.coverage["total"] == 24
    assert report_default.coverage["preserved"] == 12
    assert report_default.coverage["degraded"] == 10
    assert report_default.coverage["unsupported"] == 2

    multi_only = _multicol_only_source(tmp_path)
    assert plan_deck(multi_only, strategy="optimize").pages[1].action == "layout"
    opt_multi = plan_deck(
        multi_only, strategy="optimize", preserve_theme_shapes=True
    )
    assert opt_multi.pages[1].action == "redesign"
    assert opt_multi.pages[1].optimized_page is not None
    assert opt_multi.pages[1].optimized_page["skeleton"] == LAYOUT_OPTIMIZE_SKELETON
    out_multi = tmp_path / "out" / "multi_opt.pptx"
    report_multi = transform_deck(
        multi_only,
        out_multi,
        plan=opt_multi,
        strategy="optimize",
        preserve_theme_shapes=True,
    )
    assert report_multi.coverage["preserved"] == 8
    assert validate_pptx_package(out_multi).ok
    assert run_gates(Presentation(str(out_multi))).ok

    table_src = _complex_table_source(tmp_path)
    table_plan = plan_deck(table_src, strategy="optimize", preserve_theme_shapes=True)
    table_page = table_plan.pages[1]
    assert table_page.action == "layout"
    assert any(
        "未应用 optimize 重排" in note["message"] and "非文本对象" in note["message"]
        for note in table_plan.fallbacks
    )
    assert table_page.needs_user == []
    out_table = tmp_path / "out" / "table_preserved.pptx"
    report_table = transform_deck(
        table_src,
        out_table,
        plan=table_plan,
        strategy="optimize",
        preserve_theme_shapes=True,
    )
    assert report_table.coverage["preserved"] == 4
    assert report_table.coverage["unsupported"] == 0
    assert validate_pptx_package(out_table).ok
    assert "含表格页" in " ".join(_all_texts(out_table))
    rebuilt_table = Presentation(str(out_table))
    assert any(getattr(shape, "has_table", False) for shape in rebuilt_table.slides[1].shapes)

    overlap_src = _overlap_source(tmp_path)
    overlap_plan = plan_deck(
        overlap_src, strategy="optimize", preserve_theme_shapes=True
    )
    overlap_page = overlap_plan.pages[1]
    assert overlap_page.action == "layout"
    assert any(
        "未应用 optimize 重排" in note["message"] and "重叠" in note["message"]
        for note in overlap_plan.fallbacks
    )
    assert overlap_page.needs_user == []
    out_overlap = tmp_path / "out" / "overlap_preserved.pptx"
    report_overlap = transform_deck(
        overlap_src,
        out_overlap,
        plan=overlap_plan,
        strategy="optimize",
        preserve_theme_shapes=True,
    )
    assert report_overlap.coverage["preserved"] == 4
    text_out = " ".join(_all_texts(out_overlap))
    assert "保留甲" in text_out and "保留乙" in text_out
    assert validate_pptx_package(out_overlap).ok


def test_layout_optimize_tampered_spec_and_flag_mismatch_rejected(tmp_path: Path) -> None:
    src = _cards_source(tmp_path)
    plan = plan_deck(src, strategy="optimize", preserve_theme_shapes=True)
    payload = json.loads(plan.to_json())
    spec = payload["pages"][1]["optimized_page"]
    spec["elements"][0]["font_normalized"] = not spec["elements"][0]["font_normalized"]
    tampered = plan_from_dict(payload)
    out = tmp_path / "out" / "tampered.pptx"
    with pytest.raises(ValueError, match="优化规格与源内容不一致"):
        transform_deck(
            src,
            out,
            plan=tampered,
            strategy="optimize",
            preserve_theme_shapes=True,
        )
    assert not out.exists()

    with pytest.raises(ValueError, match="preserve_theme_shapes"):
        transform_deck(
            src,
            out,
            plan=plan,
            strategy="optimize",
            preserve_theme_shapes=False,
        )
    assert not out.exists()


def test_cli_optimize_preserve_theme_shapes_flag(tmp_path: Path, capsys) -> None:
    src = _cards_source(tmp_path)
    plan_path = tmp_path / "out" / "plan.json"
    assert (
        cli.main(
            [
                "refine",
                "plan",
                str(src),
                "--strategy",
                "optimize",
                "--preserve-theme-shapes",
                "--out",
                str(plan_path),
            ]
        )
        == 0
    )
    capsys.readouterr()
    plan = json.loads(plan_path.read_text(encoding="utf-8"))
    assert plan["preserve_theme_shapes"] is True
    assert plan["pages"][1]["action"] == "redesign"
    assert plan["pages"][1]["optimized_page"]["skeleton"] == LAYOUT_OPTIMIZE_SKELETON
    assert plan["pages"][2]["optimized_page"]["skeleton"] == LAYOUT_OPTIMIZE_SKELETON
    assert [note for note in plan["fallbacks"] if note["code"] == "OPT-001"] == []

    out_dir = tmp_path / "out" / "deliver"
    assert (
        cli.main(
            [
                "refine",
                "transform",
                str(src),
                "--strategy",
                "optimize",
                "--preserve-theme-shapes",
                "--out-dir",
                str(out_dir),
            ]
        )
        == 0
    )
    captured = capsys.readouterr()
    assert "preserved 24/24" in captured.out
    report = json.loads((out_dir / "report.json").read_text(encoding="utf-8"))
    assert report["coverage"] == {
        "total": 24,
        "preserved": 24,
        "unsupported": 0,
        "needs_user": 0,
    }
    assert any("卡片容器文本拆分" in mapping["note"] for mapping in report["mappings"])
    assert validate_pptx_package(out_dir / "optimized.pptx").ok
    content_map = json.loads(
        (out_dir / "content-map.json").read_text(encoding="utf-8")
    )
    assert any("保留布局" in mapping["note"] for mapping in content_map["mappings"])

    refine_out = tmp_path / "out" / "refine_cli_out.pptx"
    assert (
        refine_cli.main(
            [
                "transform",
                str(src),
                "--strategy",
                "optimize",
                "--preserve-theme-shapes",
                "--out",
                str(refine_out),
            ]
        )
        == 0
    )
    capsys.readouterr()
    assert validate_pptx_package(refine_out).ok
    assert run_gates(Presentation(str(refine_out))).ok


def test_default_optimize_explicit_autoshape_stays_legacy_fallback(
    tmp_path: Path,
) -> None:
    src = _explicit_autoshape_source(tmp_path)
    default_ir = extract_deck(src)
    default_shape = next(
        element
        for element in default_ir.all_elements()
        if element.name == "显式卡片"
    )
    assert default_shape.effect_none is False
    opt_ir = extract_deck(src, preserve_theme_shapes=True)
    opt_shape = next(
        element
        for element in opt_ir.all_elements()
        if element.name == "显式卡片"
    )
    assert opt_shape.effect_none is True
    default_plan = plan_deck(src, strategy="optimize")
    assert default_plan.preserve_theme_shapes is False
    default_page = default_plan.pages[1]
    assert default_page.action == "layout"
    assert default_page.optimized_page is None
    assert default_page.needs_user == []
    assert any(
        "未应用 optimize 重排" in note["message"]
        and "非文本对象（autoshape）" in note["message"]
        for note in default_plan.fallbacks
    )
    out_default = tmp_path / "out" / "explicit_default.pptx"
    report_default = transform_deck(src, out_default, strategy="optimize")
    assert report_default.coverage["preserved"] == 2
    assert report_default.coverage["unsupported"] == 0

    opt_plan = plan_deck(
        src, strategy="optimize", preserve_theme_shapes=True
    )
    opt_page = opt_plan.pages[1]
    assert opt_page.action == "redesign"
    assert opt_page.optimized_page is not None
    assert opt_page.optimized_page["skeleton"] == LAYOUT_OPTIMIZE_SKELETON
    assert opt_plan.fallbacks == []
    out_opt = tmp_path / "out" / "explicit_opt.pptx"
    report_opt = transform_deck(
        src,
        out_opt,
        plan=opt_plan,
        strategy="optimize",
        preserve_theme_shapes=True,
    )
    assert report_opt.coverage["preserved"] == 2
    assert run_gates(Presentation(str(out_opt))).ok


def test_layout_optimize_smaller_template_falls_back_gracefully(
    tmp_path: Path,
) -> None:
    src = _cards_source(tmp_path)
    template = _template_source(tmp_path)
    plan = plan_deck(
        src,
        template=template,
        strategy="optimize",
        preserve_theme_shapes=True,
    )
    assert plan.fallbacks == []
    out = tmp_path / "out" / "small_template.pptx"
    report = transform_deck(
        src,
        out,
        template=template,
        plan=plan,
        strategy="optimize",
        preserve_theme_shapes=True,
    )
    assert validate_pptx_package(out).ok
    assert report.coverage["total"] == 24
    assert report.coverage["needs_user"] == 0
    assert (
        report.coverage["preserved"] + report.coverage.get("degraded", 0) == 24
    )
    source_texts = _all_texts(src)
    output_texts = _all_texts(out)
    for text in source_texts:
        assert text in output_texts
    dynamic_fallbacks = [
        note
        for note in report.fallbacks
        if note.get("code") == "OPT-001" and "目标画布" in note.get("message", "")
    ]
    if dynamic_fallbacks:
        assert any(
            "回退保留原版式" in mapping.note
            for mapping in report.mappings
            if mapping.source_page == 2
        )
    else:
        assert all(
            "内容保留" in mapping.note
            for mapping in report.mappings
            if mapping.status == "preserved"
        )


def test_optimize_skips_contrast_fix_when_theme_fill_unknown(tmp_path: Path) -> None:
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    cover = prs.slides.add_slide(prs.slide_layouts[6])
    _textbox(
        cover,
        "封面",
        1.0,
        2.0,
        8.0,
        1.0,
        "主题填充测试",
        font="Microsoft YaHei",
        size=30,
        color="1B2B3A",
        bold=True,
    )
    content = prs.slides.add_slide(prs.slide_layouts[6])
    shape = content.shapes.add_shape(
        MSO_SHAPE.ROUNDED_RECTANGLE, Inches(1), Inches(1.5), Inches(4), Inches(1.5)
    )
    shape.name = "纯主题填充卡片"
    _set_para(
        shape.text_frame.paragraphs[0],
        [("白色主题字", "Microsoft YaHei", 18, "FFFFFF", True)],
    )
    src = tmp_path / "theme_fill_contrast.pptx"
    prs.save(str(src))

    plan = plan_deck(src, strategy="optimize", preserve_theme_shapes=True)
    spec = plan.pages[1].optimized_page
    assert spec is not None
    assert spec["stats"]["contrast_fixed"] == 0
    entry = next(
        entry for entry in spec["elements"] if entry["kind"] == "autoshape"
    )
    assert entry["contrast_fixed"] is False
    out = tmp_path / "out" / "theme_fill_contrast.pptx"
    report = transform_deck(
        src,
        out,
        plan=plan,
        strategy="optimize",
        preserve_theme_shapes=True,
    )
    assert report.coverage["preserved"] == 2
    rebuilt = extract_deck(out, preserve_theme_shapes=True)
    card = next(e for e in rebuilt.all_elements() if e.name == "纯主题填充卡片")
    assert card.fill_in_style is True
    assert card.fill_color is None
    assert card.paragraphs[0].runs[0].color_hex == "FFFFFF"


def test_layout_render_records_needs_user_without_aborting() -> None:
    bad_shape = SourceElement(
        id="p1:s1",
        kind="autoshape",
        name="坏形状",
        auto_shape_type="NOT_A_REAL_SHAPE",
        paragraphs=[
            TextParagraph(
                text="保留文本",
                runs=[TextRun(text="保留文本", size_pt=18.0)],
            )
        ],
    )
    placement = LayoutPlacement(
        source_id="p1:s1",
        kind="autoshape",
        shape=bad_shape,
        text=None,
        detach_text=False,
        box=(1.0, 1.0, 2.0, 1.0),
    )
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    statuses = _render_layout_optimized_page(slide, [placement])
    assert statuses["p1:s1"][0] == "needs_user"
    assert "不支持的 AUTO_SHAPE 类型" in statuses["p1:s1"][1]
    assert "文本已以文本框保留" in statuses["p1:s1"][1]
    assert len(slide.shapes) == 1
    assert slide.shapes[0].text_frame.text == "保留文本"


def test_contrast_uses_layout_dark_background(tmp_path: Path) -> None:
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    layout = prs.slide_layouts[6]
    cSld = layout._element.find(qn("p:cSld"))
    assert cSld is not None
    cSld.insert(
        0,
        parse_xml(
            '<p:bg xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" '
            'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">'
            '<p:bgPr><a:solidFill><a:srgbClr val="0B1F3A"/></a:solidFill></p:bgPr>'
            "</p:bg>"
        ),
    )
    slide = prs.slides.add_slide(layout)
    _textbox(
        slide,
        "深底白字",
        1.0,
        2.0,
        8.0,
        1.0,
        "深色版式背景上的白色文字",
        font="Microsoft YaHei",
        size=24,
        color="FFFFFF",
        bold=True,
    )
    src = tmp_path / "dark_layout_bg.pptx"
    prs.save(str(src))

    ir = extract_deck(src, preserve_theme_shapes=True)
    assert ir.slides[0].background_hex == "0B1F3A"
    plan = plan_deck(src, strategy="optimize", preserve_theme_shapes=True)
    spec = plan.pages[0].optimized_page
    assert spec is not None
    assert spec["stats"]["contrast_fixed"] == 0
    entry = spec["elements"][0]
    assert entry["contrast_fixed"] is False
    out = tmp_path / "out" / "dark_layout_bg.pptx"
    report = transform_deck(
        src,
        out,
        plan=plan,
        strategy="optimize",
        preserve_theme_shapes=True,
    )
    assert report.coverage["preserved"] == 1
    rebuilt = extract_deck(out, preserve_theme_shapes=True)
    rebuilt_texts = [
        element
        for element in rebuilt.slides[0].elements
        if element.kind == "text" and element.paragraphs
    ]
    assert rebuilt_texts
    assert rebuilt_texts[0].paragraphs[0].runs[0].color_hex == "FFFFFF"


def test_detached_container_text_blocked_by_later_decoration_falls_back(
    tmp_path: Path,
) -> None:
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    cover = prs.slides.add_slide(prs.slide_layouts[6])
    _textbox(
        cover,
        "封面",
        1.0,
        2.0,
        8.0,
        1.0,
        "遮挡测试",
        font="Microsoft YaHei",
        size=30,
        color="1B2B3A",
        bold=True,
    )
    content = prs.slides.add_slide(prs.slide_layouts[6])
    _shape_card(
        content,
        "外框卡片",
        0.62,
        1.5,
        6.0,
        1.8,
        fill="EFF4FA",
        line="AE3535",
        paragraphs=[[("容器标题文字", "Microsoft YaHei", 12, "AE3535", True)]],
        alignment=PP_ALIGN.LEFT,
        anchor=MSO_ANCHOR.TOP,
        margins=(0.16, 0.1, 0.1, 0.04),
    )
    _shape_card(
        content,
        "内卡片",
        4.6,
        2.4,
        1.7,
        0.75,
        fill="FFFFFF",
        line="D2DDE8",
        paragraphs=[[("标签", "Microsoft YaHei", 10, "1B2B3A", False)]],
        alignment=PP_ALIGN.CENTER,
        anchor=MSO_ANCHOR.MIDDLE,
    )
    _shape_card(
        content,
        "后续遮挡块",
        0.5,
        1.55,
        6.2,
        0.85,
        shape_type=MSO_SHAPE.RECTANGLE,
        fill="999999",
        line=None,
    )
    src = tmp_path / "blocked_detach.pptx"
    prs.save(str(src))

    plan = plan_deck(src, strategy="optimize", preserve_theme_shapes=True)
    page = plan.pages[1]
    assert page.action == "layout"
    assert page.needs_user == []
    assert any(
        "未应用 optimize 重排" in note["message"]
        and "安全区域" in note["message"]
        for note in plan.fallbacks
    )
    out = tmp_path / "out" / "blocked_detach.pptx"
    report = transform_deck(
        src,
        out,
        plan=plan,
        strategy="optimize",
        preserve_theme_shapes=True,
    )
    assert report.coverage["preserved"] == 4
    assert validate_pptx_package(out).ok
    texts = " ".join(_all_texts(out))
    assert "容器标题文字" in texts
    assert "标签" in texts


def test_bgref_non_solid_idx_is_treated_as_unknown_background(
    tmp_path: Path,
) -> None:
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    layout = prs.slide_layouts[6]
    cSld = layout._element.find(qn("p:cSld"))
    assert cSld is not None
    cSld.insert(
        0,
        parse_xml(
            '<p:bg xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" '
            'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">'
            '<p:bgRef idx="1002"><a:schemeClr val="bg1"/></p:bgRef></p:bg>'
        ),
    )
    slide = prs.slides.add_slide(layout)
    _textbox(
        slide,
        "渐变背景白字",
        1.0,
        2.0,
        8.0,
        1.0,
        "渐变背景上的白色文字",
        font="Microsoft YaHei",
        size=24,
        color="FFFFFF",
        bold=True,
    )
    src = tmp_path / "bgref_gradient_bg.pptx"
    prs.save(str(src))
    ir = extract_deck(src, preserve_theme_shapes=True)
    assert ir.slides[0].background_hex is None
    plan = plan_deck(src, strategy="optimize", preserve_theme_shapes=True)
    spec = plan.pages[0].optimized_page
    assert spec is not None
    assert spec["stats"]["contrast_fixed"] == 0
    out = tmp_path / "out" / "bgref_gradient_bg.pptx"
    report = transform_deck(
        src,
        out,
        plan=plan,
        strategy="optimize",
        preserve_theme_shapes=True,
    )
    assert report.coverage["preserved"] == 1
    rebuilt = extract_deck(out, preserve_theme_shapes=True)
    rebuilt_texts = [
        element
        for element in rebuilt.slides[0].elements
        if element.kind == "text" and element.paragraphs
    ]
    assert rebuilt_texts
    assert rebuilt_texts[0].paragraphs[0].runs[0].color_hex == "FFFFFF"


def test_needs_user_autoshape_text_fallback_is_opt_in_only() -> None:
    bad_shape = SourceElement(
        id="p1:s1",
        kind="autoshape",
        name="坏形状",
        auto_shape_type="NOT_A_REAL_SHAPE",
        paragraphs=[
            TextParagraph(
                text="保留文本",
                runs=[TextRun(text="保留文本", size_pt=24.0)],
            )
        ],
    )
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    status, _note = _place_element(
        slide, bad_shape, (1.0, 1.0, 3.0, 1.0), {}, {}
    )
    assert status == "needs_user"
    assert len(slide.shapes) == 0
    status, note = _place_element(
        slide,
        bad_shape,
        (1.0, 1.0, 3.0, 1.0),
        {},
        {},
        rich_text=True,
    )
    assert status == "needs_user"
    assert "文本已以文本框保留" in note
    assert len(slide.shapes) == 1
    assert slide.shapes[0].text_frame.text == "保留文本"


def test_layout_render_catches_placement_exceptions(monkeypatch) -> None:
    import pptforge.refine.transform as tf

    def boom(*args, **kwargs):
        raise RuntimeError("boom")

    monkeypatch.setattr(tf, "_add_autoshape", boom)
    bad_shape = SourceElement(
        id="p1:s1",
        kind="autoshape",
        name="异常形状",
        auto_shape_type="ROUNDED_RECTANGLE",
        paragraphs=[
            TextParagraph(
                text="保留文本",
                runs=[TextRun(text="保留文本", size_pt=18.0)],
            )
        ],
    )
    placement = LayoutPlacement(
        source_id="p1:s1",
        kind="autoshape",
        shape=bad_shape,
        text=None,
        detach_text=False,
        box=(1.0, 1.0, 3.0, 1.0),
    )
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    statuses = _render_layout_optimized_page(slide, [placement])
    assert statuses["p1:s1"][0] == "needs_user"
    assert "重建失败" in statuses["p1:s1"][1]
    assert "文本已以文本框保留" in statuses["p1:s1"][1]
    assert slide.shapes[-1].text_frame.text == "保留文本"
