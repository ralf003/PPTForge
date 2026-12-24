"""RF-019 regression: preserve explicit-property AUTO_SHAPE decorations in Refine."""

from __future__ import annotations

import hashlib
from pathlib import Path

import pytest
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.dml import MSO_FILL_TYPE
from pptx.enum.shapes import MSO_SHAPE, MSO_SHAPE_TYPE
from pptx.oxml.ns import qn
from pptx.util import Inches, Pt

from pptforge.engine.shapes import strip_theme_style
from pptforge.gates.ooxml import validate_pptx_package
from pptforge.refine.extract import extract_deck
from pptforge.refine.plan import plan_deck
from pptforge.refine.transform import transform_deck


def _sha(path: Path) -> str:
    return hashlib.sha256(path.read_bytes()).hexdigest()


def _clean_shape(
    slide,
    shape_type,
    name: str,
    left: float,
    top: float,
    width: float,
    height: float,
    *,
    fill: str | None = None,
    line: str | None = None,
    line_pt: float | None = None,
    rotation: float = 0.0,
    adjustment: float | None = None,
):
    shape = slide.shapes.add_shape(
        shape_type, Inches(left), Inches(top), Inches(width), Inches(height)
    )
    strip_theme_style(shape)
    shape.name = name
    if fill is not None:
        shape.fill.solid()
        shape.fill.fore_color.rgb = RGBColor.from_string(fill)
    else:
        shape.fill.background()
    if line is not None:
        shape.line.color.rgb = RGBColor.from_string(line)
        shape.line.width = Pt(line_pt if line_pt is not None else 1.0)
    else:
        shape.line.fill.background()
    if rotation:
        shape.rotation = rotation
    if adjustment is not None:
        shape.adjustments[0] = adjustment
    return shape


def _autoshape_source(tmp_path: Path) -> Path:
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    _clean_shape(
        slide,
        MSO_SHAPE.RECTANGLE,
        "背景",
        0,
        0,
        13.333,
        7.5,
        fill="0B1F3A",
    )
    _clean_shape(
        slide,
        MSO_SHAPE.ROUNDED_RECTANGLE,
        "强调条",
        1.0,
        1.0,
        2.5,
        0.6,
        fill="22D3EE",
        line="FFFFFF",
        line_pt=1.5,
        rotation=12.0,
        adjustment=0.25,
    )
    _clean_shape(
        slide,
        MSO_SHAPE.OVAL,
        "圆点",
        4.0,
        2.0,
        1.2,
        1.2,
        fill="F59E0B",
    )
    box = slide.shapes.add_textbox(Inches(1), Inches(2.2), Inches(5), Inches(0.8))
    box.name = "标题"
    run = box.text_frame.paragraphs[0].add_run()
    run.text = "标题文字"
    run.font.name = "Microsoft YaHei"
    run.font.size = Pt(28)
    run.font.color.rgb = RGBColor.from_string("FFFFFF")
    slide.notes_slide.notes_text_frame.text = "装饰页备注"
    out = tmp_path / "decor.pptx"
    prs.save(str(out))
    return out


def test_extract_autoshape_properties_and_compat(tmp_path: Path) -> None:
    src = _autoshape_source(tmp_path)
    before = _sha(src)
    ir = extract_deck(src)
    shapes = {
        element.name: element
        for element in ir.all_elements()
        if element.kind == "autoshape"
    }
    assert set(shapes) == {"背景", "强调条", "圆点"}
    bg = shapes["背景"]
    assert bg.auto_shape_type == "RECTANGLE"
    assert bg.fill_color == "0B1F3A"
    assert bg.line_color is None
    assert bg.rotation_deg == 0.0
    accent = shapes["强调条"]
    assert accent.auto_shape_type == "ROUNDED_RECTANGLE"
    assert accent.fill_color == "22D3EE"
    assert accent.line_color == "FFFFFF"
    assert accent.line_width_pt == 1.5
    assert accent.rotation_deg == 12.0
    assert accent.adjustments == pytest.approx([0.25])
    assert shapes["圆点"].auto_shape_type == "OVAL"
    assert ir.validate() == []
    assert extract_deck(src).to_dict() == ir.to_dict()
    assert _sha(src) == before

    prs = Presentation()
    legacy = prs.slides.add_slide(prs.slide_layouts[6])
    legacy.shapes.add_shape(MSO_SHAPE.OVAL, Inches(1), Inches(1), Inches(1), Inches(1))
    legacy_path = tmp_path / "legacy.pptx"
    prs.save(str(legacy_path))
    legacy_other = next(
        element
        for element in extract_deck(legacy_path).all_elements()
        if element.kind == "other"
    )
    assert legacy_other.unsupported_reason
    assert "p:style" in legacy_other.unsupported_reason


def test_unsupported_autoshape_variants_are_explicit(tmp_path: Path) -> None:
    prs = Presentation()
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    alpha_shape = _clean_shape(
        slide, MSO_SHAPE.RECTANGLE, "半透明块", 1, 1, 2, 1, fill="112233"
    )
    solid = alpha_shape._element.spPr.find(qn("a:solidFill"))
    assert solid is not None
    color = solid[0]
    alpha = color.makeelement(qn("a:alpha"), {"val": "50000"})
    color.append(alpha)
    _clean_shape(
        slide,
        MSO_SHAPE.OVAL,
        "渐变圆",
        4,
        1,
        1,
        1,
        fill="445566",
    ).fill.gradient()
    path = tmp_path / "complex.pptx"
    prs.save(str(path))
    elements = {element.name: element for element in extract_deck(path).all_elements()}
    assert elements["半透明块"].kind == "other"
    assert "透明度" in (elements["半透明块"].unsupported_reason or "")
    assert elements["渐变圆"].kind == "other"
    grad_reason = elements["渐变圆"].unsupported_reason or ""
    assert "填充类型" in grad_reason or "gradFill" in grad_reason

    plan = plan_deck(path)
    unsupported = [
        item for item in plan.pages[0].elements if item.action == "unsupported"
    ]
    assert len(unsupported) == 2
    reasons = [item.reason for item in unsupported]
    assert any("透明度" in reason for reason in reasons)
    assert any("填充类型" in reason or "gradFill" in reason for reason in reasons)


def test_transform_roundtrip_preserves_autoshapes(tmp_path: Path) -> None:
    src = _autoshape_source(tmp_path)
    before = _sha(src)
    plan = plan_deck(src)
    assert plan.unsupported == []
    assert plan.needs_user == []
    assert plan.pages[0].elements[0].kind == "autoshape"
    out = tmp_path / "out" / "rebuilt.pptx"
    report = transform_deck(src, out, plan=plan)

    assert report.coverage == {
        "total": 4,
        "preserved": 4,
        "unsupported": 0,
        "needs_user": 0,
    }
    assert _sha(src) == before
    assert out.is_file()
    assert validate_pptx_package(out).ok

    rebuilt = extract_deck(out)
    names = {element.name: element for element in rebuilt.all_elements()}
    bg = names["背景"]
    assert bg.kind == "autoshape"
    assert bg.auto_shape_type == "RECTANGLE"
    assert bg.fill_color == "0B1F3A"
    assert bg.line_color is None
    assert bg.width_in == pytest.approx(13.333, abs=0.02)
    assert bg.height_in == pytest.approx(7.5, abs=0.02)
    accent = names["强调条"]
    assert accent.kind == "autoshape"
    assert accent.auto_shape_type == "ROUNDED_RECTANGLE"
    assert accent.fill_color == "22D3EE"
    assert accent.line_color == "FFFFFF"
    assert accent.line_width_pt == pytest.approx(1.5, abs=0.01)
    assert accent.rotation_deg == pytest.approx(12.0, abs=0.01)
    assert accent.adjustments == pytest.approx([0.25], abs=0.001)
    assert names["圆点"].auto_shape_type == "OVAL"
    assert names["圆点"].fill_color == "F59E0B"
    assert names["标题"].kind == "text"
    assert rebuilt.slides[0].notes == "装饰页备注"

    prs = Presentation(str(out))
    backdrop = next(shape for shape in prs.slides[0].shapes if shape.name == "背景")
    assert backdrop.shape_type == MSO_SHAPE_TYPE.AUTO_SHAPE
    assert backdrop._element.find(qn("p:style")) is None
    assert backdrop.fill.type == MSO_FILL_TYPE.SOLID
    assert str(backdrop.fill.fore_color.rgb) == "0B1F3A"
    assert backdrop.line.fill.type == MSO_FILL_TYPE.BACKGROUND


def test_transform_preserves_autoshape_text_as_approximation(tmp_path: Path) -> None:
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    badge = _clean_shape(
        slide,
        MSO_SHAPE.ROUNDED_RECTANGLE,
        "标签块",
        1,
        1,
        2.5,
        0.8,
        fill="1F6FEB",
    )
    run = badge.text_frame.paragraphs[0].add_run()
    run.text = "标签文字"
    run.font.name = "Microsoft YaHei"
    run.font.size = Pt(18)
    run.font.color.rgb = RGBColor.from_string("FFFFFF")
    src = tmp_path / "badge.pptx"
    prs.save(str(src))

    ir = extract_deck(src)
    badge_ir = next(e for e in ir.all_elements() if e.kind == "autoshape")
    assert badge_ir.paragraphs and badge_ir.paragraphs[0].text == "标签文字"

    out = tmp_path / "out" / "badge.pptx"
    report = transform_deck(src, out)
    mapping = next(m for m in report.mappings if m.source_id == badge_ir.id)
    assert mapping.status == "preserved"
    assert "文本版式" in mapping.note
    rebuilt = extract_deck(out)
    out_badge = next(e for e in rebuilt.all_elements() if e.kind == "autoshape")
    assert out_badge.auto_shape_type == "ROUNDED_RECTANGLE"
    assert out_badge.paragraphs[0].text == "标签文字"
    assert out_badge.paragraphs[0].runs[0].text == "标签文字"
    assert validate_pptx_package(out).ok


def test_autoshape_text_preserved_when_decoration_unsupported(tmp_path: Path) -> None:
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    shape = slide.shapes.add_shape(
        MSO_SHAPE.OVAL, Inches(2), Inches(2), Inches(3), Inches(1)
    )
    shape.name = "带文字装饰椭圆"
    shape.text_frame.text = "保留文字"
    path = tmp_path / "legacy_text.pptx"
    prs.save(str(path))

    ir = extract_deck(path)
    element = next(e for e in ir.all_elements() if e.name == "带文字装饰椭圆")
    assert element.kind == "text"
    assert element.paragraphs and element.paragraphs[0].text == "保留文字"
    assert element.degradation_note and "p:style" in element.degradation_note
    assert ir.validate() == []

    plan = plan_deck(path)
    plan_item = next(item for item in plan.pages[0].elements if item.source_id == element.id)
    assert plan_item.action == "preserve"
    assert "p:style" in plan_item.reason

    from pptforge.refine.diagnose import diagnose_ir

    diag = diagnose_ir(ir)
    assert any(
        finding.code == "RD002" and finding.element_id == element.id
        for finding in diag.findings
    )
    out = tmp_path / "out" / "legacy_text.pptx"
    report = transform_deck(path, out, plan=plan)
    mapping = next(m for m in report.mappings if m.source_id == element.id)
    assert mapping.status == "degraded"
    assert report.coverage.get("degraded") == 1
    assert "装饰未保留" in mapping.note
    rebuilt = Presentation(str(out))
    texts = [
        shape.text_frame.text
        for shape in rebuilt.slides[0].shapes
        if shape.has_text_frame
    ]
    assert any("保留文字" in text for text in texts)
    assert validate_pptx_package(out).ok


def test_solid_dash_supported_and_dash_unsupported(tmp_path: Path) -> None:
    from pptx.enum.dml import MSO_LINE

    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    solid = _clean_shape(
        slide,
        MSO_SHAPE.RECTANGLE,
        "实线框",
        1,
        1,
        2,
        1,
        fill="112233",
        line="FFFFFF",
        line_pt=1.5,
    )
    solid.line.dash_style = MSO_LINE.SOLID
    dashed = _clean_shape(
        slide,
        MSO_SHAPE.RECTANGLE,
        "虚线框",
        1,
        3,
        2,
        1,
        fill="112233",
        line="FFFFFF",
        line_pt=1.5,
    )
    dashed.line.dash_style = MSO_LINE.DASH
    path = tmp_path / "dash.pptx"
    prs.save(str(path))
    elements = {element.name: element for element in extract_deck(path).all_elements()}
    assert elements["实线框"].kind == "autoshape"
    assert elements["实线框"].line_color == "FFFFFF"
    assert elements["虚线框"].kind == "other"
    assert "虚线" in (elements["虚线框"].unsupported_reason or "")


def test_invalid_ir_fields_rejected_and_transform_needs_user(tmp_path: Path) -> None:
    from copy import deepcopy
    from dataclasses import replace

    from pptforge.refine.transform import _add_autoshape

    src = _autoshape_source(tmp_path)
    ir = extract_deck(src)
    bad = deepcopy(ir)
    element = next(e for e in bad.all_elements() if e.kind == "autoshape")
    element.auto_shape_type = "__class__"
    element.fill_color = "ZZZZZZ"
    element.line_width_pt = -1.0
    element.rotation_deg = float("nan")
    element.adjustments = [float("inf")]
    problems = bad.validate()
    assert any("autoshape 类型非法" in problem for problem in problems)
    assert any("fill_color 非法" in problem for problem in problems)
    assert any("line_width_pt 非法" in problem for problem in problems)
    assert any("rotation_deg 非法" in problem for problem in problems)
    assert any("adjustments" in problem for problem in problems)

    prs = Presentation()
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    base = next(e for e in ir.all_elements() if e.kind == "autoshape")
    box = (1, 1, 1, 1)
    assert _add_autoshape(
        slide, replace(base, auto_shape_type="__class__"), box
    )[0] == "needs_user"
    assert _add_autoshape(slide, replace(base, fill_color="XYZ"), box)[0] == "needs_user"
    assert (
        _add_autoshape(slide, replace(base, line_color="GGGGGG"), box)[0] == "needs_user"
    )
    assert (
        _add_autoshape(slide, replace(base, rotation_deg=float("nan")), box)[0]
        == "needs_user"
    )


def test_autoshape_strict_line_and_sppr_checks(tmp_path: Path) -> None:
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    double_line = _clean_shape(
        slide,
        MSO_SHAPE.RECTANGLE,
        "双线框",
        1,
        1,
        2,
        1,
        fill="112233",
        line="FFFFFF",
        line_pt=1.5,
    )
    ln = double_line._element.spPr.find(qn("a:ln"))
    assert ln is not None
    ln.set("cmpd", "dbl")
    no_width = _clean_shape(
        slide,
        MSO_SHAPE.RECTANGLE,
        "无宽线框",
        1,
        3,
        2,
        1,
        fill="112233",
        line="FFFFFF",
        line_pt=1.5,
    )
    ln2 = no_width._element.spPr.find(qn("a:ln"))
    assert ln2 is not None
    ln2.attrib.pop("w", None)
    three_d = _clean_shape(
        slide,
        MSO_SHAPE.RECTANGLE,
        "三维块",
        1,
        5,
        2,
        1,
        fill="112233",
    )
    spPr = three_d._element.spPr
    spPr.append(spPr.makeelement(qn("a:sp3d"), {}))
    path = tmp_path / "strict.pptx"
    prs.save(str(path))
    elements = {element.name: element for element in extract_deck(path).all_elements()}
    assert elements["双线框"].kind == "other"
    assert "线条属性" in (elements["双线框"].unsupported_reason or "")
    assert elements["无宽线框"].kind == "other"
    assert "线条宽度" in (elements["无宽线框"].unsupported_reason or "")
    assert elements["三维块"].kind == "other"
    assert "几何/样式元素" in (elements["三维块"].unsupported_reason or "")


def test_degraded_reported_in_cli_summary_and_coverage(tmp_path: Path, capsys) -> None:
    import json

    from pptforge.refine import cli as refine_cli

    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    shape = slide.shapes.add_shape(
        MSO_SHAPE.OVAL, Inches(2), Inches(2), Inches(3), Inches(1)
    )
    shape.name = "带文字装饰椭圆"
    shape.text_frame.text = "保留文字"
    src = tmp_path / "legacy_text.pptx"
    prs.save(str(src))

    out = tmp_path / "out" / "optimized.pptx"
    report_path = tmp_path / "out" / "report.json"
    rc = refine_cli.main(
        ["transform", str(src), "--out", str(out), "--report", str(report_path)]
    )
    captured = capsys.readouterr()
    assert rc == 0
    assert "degraded 1" in captured.out
    data = json.loads(report_path.read_text(encoding="utf-8"))
    assert data["schema_version"] == 2
    assert data["coverage"]["degraded"] == 1
    assert (
        data["coverage"]["preserved"]
        + data["coverage"]["degraded"]
        + data["coverage"]["unsupported"]
        + data["coverage"]["needs_user"]
        == data["coverage"]["total"]
    )
    mapping = next(
        item
        for item in data["mappings"]
        if item["source_id"] == "p1:s1"
    )
    assert mapping["status"] == "degraded"


def test_autoshape_text_rules_diagnose_overflow_and_normalize(tmp_path: Path) -> None:
    from pptforge.refine.diagnose import diagnose_ir
    from pptforge.refine.normalize import apply_normalize_report, normalize_ir

    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    overflow_shape = _clean_shape(
        slide,
        MSO_SHAPE.ROUNDED_RECTANGLE,
        "溢出标签",
        1,
        1,
        2.0,
        0.4,
        fill="112233",
    )
    run = overflow_shape.text_frame.paragraphs[0].add_run()
    run.text = "这是一段明显超出文本框容量的长文本内容" * 3
    run.font.name = "Microsoft YaHei"
    run.font.size = Pt(20)
    path = tmp_path / "overflow_badge.pptx"
    prs.save(str(path))

    ir = extract_deck(path)
    element = next(e for e in ir.all_elements() if e.kind == "autoshape")
    diag = diagnose_ir(ir)
    assert any(
        finding.code == "ST005" and finding.element_id == element.id
        for finding in diag.findings
    )
    plan_default = plan_deck(path)
    assert plan_default.pages[0].action == "layout"
    assert any("仅单个内容元素超容量" in item for item in plan_default.needs_user)
    plan_split = plan_deck(path, split_text=True)
    assert plan_split.pages[0].action == "layout"
    assert any("仅单个内容元素超容量" in item for item in plan_split.needs_user)
    with pytest.raises(ValueError, match="需人工确认"):
        transform_deck(path, tmp_path / "out" / "overflow.pptx")

    noisy = Presentation()
    noisy_slide = noisy.slides.add_slide(noisy.slide_layouts[6])
    label = _clean_shape(
        noisy_slide,
        MSO_SHAPE.ROUNDED_RECTANGLE,
        "规范标签",
        1,
        1,
        4,
        1,
        fill="112233",
    )
    run = label.text_frame.paragraphs[0].add_run()
    run.text = "  标签，，文字  "
    run.font.name = "Microsoft YaHei"
    run.font.size = Pt(18)
    noisy_path = tmp_path / "noisy_badge.pptx"
    noisy.save(str(noisy_path))
    noisy_ir = extract_deck(noisy_path)
    report = normalize_ir(noisy_ir, confirm=True)
    assert any(change.target == "paragraph[0]" for change in report.changes)
    applied = apply_normalize_report(noisy_ir, report)
    applied_element = next(
        e for e in applied.all_elements() if e.kind == "autoshape"
    )
    assert applied_element.paragraphs[0].text == "标签，文字"
    assert applied_element.paragraphs[0].runs[0].font_name == "Microsoft YaHei"


def test_ir_validate_handles_wrong_types_without_crashing(tmp_path: Path) -> None:
    from copy import deepcopy

    src = _autoshape_source(tmp_path)
    bad = deepcopy(extract_deck(src))
    element = next(e for e in bad.all_elements() if e.kind == "autoshape")
    element.auto_shape_type = 123  # type: ignore[assignment]
    element.fill_color = 456  # type: ignore[assignment]
    element.line_color = ["xyz"]  # type: ignore[assignment]
    element.line_width_pt = "wide"  # type: ignore[assignment]
    element.rotation_deg = None  # type: ignore[assignment]
    element.adjustments = ["bad", float("inf")]  # type: ignore[list-item]
    problems = bad.validate()
    assert any("autoshape 类型非法" in problem for problem in problems)
    assert any("fill_color 非法" in problem for problem in problems)
    assert any("line_color 非法" in problem for problem in problems)
    assert any("line_width_pt 非法" in problem for problem in problems)
    assert any("rotation_deg 非法" in problem for problem in problems)
    assert any("adjustments" in problem for problem in problems)


def test_adjustment_mismatch_marks_degraded(tmp_path: Path) -> None:
    from dataclasses import replace

    from pptforge.refine.transform import _add_autoshape

    src = _autoshape_source(tmp_path)
    ir = extract_deck(src)
    accent = next(e for e in ir.all_elements() if e.name == "强调条")
    prs = Presentation()
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    status, note = _add_autoshape(
        slide, replace(accent, adjustments=[0.25, 0.3]), (1, 1, 1, 1)
    )
    assert status == "degraded"
    assert "调整值" in note
