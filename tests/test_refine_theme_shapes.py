"""RF-023 regression: opt-in native fidelity for p:style theme-styled AUTO_SHAPE."""

from __future__ import annotations

import hashlib
import json
from pathlib import Path

import pytest
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.dml import MSO_THEME_COLOR
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.oxml.ns import qn
from pptx.util import Inches, Pt

from pptforge import cli
from pptforge.gates.ooxml import validate_pptx_package
from pptforge.refine import cli as refine_cli
from pptforge.refine.extract import extract_deck
from pptforge.refine.plan import plan_deck, plan_from_dict
from pptforge.refine.template import extract_theme
from pptforge.refine.transform import transform_deck


def _sha(path: Path) -> str:
    return hashlib.sha256(path.read_bytes()).hexdigest()


def _pstyle_source(tmp_path: Path) -> Path:
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    slide = prs.slides.add_slide(prs.slide_layouts[6])

    title = slide.shapes.add_textbox(Inches(0.8), Inches(0.4), Inches(8), Inches(0.7))
    title.name = "标题"
    run = title.text_frame.paragraphs[0].add_run()
    run.text = "主题形状保真"
    run.font.name = "Microsoft YaHei"
    run.font.size = Pt(24)
    run.font.color.rgb = RGBColor.from_string("1B2B3A")

    theme_only = slide.shapes.add_shape(
        MSO_SHAPE.ROUNDED_RECTANGLE, Inches(0.8), Inches(1.5), Inches(3.0), Inches(1.6)
    )
    theme_only.name = "主题形状"
    frame = theme_only.text_frame
    frame.vertical_anchor = MSO_ANCHOR.MIDDLE
    frame.margin_left = Inches(0.12)
    frame.margin_right = Inches(0.08)
    frame.margin_top = Inches(0.05)
    frame.margin_bottom = Inches(0.05)
    para = frame.paragraphs[0]
    para.alignment = PP_ALIGN.CENTER
    para_run = para.add_run()
    para_run.text = "主题引用"
    para_run.font.bold = True
    para_run.font.name = "Microsoft YaHei"
    para_run.font.size = Pt(18)

    explicit = slide.shapes.add_shape(
        MSO_SHAPE.ROUNDED_RECTANGLE, Inches(4.4), Inches(1.5), Inches(3.5), Inches(1.5)
    )
    explicit.name = "显式卡片"
    explicit.fill.solid()
    explicit.fill.fore_color.rgb = RGBColor.from_string("FFF7E6")
    explicit.line.color.rgb = RGBColor.from_string("0B5CA8")
    explicit.line.width = Pt(1.5)
    explicit.shadow.inherit = False
    frame = explicit.text_frame
    frame.vertical_anchor = MSO_ANCHOR.MIDDLE
    frame.margin_left = Inches(0.2)
    frame.margin_right = Inches(0.14)
    frame.margin_top = Inches(0.06)
    frame.margin_bottom = Inches(0.06)
    para = frame.paragraphs[0]
    para.alignment = PP_ALIGN.CENTER
    para.space_after = Pt(3)
    pPr = para._p.get_or_add_pPr()
    pPr.set("marL", "200025")
    pPr.set("indent", "-200025")
    bu_font = pPr.makeelement(qn("a:buFont"), {"typeface": "Arial"})
    bu_size = pPr.makeelement(qn("a:buSzPct"), {"val": "85000"})
    bu_char = pPr.makeelement(qn("a:buChar"), {"char": "▪"})
    pPr.append(bu_size)
    pPr.append(bu_font)
    pPr.append(bu_char)
    card_run = para.add_run()
    card_run.text = "显式填充 12pt"
    card_run.font.bold = True
    card_run.font.name = "微软雅黑"
    card_run.font.size = Pt(12)
    card_run.font.color.rgb = RGBColor.from_string("1B2B3A")

    scheme = slide.shapes.add_shape(
        MSO_SHAPE.RECTANGLE, Inches(8.6), Inches(1.5), Inches(2.6), Inches(1.2)
    )
    scheme.name = "主题色块"
    scheme.fill.solid()
    scheme.fill.fore_color.theme_color = MSO_THEME_COLOR.ACCENT_1
    scheme.line.fill.background()
    scheme.shadow.inherit = False
    scheme.text_frame.paragraphs[0].add_run().text = "主题色"

    explicit_scheme = slide.shapes.add_shape(
        MSO_SHAPE.RECTANGLE, Inches(0.8), Inches(3.6), Inches(2.4), Inches(1.2)
    )
    explicit_scheme.name = "显式主题线"
    explicit_scheme.fill.solid()
    explicit_scheme.fill.fore_color.rgb = RGBColor.from_string("F7F9FC")
    explicit_scheme.line.color.theme_color = MSO_THEME_COLOR.ACCENT_2
    explicit_scheme.line.width = Pt(1.25)
    explicit_scheme.shadow.inherit = False
    explicit_scheme.text_frame.paragraphs[0].add_run().text = "主题线条"

    unsupported = slide.shapes.add_shape(
        MSO_SHAPE.OVAL, Inches(8.6), Inches(3.6), Inches(1.0), Inches(1.0)
    )
    unsupported.name = "渐变装饰"
    unsupported.fill.gradient()

    slide.notes_slide.notes_text_frame.text = "主题形状备注"
    path = tmp_path / "pstyle_source.pptx"
    prs.save(str(path))
    return path


def _pstyle_only_source(tmp_path: Path) -> Path:
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    shape = slide.shapes.add_shape(
        MSO_SHAPE.OVAL, Inches(2), Inches(2), Inches(2), Inches(1.2)
    )
    shape.name = "纯主题圆"
    path = tmp_path / "pstyle_only.pptx"
    prs.save(str(path))
    return path


def test_default_behavior_keeps_pstyle_unsupported_and_opt_in_parses(tmp_path: Path) -> None:
    src = _pstyle_source(tmp_path)
    before = _sha(src)
    legacy_elements = {e.name: e for e in extract_deck(src).all_elements()}
    legacy = legacy_elements["主题形状"]
    assert legacy.kind == "text"
    assert "p:style" in (legacy.degradation_note or "")
    legacy_gradient = legacy_elements["渐变装饰"]
    assert legacy_gradient.kind == "other"
    assert "p:style" in (legacy_gradient.unsupported_reason or "")

    default_plan = plan_deck(src)
    assert default_plan.preserve_theme_shapes is False
    assert "preserve_theme_shapes" not in json.loads(default_plan.to_json())
    assert default_plan.unsupported

    ir = extract_deck(src, preserve_theme_shapes=True)
    assert ir.validate() == []
    elements = {e.name: e for e in ir.all_elements()}

    theme_only = elements["主题形状"]
    assert theme_only.kind == "autoshape"
    assert theme_only.auto_shape_type == "ROUNDED_RECTANGLE"
    assert theme_only.theme_style_xml is not None
    assert "fillRef" in theme_only.theme_style_xml
    assert theme_only.fill_in_style is True
    assert theme_only.line_in_style is True
    assert theme_only.fill_color is None
    assert theme_only.line_color is None
    assert theme_only.text_anchor == "ctr"
    assert theme_only.text_margin_left_in == pytest.approx(0.12, abs=0.001)
    assert theme_only.paragraphs[0].text == "主题引用"
    assert theme_only.paragraphs[0].alignment == "ctr"
    assert theme_only.paragraphs[0].runs[0].font_name == "Microsoft YaHei"

    explicit = elements["显式卡片"]
    assert explicit.kind == "autoshape"
    assert explicit.theme_style_xml is not None
    assert explicit.fill_in_style is False
    assert explicit.line_in_style is False
    assert explicit.fill_color == "FFF7E6"
    assert explicit.line_color == "0B5CA8"
    assert explicit.line_width_pt == pytest.approx(1.5)
    assert explicit.effect_none is True
    assert explicit.text_anchor == "ctr"
    assert explicit.text_margin_left_in == pytest.approx(0.2, abs=0.001)
    assert explicit.paragraphs[0].alignment == "ctr"
    assert explicit.paragraphs[0].space_after_pt == pytest.approx(3.0)
    assert explicit.paragraphs[0].bullet_char == "▪"
    assert explicit.paragraphs[0].bullet_font == "Arial"
    assert explicit.paragraphs[0].bullet_size_pct == pytest.approx(85.0)
    assert explicit.paragraphs[0].left_indent_in == pytest.approx(0.2188, abs=0.001)
    assert explicit.paragraphs[0].hanging_indent_in == pytest.approx(-0.2188, abs=0.001)
    assert explicit.paragraphs[0].runs[0].font_name == "微软雅黑"
    assert explicit.paragraphs[0].runs[0].size_pt == pytest.approx(12.0)

    theme_profile, _ = extract_theme(Presentation(str(src)), "source")
    accent1 = theme_profile.colors["accent1"].upper()
    accent2 = theme_profile.colors["accent2"].upper()
    scheme = elements["主题色块"]
    assert scheme.kind == "autoshape"
    assert scheme.fill_color == accent1
    assert scheme.theme_style_xml is not None
    explicit_scheme = elements["显式主题线"]
    assert explicit_scheme.fill_color == "F7F9FC"
    assert explicit_scheme.line_color == accent2
    assert explicit_scheme.theme_style_xml is not None

    unsupported = elements["渐变装饰"]
    assert unsupported.kind == "other"
    assert "gradFill" in (unsupported.unsupported_reason or "")

    ir_second = extract_deck(src, preserve_theme_shapes=True)
    assert ir.to_dict() == ir_second.to_dict()
    assert _sha(src) == before


def test_opt_in_plan_transform_rebuilds_theme_styled_shapes(tmp_path: Path) -> None:
    src = _pstyle_source(tmp_path)
    before = _sha(src)
    plan = plan_deck(src, preserve_theme_shapes=True)
    payload = json.loads(plan.to_json())
    assert payload["preserve_theme_shapes"] is True
    assert plan.preserve_theme_shapes is True
    assert len(plan.unsupported) == 1
    assert plan.pages[0].action == "layout"

    out = tmp_path / "out" / "theme_preserved.pptx"
    report = transform_deck(src, out, plan=plan, preserve_theme_shapes=True)
    assert report.coverage == {
        "total": 6,
        "preserved": 5,
        "unsupported": 1,
        "needs_user": 0,
    }
    assert report.unsupported == [
        item.source_id
        for item in plan.pages[0].elements
        if item.action == "unsupported"
    ]
    assert validate_pptx_package(out).ok
    assert _sha(src) == before

    rebuilt = extract_deck(out, preserve_theme_shapes=True)
    rebuilt_by_name = {e.name: e for e in rebuilt.all_elements()}
    rebuilt_theme = rebuilt_by_name["主题形状"]
    assert rebuilt_theme.kind == "autoshape"
    assert rebuilt_theme.theme_style_xml is not None
    assert "effectRef" in rebuilt_theme.theme_style_xml
    assert "fontRef" in rebuilt_theme.theme_style_xml
    assert rebuilt_theme.fill_in_style is True
    assert rebuilt_theme.line_in_style is True
    assert rebuilt_theme.paragraphs[0].text == "主题引用"
    assert rebuilt_theme.text_anchor == "ctr"
    assert rebuilt_theme.paragraphs[0].alignment == "ctr"

    rebuilt_explicit = rebuilt_by_name["显式卡片"]
    assert rebuilt_explicit.fill_color == "FFF7E6"
    assert rebuilt_explicit.line_color == "0B5CA8"
    assert rebuilt_explicit.line_width_pt == pytest.approx(1.5)
    assert rebuilt_explicit.effect_none is True
    assert rebuilt_explicit.text_anchor == "ctr"
    assert rebuilt_explicit.text_margin_left_in == pytest.approx(0.2, abs=0.001)
    assert rebuilt_explicit.paragraphs[0].alignment == "ctr"
    assert rebuilt_explicit.paragraphs[0].space_after_pt == pytest.approx(3.0)
    assert rebuilt_explicit.paragraphs[0].bullet_char == "▪"
    assert rebuilt_explicit.paragraphs[0].bullet_font == "Arial"
    assert rebuilt_explicit.paragraphs[0].bullet_size_pct == pytest.approx(85.0)
    assert rebuilt_explicit.paragraphs[0].left_indent_in == pytest.approx(0.2188, abs=0.001)
    assert rebuilt_explicit.paragraphs[0].hanging_indent_in == pytest.approx(-0.2188, abs=0.001)
    assert rebuilt_explicit.paragraphs[0].runs[0].font_name == "微软雅黑"
    assert rebuilt_explicit.paragraphs[0].runs[0].size_pt == pytest.approx(12.0)

    rebuild_scheme = rebuilt_by_name["主题色块"]
    assert rebuild_scheme.fill_color == accent1_for(src)
    assert rebuild_scheme.theme_style_xml is not None
    rebuild_line = rebuilt_by_name["显式主题线"]
    assert rebuild_line.line_color == accent2_for(src)
    assert "渐变装饰" not in rebuilt_by_name
    assert rebuilt.slides[0].notes == "主题形状备注"

    prs = Presentation(str(out))
    shapes_by_name = {shape.name: shape for shape in prs.slides[0].shapes}
    theme_xml = shapes_by_name["主题形状"]._element
    assert theme_xml.find(qn("p:style")) is not None
    assert theme_xml.spPr.find(qn("a:solidFill")) is None
    assert theme_xml.spPr.find(qn("a:ln")) is None
    explicit_xml = shapes_by_name["显式卡片"]._element
    assert explicit_xml.find(qn("p:style")) is not None
    assert explicit_xml.spPr.find(qn("a:effectLst")) is not None

    mapping = next(
        item for item in report.mappings if item.kind == "autoshape" and item.status == "preserved"
    )
    assert "p:style" in mapping.note

    output_plan = plan_deck(out, preserve_theme_shapes=True)
    assert output_plan.unsupported == []


def accent1_for(path: Path) -> str:
    profile, _ = extract_theme(Presentation(str(path)), "source")
    return profile.colors["accent1"].upper()


def accent2_for(path: Path) -> str:
    profile, _ = extract_theme(Presentation(str(path)), "source")
    return profile.colors["accent2"].upper()


def test_opt_in_plan_and_transform_flag_consistency(tmp_path: Path) -> None:
    src = _pstyle_only_source(tmp_path)
    default_plan = plan_deck(src)
    opt_plan = plan_deck(src, preserve_theme_shapes=True)
    assert default_plan.unsupported == ["p1:s1"]
    assert opt_plan.unsupported == []
    assert default_plan.pages[0].elements[0].action == "unsupported"
    assert opt_plan.pages[0].elements[0].action == "preserve"

    with pytest.raises(ValueError, match="preserve_theme_shapes"):
        transform_deck(
            src,
            tmp_path / "out" / "mismatch1.pptx",
            plan=opt_plan,
            preserve_theme_shapes=False,
        )
    with pytest.raises(ValueError, match="preserve_theme_shapes"):
        transform_deck(
            src,
            tmp_path / "out" / "mismatch2.pptx",
            plan=default_plan,
            preserve_theme_shapes=True,
        )
    assert not (tmp_path / "out" / "mismatch1.pptx").exists()
    assert not (tmp_path / "out" / "mismatch2.pptx").exists()

    out = tmp_path / "out" / "single.pptx"
    report = transform_deck(src, out, plan=opt_plan, preserve_theme_shapes=True)
    assert report.coverage["preserved"] == 1
    assert report.coverage["unsupported"] == 0
    rebuilt = extract_deck(out, preserve_theme_shapes=True)
    element = rebuilt.all_elements()[0]
    assert element.kind == "autoshape"
    assert element.theme_style_xml is not None
    assert element.fill_in_style is True
    assert element.line_in_style is True

    loaded = plan_from_dict(json.loads(opt_plan.to_json()))
    assert loaded.preserve_theme_shapes is True
    payload = json.loads(default_plan.to_json())
    payload["preserve_theme_shapes"] = "yes"
    with pytest.raises(ValueError, match="preserve_theme_shapes"):
        plan_from_dict(payload)


def test_cli_opt_in_flags_for_plan_transform_and_diagnose(
    tmp_path: Path, capsys
) -> None:
    src = _pstyle_only_source(tmp_path)
    legacy_plan_path = tmp_path / "out" / "legacy.json"
    assert (
        cli.main(["refine", "plan", str(src), "--out", str(legacy_plan_path)]) == 0
    )
    capsys.readouterr()
    legacy = json.loads(legacy_plan_path.read_text(encoding="utf-8"))
    assert legacy["unsupported"] == ["p1:s1"]
    assert "preserve_theme_shapes" not in legacy

    opt_plan_path = tmp_path / "out" / "opt.json"
    assert (
        cli.main(
            [
                "refine",
                "plan",
                str(src),
                "--preserve-theme-shapes",
                "--out",
                str(opt_plan_path),
            ]
        )
        == 0
    )
    capsys.readouterr()
    opt = json.loads(opt_plan_path.read_text(encoding="utf-8"))
    assert opt["preserve_theme_shapes"] is True
    assert opt["unsupported"] == []

    out_dir = tmp_path / "deliver"
    assert (
        cli.main(
            [
                "refine",
                "transform",
                str(src),
                "--preserve-theme-shapes",
                "--out-dir",
                str(out_dir),
            ]
        )
        == 0
    )
    captured = capsys.readouterr()
    assert "preserved 1/1" in captured.out
    report = json.loads((out_dir / "report.json").read_text(encoding="utf-8"))
    assert report["coverage"]["preserved"] == 1
    assert report["coverage"]["unsupported"] == 0
    assert validate_pptx_package(out_dir / "optimized.pptx").ok
    rebuilt = extract_deck(out_dir / "optimized.pptx", preserve_theme_shapes=True)
    assert rebuilt.all_elements()[0].kind == "autoshape"

    diag_legacy = tmp_path / "out" / "diag_legacy.json"
    assert (
        cli.main(
            [
                "refine",
                "diagnose",
                str(src),
                "--report",
                str(diag_legacy),
            ]
        )
        == 0
    )
    capsys.readouterr()
    legacy_codes = {
        finding["code"]
        for finding in json.loads(diag_legacy.read_text(encoding="utf-8"))["findings"]
    }
    assert "RD002" in legacy_codes

    diag_opt = tmp_path / "out" / "diag_opt.json"
    assert (
        cli.main(
            [
                "refine",
                "diagnose",
                str(src),
                "--preserve-theme-shapes",
                "--report",
                str(diag_opt),
            ]
        )
        == 0
    )
    capsys.readouterr()
    opt_codes = {
        finding["code"]
        for finding in json.loads(diag_opt.read_text(encoding="utf-8"))["findings"]
    }
    assert "RD002" not in opt_codes

    refine_cli_plan = tmp_path / "out" / "refine_cli_plan.json"
    assert (
        refine_cli.main(
            [
                "plan",
                str(src),
                "--preserve-theme-shapes",
                "--out",
                str(refine_cli_plan),
            ]
        )
        == 0
    )
    capsys.readouterr()
    assert (
        json.loads(refine_cli_plan.read_text(encoding="utf-8"))["preserve_theme_shapes"]
        is True
    )
    refine_out = tmp_path / "out" / "refine_cli_out.pptx"
    assert (
        refine_cli.main(
            [
                "transform",
                str(src),
                "--preserve-theme-shapes",
                "--out",
                str(refine_out),
            ]
        )
        == 0
    )
    capsys.readouterr()
    assert validate_pptx_package(refine_out).ok
