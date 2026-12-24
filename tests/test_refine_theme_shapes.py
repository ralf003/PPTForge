"""RF-023 regression: opt-in native fidelity for p:style theme-styled AUTO_SHAPE."""

from __future__ import annotations

import hashlib
import json
from dataclasses import replace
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
from pptforge.refine.extract import _text_body_meta, extract_deck
from pptforge.refine.ir import _theme_style_problem
from pptforge.refine.plan import plan_deck, plan_from_dict
from pptforge.refine.template import extract_theme
from pptforge.refine.transform import _add_autoshape, transform_deck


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
    refine_diag = tmp_path / "out" / "refine_cli_diag.json"
    assert (
        refine_cli.main(
            [
                "diagnose",
                str(src),
                "--preserve-theme-shapes",
                "--report",
                str(refine_diag),
            ]
        )
        == 0
    )
    capsys.readouterr()
    refine_diag_codes = {
        finding["code"]
        for finding in json.loads(refine_diag.read_text(encoding="utf-8"))[
            "findings"
        ]
    }
    assert "RD002" not in refine_diag_codes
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


def _rich_text_source(tmp_path: Path) -> Path:
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    box = slide.shapes.add_textbox(Inches(1), Inches(1), Inches(5), Inches(1.2))
    box.name = "富文本样例"
    frame = box.text_frame
    frame.vertical_anchor = MSO_ANCHOR.MIDDLE
    frame.margin_left = Inches(0.2)
    frame.margin_right = Inches(0.12)
    frame.margin_top = Inches(0.08)
    frame.margin_bottom = Inches(0.06)
    para = frame.paragraphs[0]
    para.alignment = PP_ALIGN.CENTER
    para.line_spacing = 1.25
    para.space_before = Pt(2)
    para.space_after = Pt(4)
    pPr = para._p.get_or_add_pPr()
    pPr.set("marL", "200025")
    pPr.set("indent", "-200025")
    pPr.append(pPr.makeelement(qn("a:buFont"), {"typeface": "Arial"}))
    pPr.append(pPr.makeelement(qn("a:buChar"), {"char": "▪"}))
    run = para.add_run()
    run.text = "富文本内容 42%"
    run.font.name = "微软雅黑"
    run.font.size = Pt(18)
    run.font.bold = True
    run.font.color.rgb = RGBColor.from_string("1B2B3A")
    path = tmp_path / "rich_text.pptx"
    prs.save(str(path))
    return path


def test_default_preserve_path_keeps_legacy_text_xml(tmp_path: Path) -> None:
    src = _rich_text_source(tmp_path)
    default_out = tmp_path / "out" / "legacy.pptx"
    default_report = transform_deck(src, default_out)
    assert default_report.coverage["preserved"] == 1
    legacy_shape = Presentation(str(default_out)).slides[0].shapes[0]
    legacy_xml = legacy_shape._element
    body_pr = legacy_xml.txBody.bodyPr
    assert body_pr.get("anchor") is None
    assert body_pr.get("lIns") is None
    para_xml = legacy_xml.txBody.find(qn("a:p"))
    assert para_xml is not None
    pPr = para_xml.find(qn("a:pPr"))
    if pPr is not None:
        assert pPr.get("algn") is None
        assert pPr.find(qn("a:buChar")) is None
    run_rPr = para_xml.find(qn("a:r")).find(qn("a:rPr"))
    assert run_rPr.find(qn("a:latin")).get("typeface") == "微软雅黑"
    assert run_rPr.find(qn("a:ea")) is None
    assert run_rPr.find(qn("a:cs")) is None

    opt_out = tmp_path / "out" / "opt.pptx"
    opt_report = transform_deck(src, opt_out, preserve_theme_shapes=True)
    assert opt_report.coverage["preserved"] == 1
    rich_shape = Presentation(str(opt_out)).slides[0].shapes[0]
    rich_xml = rich_shape._element
    body_pr = rich_xml.txBody.bodyPr
    assert body_pr.get("anchor") == "ctr"
    assert int(body_pr.get("lIns")) == round(0.2 * 914400)
    assert int(body_pr.get("rIns")) == round(0.12 * 914400)
    assert int(body_pr.get("tIns")) == round(0.08 * 914400)
    assert int(body_pr.get("bIns")) == round(0.06 * 914400)
    rich_para = rich_xml.txBody.find(qn("a:p"))
    rich_pPr = rich_para.find(qn("a:pPr"))
    assert rich_pPr.get("algn") == "ctr"
    assert rich_pPr.get("marL") == "200025"
    assert rich_pPr.get("indent") == "-200025"
    assert rich_pPr.find(qn("a:buChar")).get("char") == "▪"
    assert rich_pPr.find(qn("a:buFont")).get("typeface") == "Arial"
    assert rich_pPr.find(qn("a:lnSpc")) is not None
    assert rich_pPr.find(qn("a:spcBef")) is not None
    assert rich_pPr.find(qn("a:spcAft")) is not None
    rich_rPr = rich_para.find(qn("a:r")).find(qn("a:rPr"))
    for tag in ("a:latin", "a:ea", "a:cs"):
        assert rich_rPr.find(qn(tag)).get("typeface") == "微软雅黑"

    rebuilt = extract_deck(opt_out, preserve_theme_shapes=True).all_elements()[0]
    assert rebuilt.text_anchor == "ctr"
    assert rebuilt.paragraphs[0].alignment == "ctr"
    assert rebuilt.paragraphs[0].bullet_char == "▪"
    assert rebuilt.paragraphs[0].line_spacing_pct == pytest.approx(125.0)
    assert rebuilt.paragraphs[0].space_before_pt == pytest.approx(2.0)
    assert rebuilt.paragraphs[0].space_after_pt == pytest.approx(4.0)


def _theme_alias_and_bad_color_source(tmp_path: Path) -> Path:
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    alias = slide.shapes.add_shape(
        MSO_SHAPE.RECTANGLE, Inches(1), Inches(1), Inches(2), Inches(1)
    )
    alias.name = "别名主题色块"
    alias.fill.solid()
    alias.fill.fore_color.theme_color = MSO_THEME_COLOR.BACKGROUND_1
    alias.line.color.theme_color = MSO_THEME_COLOR.TEXT_1
    alias.line.width = Pt(1)
    alias.shadow.inherit = False

    bad = slide.shapes.add_shape(
        MSO_SHAPE.OVAL, Inches(4), Inches(1), Inches(1), Inches(1)
    )
    bad.name = "坏颜色"
    bad.fill.solid()
    bad.fill.fore_color.rgb = RGBColor.from_string("FF0000")
    solid = bad._element.spPr.find(qn("a:solidFill"))
    solid[0].set("val", "ZZZZZZ")

    box = slide.shapes.add_textbox(Inches(1), Inches(3), Inches(6), Inches(1))
    box.name = "文字颜色"
    para = box.text_frame.paragraphs[0]
    first = para.add_run()
    first.text = "透明色回退"
    first.font.name = "Microsoft YaHei"
    first.font.size = Pt(18)
    first.font.color.rgb = RGBColor.from_string("1B2B3A")
    first_rPr = first._r.find(qn("a:rPr"))
    first_solid = first_rPr.find(qn("a:solidFill"))
    first_solid[0].append(
        first_solid[0].makeelement(qn("a:alpha"), {"val": "50000"})
    )
    second = para.add_run()
    second.text = "主题文字"
    second.font.name = "Microsoft YaHei"
    second.font.size = Pt(18)
    second.font.color.theme_color = MSO_THEME_COLOR.TEXT_1

    path = tmp_path / "theme_alias_bad.pptx"
    prs.save(str(path))
    return path


def test_scheme_aliases_color_validation_and_text_color_fallback(
    tmp_path: Path,
) -> None:
    src = _theme_alias_and_bad_color_source(tmp_path)
    profile, _ = extract_theme(Presentation(str(src)), "source")
    ir = extract_deck(src, preserve_theme_shapes=True)
    assert ir.validate() == []
    elements = {e.name: e for e in ir.all_elements()}

    alias = elements["别名主题色块"]
    assert alias.kind == "autoshape"
    assert alias.fill_color == profile.colors["lt1"].upper()
    assert alias.line_color == profile.colors["dk1"].upper()
    assert alias.theme_style_xml is not None

    bad = elements["坏颜色"]
    assert bad.kind == "other"
    assert "sRGB" in (bad.unsupported_reason or "")

    text = elements["文字颜色"]
    runs = text.paragraphs[0].runs
    assert runs[0].color_hex == "1B2B3A"
    assert runs[1].color_hex == profile.colors["dk1"].upper()
    assert text.degradation_note is not None
    assert "文本颜色近似重建" in text.degradation_note
    assert "透明度" in text.degradation_note
    out = tmp_path / "out" / "alias_bad.pptx"
    report = transform_deck(src, out, preserve_theme_shapes=True)
    assert validate_pptx_package(out).ok
    mapping = next(
        item
        for item in report.mappings
        if item.source_id == text.id
    )
    assert "文本颜色近似重建" in mapping.note
    rebuilt = extract_deck(out, preserve_theme_shapes=True)
    rebuilt_text = next(e for e in rebuilt.all_elements() if e.name == "文字颜色")
    assert rebuilt_text.paragraphs[0].runs[0].color_hex == "1B2B3A"


def test_style_xml_and_flag_invariants(tmp_path: Path) -> None:
    src = _pstyle_only_source(tmp_path)
    ir = extract_deck(src, preserve_theme_shapes=True)
    theme_element = ir.slides[0].elements[0]
    assert theme_element.theme_style_xml is not None
    assert _theme_style_problem(theme_element.theme_style_xml) is None

    prefix = (
        '<p:style xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" '
        'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">'
    )
    effect_ref = '<a:effectRef idx="0"><a:schemeClr val="accent1"/></a:effectRef>'
    font_ref = '<a:fontRef idx="minor"><a:schemeClr val="lt1"/></a:fontRef>'
    valid_ln = '<a:lnRef idx="1"><a:schemeClr val="accent1"/></a:lnRef>'

    nested = (
        prefix
        + valid_ln
        + '<a:fillRef idx="1"><a:schemeClr val="accent1">'
        '<a:lumMod val="50000"><a:alpha val="50000"/></a:lumMod>'
        '</a:schemeClr></a:fillRef>'
        + effect_ref
        + font_ref
        + "</p:style>"
    )
    assert "颜色变换结构非法" in (_theme_style_problem(nested) or "")
    bad_attr = (
        prefix
        + valid_ln
        + '<a:fillRef idx="1" foo="x"><a:schemeClr val="accent1"/></a:fillRef>'
        + effect_ref
        + font_ref
        + "</p:style>"
    )
    assert "属性非法" in (_theme_style_problem(bad_attr) or "")
    bad_color_attr = (
        prefix
        + valid_ln
        + '<a:fillRef idx="1"><a:schemeClr val="accent1" foo="x"/></a:fillRef>'
        + effect_ref
        + font_ref
        + "</p:style>"
    )
    assert "颜色节点属性非法" in (_theme_style_problem(bad_color_attr) or "")
    missing_ref = prefix + valid_ln + "</p:style>"
    assert "缺少必需引用节点" in (_theme_style_problem(missing_ref) or "")
    reordered = (
        prefix
        + '<a:fillRef idx="1"><a:schemeClr val="accent1"/></a:fillRef>'
        + valid_ln
        + effect_ref
        + font_ref
        + "</p:style>"
    )
    assert "顺序非法" in (_theme_style_problem(reordered) or "")

    broken = replace(theme_element, theme_style_xml=None, fill_in_style=True)
    broken_ir = extract_deck(src, preserve_theme_shapes=True)
    broken_ir.slides[0].elements[0] = broken
    problems = broken_ir.validate()
    assert any("theme_style_xml" in problem for problem in problems)

    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    status, note = _add_autoshape(slide, broken, (1.0, 1.0, 2.0, 1.0), rich_text=True)
    assert status == "needs_user"
    assert "p:style" in note

    anchor_element = replace(theme_element, text_anchor="dist")
    status, note = _add_autoshape(
        slide, anchor_element, (1.0, 1.0, 2.0, 1.0), rich_text=True
    )
    assert status == "preserved"
    anchored = slide.shapes[-1]._element.txBody.bodyPr
    assert anchored.get("anchor") == "dist"

    unsafe_xml = (
        prefix
        + valid_ln
        + '<a:fillRef idx="1"><a:schemeClr val="accent1">'
        '<a:lumMod val="1"><a:alpha val="2"/></a:lumMod>'
        "</a:schemeClr></a:fillRef>"
        + effect_ref
        + font_ref
        + "</p:style>"
    )
    unsafe = replace(theme_element, theme_style_xml=unsafe_xml)
    unsafe_status, unsafe_note = _add_autoshape(
        slide, unsafe, (4.0, 1.0, 2.0, 1.0), rich_text=True
    )
    assert unsafe_status == "needs_user"
    assert "校验失败" in unsafe_note

    class _BrokenBodyPr:
        @property
        def bodyPr(self):
            raise ValueError("missing bodyPr")

    class _BrokenShape:
        class _Element:
            txBody = _BrokenBodyPr()

        _element = _Element()

    assert _text_body_meta(_BrokenShape()) == {}


def _bullet_modes_source(tmp_path: Path) -> Path:
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    box = slide.shapes.add_textbox(Inches(1), Inches(1), Inches(6), Inches(2.4))
    box.name = "项目符号样例"
    frame = box.text_frame
    frame.paragraphs[0].text = "显式无符号"
    for _ in range(2):
        frame.add_paragraph().text = "后续段落"
    first, second, third = frame.paragraphs
    first_pPr = first._p.get_or_add_pPr()
    first.line_spacing = Pt(10.5)
    spc_bef = first_pPr.makeelement(qn("a:spcBef"), {})
    spc_bef.append(first_pPr.makeelement(qn("a:spcPct"), {"val": "20000"}))
    spc_aft = first_pPr.makeelement(qn("a:spcAft"), {})
    spc_aft.append(first_pPr.makeelement(qn("a:spcPct"), {"val": "15000"}))
    first_pPr.append(spc_bef)
    first_pPr.append(spc_aft)
    first_pPr.append(first_pPr.makeelement(qn("a:buNone"), {}))
    second.space_after = Pt(3)
    second_pPr = second._p.get_or_add_pPr()
    second_spc_bef = second_pPr.makeelement(qn("a:spcBef"), {})
    second_spc_bef.append(
        second_pPr.makeelement(qn("a:spcPct"), {"val": "18000"})
    )
    second_pPr.insert(0, second_spc_bef)
    second_pPr.append(
        second_pPr.makeelement(
            qn("a:buAutoNum"), {"type": "arabicPeriod", "start": "3"}
        )
    )
    third_pPr = third._p.get_or_add_pPr()
    third_pPr.append(
        third_pPr.makeelement(qn("a:buFont"), {"typeface": "Arial"})
    )
    third_pPr.append(
        third_pPr.makeelement(qn("a:buChar"), {"char": "▪"})
    )
    path = tmp_path / "bullet_modes.pptx"
    prs.save(str(path))
    return path


def test_bullet_none_and_auto_num_roundtrip(tmp_path: Path) -> None:
    src = _bullet_modes_source(tmp_path)
    ir = extract_deck(src, preserve_theme_shapes=True)
    assert ir.validate() == []
    paras = ir.slides[0].elements[0].paragraphs
    assert paras[0].bullet_none is True
    assert paras[0].bullet_char is None
    assert paras[0].line_spacing_pt == pytest.approx(10.5)
    assert paras[0].space_before_pct == pytest.approx(20.0)
    assert paras[0].space_after_pct == pytest.approx(15.0)
    assert paras[1].bullet_auto_num_type == "arabicPeriod"
    assert paras[1].bullet_auto_num_start == 3
    assert paras[1].space_before_pct == pytest.approx(18.0)
    assert paras[1].space_after_pt == pytest.approx(3.0)
    assert paras[2].bullet_char == "▪"

    out = tmp_path / "out" / "bullets.pptx"
    report = transform_deck(src, out, preserve_theme_shapes=True)
    assert report.coverage["preserved"] == 1
    rebuilt = extract_deck(out, preserve_theme_shapes=True).slides[0].elements[0]
    rebuilt_paras = rebuilt.paragraphs
    assert rebuilt_paras[0].bullet_none is True
    assert rebuilt_paras[0].bullet_char is None
    assert rebuilt_paras[0].line_spacing_pt == pytest.approx(10.5)
    assert rebuilt_paras[0].space_before_pct == pytest.approx(20.0)
    assert rebuilt_paras[0].space_after_pct == pytest.approx(15.0)
    assert rebuilt_paras[1].bullet_auto_num_type == "arabicPeriod"
    assert rebuilt_paras[1].bullet_auto_num_start == 3
    assert rebuilt_paras[1].space_before_pct == pytest.approx(18.0)
    assert rebuilt_paras[1].space_after_pt == pytest.approx(3.0)
    assert rebuilt_paras[2].bullet_char == "▪"
    assert rebuilt_paras[2].bullet_font == "Arial"
    shape_xml = Presentation(str(out)).slides[0].shapes[0]._element
    p_prs = shape_xml.txBody.findall(qn("a:p"))
    first_ppr = p_prs[0].find(qn("a:pPr"))
    assert first_ppr.find(qn("a:buNone")) is not None
    assert first_ppr.find(qn("a:lnSpc")).find(qn("a:spcPts")).get("val") == "1050"
    assert (
        first_ppr.find(qn("a:spcBef")).find(qn("a:spcPct")).get("val")
        == "20000"
    )
    assert (
        first_ppr.find(qn("a:spcAft")).find(qn("a:spcPct")).get("val")
        == "15000"
    )
    second_ppr = p_prs[1].find(qn("a:pPr"))
    second_tags = [child.tag for child in second_ppr]
    assert second_tags.index(qn("a:spcBef")) < second_tags.index(qn("a:spcAft"))
    assert second_ppr.find(qn("a:spcBef")).find(qn("a:spcPct")).get("val") == "18000"
    assert second_ppr.find(qn("a:spcAft")).find(qn("a:spcPts")).get("val") == "300"
    assert second_ppr.find(qn("a:buAutoNum")) is not None
    assert p_prs[2].find(qn("a:pPr")).find(qn("a:buChar")) is not None

    legacy = extract_deck(src)
    assert legacy.slides[0].elements[0].paragraphs[0].bullet_none is False
    assert legacy.slides[0].elements[0].paragraphs[1].bullet_auto_num_type is None


def test_malformed_bullet_styles_record_explicit_degradation(
    tmp_path: Path,
) -> None:
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    box = slide.shapes.add_textbox(Inches(1), Inches(1), Inches(5), Inches(1))
    box.text_frame.paragraphs[0].text = "异常项目符号"
    pPr = box.text_frame.paragraphs[0]._p.get_or_add_pPr()
    bu_clr = pPr.makeelement(qn("a:buClr"), {})
    bu_clr.append(pPr.makeelement(qn("a:schemeClr"), {"val": "noSuchScheme"}))
    pPr.append(bu_clr)
    pPr.append(pPr.makeelement(qn("a:buSzPct"), {"val": "0"}))
    pPr.append(pPr.makeelement(qn("a:buChar"), {"char": ""}))
    second = box.text_frame.add_paragraph()
    second.text = "冲突项目符号"
    second_pPr = second._p.get_or_add_pPr()
    second_pPr.append(second_pPr.makeelement(qn("a:buNone"), {}))
    second_pPr.append(second_pPr.makeelement(qn("a:buChar"), {"char": "▪"}))
    src = tmp_path / "malformed_bullets.pptx"
    prs.save(str(src))

    default_ir = extract_deck(src)
    default_element = default_ir.slides[0].elements[0]
    assert default_element.degradation_note is None
    assert default_element.paragraphs[0].bullet_char is None

    ir = extract_deck(src, preserve_theme_shapes=True)
    element = ir.slides[0].elements[0]
    assert element.degradation_note is not None
    assert "项目符号" in element.degradation_note
    assert "颜色" in element.degradation_note
    assert "大小" in element.degradation_note
    assert "字符" in element.degradation_note
    assert "模式冲突" in element.degradation_note
    assert ir.validate() == []
    conflict = element.paragraphs[1]
    assert conflict.bullet_none is True
    assert conflict.bullet_char is None
