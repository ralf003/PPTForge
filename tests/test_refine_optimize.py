"""RF-021 regression: opt-in optimize strategy redesigns messy text slides via track."""

from __future__ import annotations

import hashlib
import json
from copy import deepcopy
from pathlib import Path

import pytest
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.dml import MSO_FILL_TYPE
from pptx.util import Inches, Pt

from pptforge import cli
from pptforge.gates.checks import run_gates
from pptforge.gates.ooxml import validate_pptx_package
from pptforge.refine import cli as refine_cli
from pptforge.refine.extract import extract_deck
from pptforge.refine.optimize import build_optimized_page, theme_from_profile
from pptforge.refine.plan import plan_deck
from pptforge.refine.transform import transform_deck
from pptforge.theme import Palette


def _sha(path: Path) -> str:
    return hashlib.sha256(path.read_bytes()).hexdigest()


def _text(
    slide,
    left: float,
    top: float,
    width: float,
    height: float,
    text: str,
    *,
    font: str = "Arial",
    size: float = 10,
) -> None:
    box = slide.shapes.add_textbox(
        Inches(left), Inches(top), Inches(width), Inches(height)
    )
    run = box.text_frame.paragraphs[0].add_run()
    run.text = text
    run.font.name = font
    run.font.size = Pt(size)
    run.font.color.rgb = RGBColor.from_string("1F2937")


def _ugly_source(tmp_path: Path) -> Path:
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    cover = prs.slides.add_slide(prs.slide_layouts[6])
    _text(
        cover,
        1.0,
        2.5,
        8.0,
        1.0,
        "封面标题",
        font="Microsoft YaHei",
        size=28,
    )
    content = prs.slides.add_slide(prs.slide_layouts[6])
    _text(
        content,
        5.0,
        0.1,
        5.0,
        0.6,
        "季度复盘",
        font="Arial",
        size=16,
    )
    _text(
        content,
        0.2,
        2.0,
        2.0,
        0.4,
        "增长 12.5%",
        font="Arial",
        size=10,
    )
    _text(
        content,
        3.0,
        2.4,
        3.8,
        0.4,
        '成本下降 8%，引用 "原文" 保持',
        font="Arial",
        size=10,
    )
    _text(
        content,
        0.2,
        5.8,
        3.5,
        0.4,
        "交付周期缩短 30%",
        font="Arial",
        size=10,
    )
    _text(
        content,
        3.5,
        6.0,
        3.5,
        0.4,
        "客户满意度 96%",
        font="Arial",
        size=10,
    )
    content.notes_slide.notes_text_frame.text = "优化备注"
    summary = prs.slides.add_slide(prs.slide_layouts[6])
    _text(
        summary,
        1.0,
        2.5,
        8.0,
        1.0,
        "总结论",
        font="Microsoft YaHei",
        size=22,
    )
    path = tmp_path / "ugly.pptx"
    prs.save(str(path))
    return path


def test_plan_optimize_redesign_and_preserve_compat(tmp_path: Path) -> None:
    src = _ugly_source(tmp_path)
    before = _sha(src)

    default_plan = plan_deck(src)
    assert default_plan.pages[1].action == "layout"
    assert all(item.action == "preserve" for item in default_plan.pages[1].elements)
    default_payload = json.loads(default_plan.to_json())
    assert "strategy" not in default_payload
    assert "optimized_page" not in default_payload["pages"][1]

    plan = plan_deck(src, strategy="optimize")
    page = plan.pages[1]
    assert page.action == "redesign"
    assert page.skeleton == "track"
    assert page.needs_user == []
    assert page.optimized_page is not None
    assert page.optimized_page["title"] == "季度复盘"
    assert page.optimized_page["items"] == [
        {"name": "增长 12.5%", "desc": None},
        {"name": '成本下降 8%，引用 "原文" 保持', "desc": None},
        {"name": "交付周期缩短 30%", "desc": None},
    ]
    assert page.optimized_page["claim"] == "客户满意度 96%"
    assert page.optimized_page["roles"] == {
        "p2:s1": "title",
        "p2:s2": "track",
        "p2:s3": "track",
        "p2:s4": "track",
        "p2:s5": "claim",
    }
    assert all(item.action == "redesign" for item in page.elements)
    assert all(item.target_page == 2 for item in page.elements)
    assert all("骨架重排" in item.reason for item in page.elements)
    assert plan.pages[0].action == "layout"
    assert plan.pages[2].action == "layout"
    payload = json.loads(plan.to_json())
    assert payload["strategy"] == "optimize"
    assert payload["pages"][1]["optimized_page"]["skeleton"] == "track"
    payload["pages"][1]["optimized_page"]["items"][0]["name"] = "篡改"
    assert plan.pages[1].optimized_page["items"][0]["name"] == "增长 12.5%"
    assert plan.to_json() == plan_deck(src, strategy="optimize").to_json()
    assert _sha(src) == before
    with pytest.raises(ValueError, match="不支持的优化策略"):
        plan_deck(src, strategy="bad")
    with pytest.raises(ValueError, match="optimize 策略目前仅支持 verbatim"):
        plan_deck(src, content_mode="normalize", strategy="optimize")


def test_transform_optimize_redesign_render_and_report(tmp_path: Path) -> None:
    src = _ugly_source(tmp_path)
    before = _sha(src)
    plan = plan_deck(src, strategy="optimize")
    out = tmp_path / "out" / "optimized.pptx"
    report = transform_deck(src, out, plan=plan, strategy="optimize")

    assert report.slides_written == 3
    assert report.coverage == {
        "total": 7,
        "preserved": 7,
        "unsupported": 0,
        "needs_user": 0,
    }
    assert report.notes_migrated == 1
    redesign_mappings = [m for m in report.mappings if m.source_page == 2]
    assert len(redesign_mappings) == 5
    assert all(m.status == "preserved" for m in redesign_mappings)
    assert all("骨架重排" in m.note for m in redesign_mappings)
    assert any("标题→标题区" in m.note for m in redesign_mappings)
    assert any("末条→结论带" in m.note for m in redesign_mappings)
    assert all(m.target_page == 2 for m in redesign_mappings)
    assert _sha(src) == before
    assert validate_pptx_package(out).ok

    prs = Presentation(str(out))
    assert len(prs.slides) == 3
    assert run_gates(prs).ok
    slide = prs.slides[1]
    texts = [shape.text_frame.text for shape in slide.shapes if shape.has_text_frame]
    assert "季度复盘" in texts
    assert "增长 12.5%" in texts
    assert '成本下降 8%，引用 "原文" 保持' in texts
    assert "交付周期缩短 30%" in texts
    assert any("客户满意度 96%" in text for text in texts)
    assert len(slide.shapes) > 4
    fonts = {
        run.font.name
        for shape in slide.shapes
        if shape.has_text_frame
        for para in shape.text_frame.paragraphs
        for run in para.runs
    }
    assert fonts == {"Microsoft YaHei"}
    assert slide.notes_slide.notes_text_frame.text == "优化备注"


def test_transform_optimize_rejects_tampered_spec_and_strategy_mismatch(
    tmp_path: Path,
) -> None:
    src = _ugly_source(tmp_path)
    plan = plan_deck(src, strategy="optimize")
    out = tmp_path / "out" / "tampered.pptx"
    tampered = deepcopy(plan)
    tampered.pages[1].optimized_page["title"] = "篡改标题"
    with pytest.raises(ValueError, match="优化规格与源内容不一致"):
        transform_deck(src, out, plan=tampered, strategy="optimize")
    assert not out.exists()

    with pytest.raises(ValueError, match="策略"):
        transform_deck(src, out, plan=plan)
    assert not out.exists()
    with pytest.raises(ValueError, match="optimize 策略目前仅支持 verbatim"):
        transform_deck(src, out, content_mode="normalize", strategy="optimize")
    assert not out.exists()


def _complex_issue_source(tmp_path: Path) -> Path:
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    cover = prs.slides.add_slide(prs.slide_layouts[6])
    _text(cover, 1, 2, 8, 1, "封面", font="Microsoft YaHei", size=28)
    content = prs.slides.add_slide(prs.slide_layouts[6])
    _text(content, 1, 1, 5, 0.6, "季度复盘", font="Arial", size=12)
    table = content.shapes.add_table(
        2, 2, Inches(1), Inches(2), Inches(5), Inches(1.5)
    ).table
    table.cell(0, 0).text = "指标"
    table.cell(0, 1).text = "值"
    table.cell(1, 0).text = "成功率"
    table.cell(1, 1).text = "68%"
    summary = prs.slides.add_slide(prs.slide_layouts[6])
    _text(summary, 1, 2, 8, 1, "结论", font="Microsoft YaHei", size=22)
    path = tmp_path / "complex.pptx"
    prs.save(str(path))
    return path


def test_optimize_complex_page_falls_back_to_preserve(tmp_path: Path) -> None:
    src = _complex_issue_source(tmp_path)
    plan = plan_deck(src, strategy="optimize")
    page = plan.pages[1]
    assert page.action == "layout"
    assert page.needs_user == []
    assert plan.needs_user == []
    assert any(
        "未应用 optimize 重排" in note["message"] and "非文本对象" in note["message"]
        for note in plan.fallbacks
    )
    out = tmp_path / "out" / "complex.pptx"
    report = transform_deck(src, out, strategy="optimize")
    assert report.coverage["preserved"] == 4
    assert validate_pptx_package(out).ok


def test_optimize_helper_capacity_and_eligible_reasons(tmp_path: Path) -> None:
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    cover = prs.slides.add_slide(prs.slide_layouts[6])
    _text(cover, 1, 2, 8, 1, "封面", font="Microsoft YaHei", size=28)
    content = prs.slides.add_slide(prs.slide_layouts[6])
    _text(content, 1, 1, 5, 0.6, "标题", size=20)
    for idx in range(6):
        _text(content, 1, 2 + idx * 0.6, 5, 0.35, f"条目 {idx}", size=14)
    summary = prs.slides.add_slide(prs.slide_layouts[6])
    _text(summary, 1, 2, 8, 1, "结论", font="Microsoft YaHei", size=22)
    path = tmp_path / "too_many.pptx"
    prs.save(str(path))
    ir = extract_deck(path)
    spec, reason = build_optimized_page(ir.slides[1])
    assert spec is None
    assert "超过 track 容量" in reason

    prs2 = Presentation()
    prs2.slide_width = Inches(13.333)
    prs2.slide_height = Inches(7.5)
    c1 = prs2.slides.add_slide(prs2.slide_layouts[6])
    _text(c1, 1, 2, 8, 1, "封面", font="Microsoft YaHei", size=28)
    c2 = prs2.slides.add_slide(prs2.slide_layouts[6])
    _text(c2, 1, 1, 5, 0.6, "标题", size=20)
    for idx in range(3):
        _text(c2, 1, 2 + idx * 0.7, 5, 0.4, f"条目 {idx}", size=14)
    s2 = prs2.slides.add_slide(prs2.slide_layouts[6])
    _text(s2, 1, 2, 8, 1, "结论", font="Microsoft YaHei", size=22)
    path2 = tmp_path / "too_few.pptx"
    prs2.save(str(path2))
    ir2 = extract_deck(path2)
    spec2, reason2 = build_optimized_page(ir2.slides[1])
    assert spec2 is None
    assert "正文条目不足" in reason2
    plan2 = plan_deck(path2, strategy="optimize")
    assert plan2.pages[1].action == "layout"
    assert plan2.needs_user == []
    assert any(
        "未应用 optimize 重排" in note["message"] and "正文条目不足" in note["message"]
        for note in plan2.fallbacks
    )
    cover_spec, cover_reason = build_optimized_page(ir.slides[0])
    assert cover_spec is None
    assert "content" in cover_reason


def test_cli_strategy_flag_module_and_main(tmp_path: Path, capsys) -> None:
    src = _ugly_source(tmp_path)
    plan_path = tmp_path / "out" / "plan.json"
    rc = cli.main(
        ["refine", "plan", str(src), "--strategy", "optimize", "--out", str(plan_path)]
    )
    assert rc == 0
    capsys.readouterr()
    data = json.loads(plan_path.read_text(encoding="utf-8"))
    assert data["strategy"] == "optimize"
    assert data["pages"][1]["action"] == "redesign"

    out_dir = tmp_path / "out" / "deliver"
    rc = cli.main(
        [
            "refine",
            "transform",
            str(src),
            "--strategy",
            "optimize",
            "--out-dir",
            str(out_dir),
        ]
    )
    captured = capsys.readouterr()
    assert rc == 0
    assert "refine transform 完成" in captured.out
    assert (out_dir / "optimized.pptx").is_file()
    report = json.loads((out_dir / "report.json").read_text(encoding="utf-8"))
    assert any("骨架重排" in m["note"] for m in report["mappings"])

    module_plan = tmp_path / "out" / "module_plan.json"
    rc = refine_cli.main(
        [
            "plan",
            str(src),
            "--strategy",
            "optimize",
            "--out",
            str(module_plan),
        ]
    )
    assert rc == 0
    capsys.readouterr()
    module_data = json.loads(module_plan.read_text(encoding="utf-8"))
    assert module_data["pages"][1]["action"] == "redesign"


def test_theme_from_profile_and_4x3_optimize(tmp_path: Path) -> None:
    from pptforge.refine.optimize import theme_from_profile
    from pptforge.refine.template import TemplateProfile, ThemeProfile

    profile = TemplateProfile(
        origin="template",
        path=None,
        sha256=None,
        slide_width_in=10.0,
        slide_height_in=7.5,
        aspect="4:3",
        master_count=1,
        theme=ThemeProfile(
            source="template",
            colors={
                "dk1": "112233",
                "dk2": "132C4F",
                "lt1": "FFFFFF",
                "lt2": "FAFAFA",
                "accent1": "1450B4",
                "accent2": "22D3EE",
                "accent3": "F59E0B",
                "accent4": "B91C1C",
                "accent5": "DCE6F5",
                "accent6": "D6E4F7",
            },
        ),
    )
    theme = theme_from_profile(profile, 10.0, 7.5)
    assert theme.palette.dark == "112233"
    assert theme.palette.blue == "1450B4"
    assert theme.palette.bg == "FAFAFA"
    assert theme.slide_width_in == 10.0
    assert theme.font_family == "Microsoft YaHei"

    low_contrast = TemplateProfile(
        origin="template",
        path=None,
        sha256=None,
        slide_width_in=10.0,
        slide_height_in=7.5,
        aspect="4:3",
        master_count=1,
        theme=ThemeProfile(
            source="template",
            colors={"lt2": "FAFAFA", "accent1": "AABBCC"},
        ),
    )
    fallback_theme = theme_from_profile(low_contrast, 10.0, 7.5)
    assert fallback_theme.palette.blue == Palette().blue

    dark_profile = TemplateProfile(
        origin="template",
        path=None,
        sha256=None,
        slide_width_in=10.0,
        slide_height_in=7.5,
        aspect="4:3",
        master_count=1,
        theme=ThemeProfile(
            source="template",
            colors={
                "dk1": "FFFFFF",
                "lt1": "000000",
                "lt2": "111111",
                "accent1": "222222",
                "accent2": "333333",
            },
        ),
    )
    dark_theme = theme_from_profile(dark_profile, 10.0, 7.5)
    assert dark_theme.palette.bg == Palette().bg
    assert dark_theme.palette.dark == Palette().dark

    prs = Presentation()
    prs.slide_width = Inches(10)
    prs.slide_height = Inches(7.5)
    cover = prs.slides.add_slide(prs.slide_layouts[6])
    _text(cover, 1, 2, 8, 1, "封面", font="Microsoft YaHei", size=28)
    content = prs.slides.add_slide(prs.slide_layouts[6])
    _text(content, 3, 0.1, 4, 0.5, "核心进展", font="Arial", size=13)
    for idx in range(4):
        _text(content, 0.3, 1.5 + idx * 1.2, 3.5, 0.4, f"要点 {idx + 1}", size=10)
    summary = prs.slides.add_slide(prs.slide_layouts[6])
    _text(summary, 1, 2, 8, 1, "结论", font="Microsoft YaHei", size=22)
    src = tmp_path / "ugly_43.pptx"
    prs.save(str(src))
    plan = plan_deck(src, strategy="optimize")
    assert plan.pages[1].action == "redesign"
    out = tmp_path / "out" / "optimized_43.pptx"
    report = transform_deck(src, out, plan=plan, strategy="optimize")
    assert report.coverage["preserved"] == 7
    assert validate_pptx_package(out).ok
    rebuilt = Presentation(str(out))
    assert rebuilt.slide_width == Inches(10)
    assert run_gates(rebuilt).ok
    from pptforge.refine.template import load_template_profile

    expected_theme = theme_from_profile(load_template_profile(src), 10.0, 7.5)
    for slide in rebuilt.slides:
        for shape in slide.shapes:
            assert shape.left >= 0
            assert shape.top >= 0
            assert shape.left + shape.width <= rebuilt.slide_width + 1000
            assert shape.top + shape.height <= rebuilt.slide_height + 1000
    design_slide = rebuilt.slides[1]
    backdrop = design_slide.shapes[0]
    assert backdrop.width == rebuilt.slide_width
    assert backdrop.height == rebuilt.slide_height
    assert backdrop.fill.type == MSO_FILL_TYPE.SOLID
    assert str(backdrop.fill.fore_color.rgb) == expected_theme.palette.bg


def test_optimize_template_canvas_consistency_and_title_semantics(
    tmp_path: Path,
) -> None:
    src = _ugly_source(tmp_path)
    template = Presentation()
    template.slide_width = Inches(10)
    template.slide_height = Inches(7.5)
    template_path = tmp_path / "template_43.pptx"
    template.save(str(template_path))
    plan = plan_deck(src, template=template_path, strategy="optimize")
    assert plan.pages[1].action == "redesign"
    out = tmp_path / "out" / "templated.pptx"
    report = transform_deck(
        src, out, template=template_path, plan=plan, strategy="optimize"
    )
    assert report.coverage["total"] == 7
    assert report.coverage["preserved"] == 7
    assert validate_pptx_package(out).ok
    rebuilt = Presentation(str(out))
    assert rebuilt.slide_width == Inches(10)
    assert run_gates(rebuilt).ok
    from pptforge.refine.template import load_template_profile

    expected_theme = theme_from_profile(load_template_profile(src), 10.0, 7.5)
    for slide in rebuilt.slides:
        for shape in slide.shapes:
            assert shape.left >= 0
            assert shape.top >= 0
            assert shape.left + shape.width <= rebuilt.slide_width + 1000
            assert shape.top + shape.height <= rebuilt.slide_height + 1000
    design_slide = rebuilt.slides[1]
    backdrop = design_slide.shapes[0]
    assert backdrop.width == rebuilt.slide_width
    assert backdrop.height == rebuilt.slide_height
    assert backdrop.fill.type == MSO_FILL_TYPE.SOLID
    assert str(backdrop.fill.fore_color.rgb) == expected_theme.palette.bg

    prs2 = Presentation()
    prs2.slide_width = Inches(13.333)
    prs2.slide_height = Inches(7.5)
    cover = prs2.slides.add_slide(prs2.slide_layouts[6])
    _text(cover, 1, 2, 8, 1, "封面", font="Microsoft YaHei", size=28)
    content = prs2.slides.add_slide(prs2.slide_layouts[6])
    _text(content, 1, 0.2, 6, 0.5, "小标题", size=13)
    _text(content, 1, 2.0, 3, 0.4, "增长 12.5%", size=10)
    _text(content, 4, 2.0, 3, 0.4, "成本下降 8%", size=10)
    _text(content, 1, 4.0, 3, 0.4, "交付周期缩短 30%", size=10)
    _text(content, 4, 6.0, 3, 0.4, "巨大数字 96%", size=36)
    summary = prs2.slides.add_slide(prs2.slide_layouts[6])
    _text(summary, 1, 2, 8, 1, "结论", font="Microsoft YaHei", size=22)
    path = tmp_path / "semantic.pptx"
    prs2.save(str(path))
    ir = extract_deck(path)
    spec, reason = build_optimized_page(ir.slides[1])
    assert spec is None
    assert "标题字号相对正文无明显优势" in reason


def _boundary_deck(tmp_path: Path, body_count: int, name: str) -> Path:
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    cover = prs.slides.add_slide(prs.slide_layouts[6])
    _text(cover, 1, 2, 8, 1, "封面", font="Microsoft YaHei", size=28)
    content = prs.slides.add_slide(prs.slide_layouts[6])
    _text(content, 6, 0.1, 5, 0.5, "核心进展", size=16)
    for idx in range(body_count):
        _text(
            content,
            0.5 + (idx % 2) * 5,
            1.0 + idx * 0.9,
            3.5,
            0.5,
            f"要点 {idx + 1}",
            size=10,
        )
    summary = prs.slides.add_slide(prs.slide_layouts[6])
    _text(summary, 1, 2, 8, 1, "结论", font="Microsoft YaHei", size=22)
    path = tmp_path / name
    prs.save(str(path))
    return path


def test_optimize_five_six_body_boundary_and_overflow_fallback(tmp_path: Path) -> None:
    five = _boundary_deck(tmp_path, 5, "five.pptx")
    plan = plan_deck(five, strategy="optimize")
    page = plan.pages[1]
    assert page.action == "redesign"
    assert page.needs_user == []
    assert page.optimized_page is not None
    assert len(page.optimized_page["items"]) == 4
    assert page.optimized_page["claim"] == "要点 5"
    out = tmp_path / "out" / "five.pptx"
    report = transform_deck(five, out, plan=plan, strategy="optimize")
    assert report.coverage["preserved"] == 8
    assert validate_pptx_package(out).ok
    assert run_gates(Presentation(str(out))).ok

    six = _boundary_deck(tmp_path, 6, "six.pptx")
    plan_six = plan_deck(six, strategy="optimize")
    page_six = plan_six.pages[1]
    assert page_six.action == "layout"
    assert page_six.needs_user == []
    assert plan_six.needs_user == []
    assert any(
        "未应用 optimize 重排" in note["message"]
        and "超过 track 容量上限" in note["message"]
        for note in plan_six.fallbacks
    )
    out_six = tmp_path / "out" / "six.pptx"
    report_six = transform_deck(six, out_six, strategy="optimize")
    assert report_six.coverage["total"] == 9
    assert report_six.coverage["preserved"] == 9
    assert validate_pptx_package(out_six).ok

    overflow = Presentation()
    overflow.slide_width = Inches(13.333)
    overflow.slide_height = Inches(7.5)
    c = overflow.slides.add_slide(overflow.slide_layouts[6])
    _text(c, 1, 2, 8, 1, "封面", font="Microsoft YaHei", size=28)
    body = overflow.slides.add_slide(overflow.slide_layouts[6])
    _text(
        body,
        1,
        1,
        2.0,
        0.4,
        "这是一段明显超出文本框容量的长文本内容" * 3,
        size=20,
    )
    s = overflow.slides.add_slide(overflow.slide_layouts[6])
    _text(s, 1, 2, 8, 1, "结论", font="Microsoft YaHei", size=22)
    overflow_path = tmp_path / "overflow_content.pptx"
    overflow.save(str(overflow_path))
    plan_overflow = plan_deck(overflow_path, strategy="optimize")
    overflow_page = plan_overflow.pages[1]
    assert overflow_page.action == "layout"
    assert any("仅单个内容元素超容量" in item for item in overflow_page.needs_user)
    assert any("未应用 optimize 重排" in note["message"] for note in plan_overflow.fallbacks)
    with pytest.raises(ValueError, match="需人工确认"):
        transform_deck(
            overflow_path, tmp_path / "out" / "overflow_content.pptx", strategy="optimize"
        )


def test_plan_loader_roundtrip_and_empty_role_mapping(tmp_path: Path) -> None:
    from pptforge.refine.plan import load_plan, plan_from_dict

    src = _ugly_source(tmp_path)
    plan = plan_deck(src, strategy="optimize")
    plan_path = tmp_path / "plan.json"
    plan_path.write_text(plan.to_json(), encoding="utf-8")
    loaded = load_plan(plan_path)
    assert loaded.strategy == "optimize"
    assert loaded.pages[1].action == "redesign"
    assert loaded.pages[1].optimized_page == plan.pages[1].optimized_page
    out = tmp_path / "out" / "loaded.pptx"
    report = transform_deck(src, out, plan=loaded, strategy="optimize")
    assert report.coverage["preserved"] == 7
    assert validate_pptx_package(out).ok

    preserve_payload = json.loads(plan_deck(src).to_json())
    assert plan_from_dict(preserve_payload).strategy == "preserve"
    bad_payload = json.loads(plan_path.read_text(encoding="utf-8"))
    bad_payload["pages"][1]["optimized_page"] = "bad"
    with pytest.raises(ValueError, match="optimized_page"):
        plan_from_dict(bad_payload)
    forged_payload = json.loads(plan_path.read_text(encoding="utf-8"))
    forged_payload.pop("strategy", None)
    with pytest.raises(ValueError, match="strategy"):
        plan_from_dict(forged_payload)


def test_split_plan_loader_roundtrip(tmp_path: Path) -> None:
    from pptforge.refine.plan import load_plan

    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    box = slide.shapes.add_textbox(Inches(1), Inches(1), Inches(4.0), Inches(0.8))
    run = box.text_frame.paragraphs[0].add_run()
    run.text = "".join(f"第{i}句内容。" for i in range(1, 13))
    run.font.name = "Microsoft YaHei"
    run.font.size = Pt(20)
    src = tmp_path / "split_source.pptx"
    prs.save(str(src))
    plan = plan_deck(src, split_text=True)
    assert plan.pages[0].action == "split"
    plan_path = tmp_path / "split_plan.json"
    plan_path.write_text(plan.to_json(), encoding="utf-8")
    loaded = load_plan(plan_path)
    assert loaded.pages[0].elements[0].fragment_parts is not None
    assert all(
        isinstance(part, dict) and "paragraph" in part and "text" in part
        for part in loaded.pages[0].elements[0].fragment_parts
    )
    out = tmp_path / "out" / "split_loaded.pptx"
    report = transform_deck(src, out, plan=loaded)
    assert report.slides_written == len(plan.pages[0].target_pages)
    assert validate_pptx_package(out).ok
