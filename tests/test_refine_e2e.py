"""RF-010: end-to-end Refine v1 golden scenarios (verbatim/normalize, gates, preview)."""

from __future__ import annotations

import hashlib
import json
import shutil
import zipfile
from pathlib import Path

import pytest
from PIL import Image
from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.dml.color import RGBColor
from pptx.enum.chart import XL_CHART_TYPE
from pptx.enum.shapes import MSO_SHAPE, MSO_SHAPE_TYPE
from pptx.util import Inches, Pt

from pptforge import cli
from pptforge.gates.checks import run_gates
from pptforge.gates.ooxml import validate_pptx_package
from pptforge.gates.visual import run_visual_gates
from pptforge.refine.diagnose import diagnose_file
from pptforge.refine.extract import extract_deck
from pptforge.refine.normalize import normalize_ir
from pptforge.refine.ooxml import list_layouts
from pptforge.refine.plan import plan_deck
from pptforge.refine.transform import transform_deck


def _sha(path: Path) -> str:
    return hashlib.sha256(path.read_bytes()).hexdigest()


def _theme_bytes(path: Path) -> bytes:
    with zipfile.ZipFile(path) as zf:
        return zf.read("ppt/theme/theme1.xml")


def _text(slide, left, top, width, height, text, *, size, color="0B1F3A"):
    box = slide.shapes.add_textbox(Inches(left), Inches(top), Inches(width), Inches(height))
    run = box.text_frame.paragraphs[0].add_run()
    run.text = text
    run.font.name = "Microsoft YaHei"
    run.font.size = Pt(size)
    run.font.color.rgb = RGBColor.from_string(color)
    return box


def _rich_source(tmp_path: Path) -> Path:
    image_path = tmp_path / "photo.png"
    Image.new("RGB", (160, 100), (30, 90, 150)).save(image_path)
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)

    first = prs.slides.add_slide(prs.slide_layouts[6])
    _text(first, 1.0, 0.6, 8.0, 1.0, "季度复盘", size=32)
    table = first.shapes.add_table(
        4, 3, Inches(1.0), Inches(1.8), Inches(11.5), Inches(4.9)
    ).table
    rows = [
        ["指标", "改造前", "改造后"],
        ["成功率", "68%", "92%"],
        ["时延", "120ms", "45ms"],
        ["成本", "100", "72"],
    ]
    for ri, row in enumerate(rows):
        for ci, value in enumerate(row):
            table.cell(ri, ci).text = value
    first.notes_slide.notes_text_frame.text = "第一页备注"

    second = prs.slides.add_slide(prs.slide_layouts[6])
    _text(second, 1.0, 0.6, 8.0, 1.0, "趋势对比", size=32)
    chart_data = CategoryChartData()
    chart_data.categories = ["Q1", "Q2", "Q3"]
    chart_data.add_series("改造前", [12, 18, 20])
    chart_data.add_series("改造后", [20, 30, 38])
    chart = second.shapes.add_chart(
        XL_CHART_TYPE.COLUMN_CLUSTERED,
        Inches(1.0),
        Inches(1.8),
        Inches(6.3),
        Inches(4.9),
        chart_data,
    ).chart
    chart.has_title = True
    chart.chart_title.text_frame.text = "季度趋势"
    second.shapes.add_picture(
        str(image_path), Inches(7.7), Inches(1.8), Inches(4.8), Inches(3.0)
    )
    _text(second, 7.7, 5.1, 4.8, 1.2, "要点：持续增长", size=20)
    oval = second.shapes.add_shape(
        MSO_SHAPE.OVAL, Inches(12.2), Inches(6.8), Inches(0.5), Inches(0.5)
    )
    oval.name = "装饰圆"
    second.notes_slide.notes_text_frame.text = "第二页备注"

    out = tmp_path / "source.pptx"
    prs.save(str(out))
    return out


def _template(tmp_path: Path) -> Path:
    path = tmp_path / "template.pptx"
    Presentation().save(str(path))
    return path


def test_e2e_verbatim_cli_delivery_and_gates(tmp_path: Path, capsys) -> None:
    src = _rich_source(tmp_path)
    before = _sha(src)
    out_dir = tmp_path / "deliver"
    rc = cli.main(["refine", "transform", str(src), "--out-dir", str(out_dir)])
    assert rc == 0
    assert "refine transform 完成" in capsys.readouterr().out
    optimized = out_dir / "optimized.pptx"
    report = json.loads((out_dir / "report.json").read_text(encoding="utf-8"))
    content_map = json.loads((out_dir / "content-map.json").read_text(encoding="utf-8"))
    assert _sha(src) == before
    assert optimized.is_file()
    assert report["template_origin"] == "source"
    assert report["slides_written"] == 2
    assert report["notes_migrated"] == 2
    assert report["media_reused"] == 1
    coverage = report["coverage"]
    assert coverage["total"] == len(content_map["mappings"])
    assert (
        coverage["preserved"]
        + coverage["unsupported"]
        + coverage["needs_user"]
        == coverage["total"]
    )
    assert coverage["unsupported"] == 1
    assert content_map["coverage"] == coverage
    assert content_map["source_sha256"] == before
    assert report["unsupported"] and len(report["unsupported"]) == 1

    ir = extract_deck(src)
    source_ids = [element.id for element in ir.all_elements()]
    assert [m["source_id"] for m in content_map["mappings"]] == source_ids

    assert validate_pptx_package(optimized).ok
    prs = Presentation(str(optimized))
    assert run_gates(prs).ok
    assert len(prs.slides) == 2
    assert len(list_layouts(prs)) >= 11
    assert _theme_bytes(optimized) == _theme_bytes(src)
    first, second = prs.slides[0], prs.slides[1]
    assert first.has_notes_slide
    assert first.notes_slide.notes_text_frame.text == "第一页备注"
    assert second.notes_slide.notes_text_frame.text == "第二页备注"
    assert any(getattr(shape, "has_table", False) for shape in first.shapes)
    assert any(getattr(shape, "has_chart", False) for shape in second.shapes)
    chart_shape = next(
        shape for shape in second.shapes if getattr(shape, "has_chart", False)
    )
    assert chart_shape.chart.chart_title.text_frame.text == "季度趋势"
    picture = next(
        shape
        for shape in second.shapes
        if shape.shape_type == MSO_SHAPE_TYPE.PICTURE
    )
    assert picture.width > 0 and picture.height > 0


def test_e2e_template_priority_and_uniform_scaling(tmp_path: Path) -> None:
    src = _rich_source(tmp_path)
    tpl = _template(tmp_path)
    out = tmp_path / "out" / "templated.pptx"
    report = transform_deck(src, out, template=tpl)
    assert report.template_origin == "template"
    assert report.template_path == str(tpl.resolve())
    assert report.notes_migrated == 2
    assert validate_pptx_package(out).ok
    prs = Presentation(str(out))
    assert run_gates(prs).ok
    assert prs.slide_width == Presentation(str(tpl)).slide_width
    assert _theme_bytes(out) == _theme_bytes(tpl)

    # 16:9 -> 4:3: scale=0.75, vertical offset 0.9375in (uniform, centered)
    title = next(
        shape
        for shape in prs.slides[0].shapes
        if shape.has_text_frame and shape.text_frame.text == "季度复盘"
    )
    assert title.left == pytest.approx(Inches(0.75), abs=Inches(0.05))
    assert title.top == pytest.approx(Inches(1.3875), abs=Inches(0.05))
    assert title.width == pytest.approx(Inches(6.0), abs=Inches(0.05))
    assert title.height == pytest.approx(Inches(0.75), abs=Inches(0.05))
    picture = next(
        shape
        for shape in prs.slides[1].shapes
        if shape.shape_type == MSO_SHAPE_TYPE.PICTURE
    )
    assert picture.width == pytest.approx(Inches(3.6), abs=Inches(0.05))
    assert picture.height == pytest.approx(Inches(2.25), abs=Inches(0.05))
    assert pytest.approx(160 / 100, rel=0.02) == picture.width / picture.height


def test_e2e_split_page_covers_all_source_text(tmp_path: Path) -> None:
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    long_text = "这是一段明显超出文本框容量的长文本内容" * 3
    _text(slide, 1, 1, 2.0, 0.4, long_text, size=20)
    _text(slide, 1, 2.2, 4, 0.8, "第二页内容", size=18)
    slide.notes_slide.notes_text_frame.text = "拆分页备注"
    src = tmp_path / "split.pptx"
    prs.save(str(src))
    before = _sha(src)

    plan = plan_deck(src)
    assert plan.pages[0].action == "split"
    assert plan.pages[0].target_pages == [1, 2]
    out = tmp_path / "out" / "split_out.pptx"
    report = transform_deck(src, out, plan=plan)
    assert report.slides_written == 2
    assert report.coverage["preserved"] == 2
    assert _sha(src) == before
    prs_out = Presentation(str(out))
    assert len(prs_out.slides) == 2
    first_text = "\n".join(
        shape.text_frame.text for shape in prs_out.slides[0].shapes if shape.has_text_frame
    )
    second_text = "\n".join(
        shape.text_frame.text for shape in prs_out.slides[1].shapes if shape.has_text_frame
    )
    assert long_text in first_text
    assert "第二页内容" in second_text
    assert prs_out.slides[0].notes_slide.notes_text_frame.text == "拆分页备注"
    assert not prs_out.slides[1].has_notes_slide


def test_e2e_normalize_needs_confirmation_and_protects(tmp_path: Path) -> None:
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    _text(slide, 1, 1, 8, 0.8, "  季度复盘。  ", size=28)
    _text(slide, 1, 2.2, 8, 0.8, "结论，，要点", size=20)
    _text(slide, 1, 3.4, 8, 0.8, "  增长 12.5% ，引用：“原样，，不改！”和 AI  Agent  ", size=20)
    src = tmp_path / "normalize_src.pptx"
    prs.save(str(src))
    before = _sha(src)
    ir = extract_deck(src)
    snapshot = ir.to_json()

    report = normalize_ir(ir, protected_terms=("AI  Agent",), confirm=False)
    assert report.status == "needs_confirmation"
    assert report.confirmed is False
    assert ir.to_json() == snapshot
    assert _sha(src) == before
    by_text = {change.before: change for change in report.changes}
    assert by_text["  季度复盘。  "].after == "季度复盘"
    assert by_text["  季度复盘。  "].rules == ["whitespace", "title_style"]
    assert by_text["结论，，要点"].after == "结论，要点"
    protected = by_text["  增长 12.5% ，引用：“原样，，不改！”和 AI  Agent  "]
    assert protected.after == "增长 12.5%，引用：“原样，，不改！”和 AI  Agent"
    assert " “原样，，不改！”" not in protected.after
    assert "AI  Agent" in protected.after

    confirmed = normalize_ir(ir, protected_terms=("AI  Agent",), confirm=True)
    assert confirmed.status == "confirmed"
    assert confirmed.confirmed is True
    assert all(change.confirmed for change in confirmed.changes)


def test_e2e_render_preview_and_visual_gates_or_explicit_exit(
    tmp_path: Path, capsys
) -> None:
    src = _rich_source(tmp_path)
    out_dir = tmp_path / "deliver_preview"
    rc = cli.main(
        ["refine", "transform", str(src), "--out-dir", str(out_dir), "--preview"]
    )
    renderer = shutil.which("soffice") is not None and shutil.which("pdftoppm") is not None
    if not renderer:
        assert rc == 2
        assert "错误" in capsys.readouterr().err
        assert not (out_dir / "optimized.pptx").exists()
        return
    assert rc == 0
    before_pngs = sorted((out_dir / "preview-before").glob("*.png"))
    after_pngs = sorted((out_dir / "preview-after").glob("*.png"))
    assert len(before_pngs) == 2 and len(after_pngs) == 2
    after_gate = run_visual_gates(after_pngs, roles=["content", "content"])
    assert after_gate.ok, after_gate.issues


def test_e2e_failure_paths_leave_no_partial_delivery(tmp_path: Path, capsys) -> None:
    src = _rich_source(tmp_path)
    before = _sha(src)
    out_dir = tmp_path / "bad_deliver"
    rc = cli.main(
        [
            "refine",
            "transform",
            str(src),
            "--out-dir",
            str(out_dir),
            "--template",
            str(tmp_path / "missing-tpl.pptx"),
        ]
    )
    assert rc == 2
    assert "错误" in capsys.readouterr().err
    assert not (out_dir / "optimized.pptx").exists()
    assert _sha(src) == before

    single = tmp_path / "single_overflow.pptx"
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    _text(slide, 1, 1, 2.0, 0.4, "这是一段明显超出文本框容量的长文本内容" * 3, size=20)
    prs.save(str(single))
    single_before = _sha(single)
    out2 = tmp_path / "single_out"
    rc2 = cli.main(["refine", "transform", str(single), "--out-dir", str(out2)])
    assert rc2 == 2
    assert "错误" in capsys.readouterr().err
    assert not (out2 / "optimized.pptx").exists()
    assert _sha(single) == single_before

    diag = diagnose_file(src)
    assert diag.slide_count == 2
    assert diag.source_sha256 == before
    plan = plan_deck(src)
    assert len(plan.pages) == 2
    assert plan.pages[0].layout_name is not None
