"""RF-006 regression: verbatim controlled rebuild from a RefinePlan."""

from __future__ import annotations

import dataclasses
import hashlib
import json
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

from pptforge.gates.checks import run_gates
from pptforge.gates.ooxml import validate_pptx_package
from pptforge.refine.diagnose import diagnose_ir
from pptforge.refine.extract import extract_deck
from pptforge.refine.ooxml import list_layouts
from pptforge.refine.plan import build_plan, plan_deck
from pptforge.refine.template import load_template_profile
from pptforge.refine.transform import (
    TRANSFORM_SCHEMA_VERSION,
    TransformReport,
    transform_deck,
    write_transform_report,
)


def _sha(path: Path) -> str:
    return hashlib.sha256(path.read_bytes()).hexdigest()


def _text(slide, left, top, width, height, text, *, size, color="0B1F3A"):
    box = slide.shapes.add_textbox(Inches(left), Inches(top), Inches(width), Inches(height))
    run = box.text_frame.paragraphs[0].add_run()
    run.text = text
    run.font.name = "Microsoft YaHei"
    run.font.size = Pt(size)
    run.font.color.rgb = RGBColor.from_string(color)
    return box


def _rich_source(tmp_path: Path) -> Path:
    image_path = tmp_path / "pic.png"
    Image.new("RGB", (120, 80), (30, 90, 150)).save(image_path)
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    first = prs.slides.add_slide(prs.slide_layouts[6])
    _text(first, 1, 1, 8, 1.2, "季度复盘", size=32)
    first.notes_slide.notes_text_frame.text = "第一页备注"

    second = prs.slides.add_slide(prs.slide_layouts[6])
    _text(second, 1, 1, 6, 0.8, "核心结论", size=24)
    table = second.shapes.add_table(2, 2, Inches(1), Inches(2.2), Inches(6), Inches(1.8)).table
    table.cell(0, 0).text = "指标"
    table.cell(0, 1).text = "值"
    table.cell(1, 0).text = "成功率"
    table.cell(1, 1).text = "68%"
    chart_data = CategoryChartData()
    chart_data.categories = ["Q1", "Q2"]
    chart_data.add_series("改造前", [12, 18])
    chart = second.shapes.add_chart(
        XL_CHART_TYPE.COLUMN_CLUSTERED,
        Inches(7.5),
        Inches(2.2),
        Inches(5),
        Inches(3.5),
        chart_data,
    ).chart
    chart.has_title = True
    chart.chart_title.text_frame.text = "季度趋势"
    second.shapes.add_picture(str(image_path), Inches(1), Inches(4.5), Inches(2.4), Inches(1.5))
    oval = second.shapes.add_shape(
        MSO_SHAPE.OVAL, Inches(11), Inches(5.5), Inches(0.6), Inches(0.6)
    )
    oval.name = "装饰圆"
    second.notes_slide.notes_text_frame.text = "第二页备注"
    out = tmp_path / "source.pptx"
    prs.save(str(out))
    return out


def _template(tmp_path: Path) -> Path:
    prs = Presentation()
    prs.save(str(tmp_path / "template.pptx"))
    return tmp_path / "template.pptx"


def _theme_bytes(path: Path) -> bytes:
    with zipfile.ZipFile(path) as zf:
        return zf.read("ppt/theme/theme1.xml")


def test_transform_rebuilds_native_objects_and_reports_coverage(tmp_path: Path) -> None:
    src = _rich_source(tmp_path)
    tpl = _template(tmp_path)
    out = tmp_path / "out" / "optimized.pptx"
    before = _sha(src)
    report = transform_deck(src, out, template=tpl)
    assert isinstance(report, TransformReport)
    assert _sha(src) == before
    assert out.is_file()
    assert report.schema_version == TRANSFORM_SCHEMA_VERSION
    assert report.source_sha256 == before
    assert report.output_path == str(out.resolve())
    assert report.content_mode == "verbatim"
    assert report.template_origin == "template"
    assert report.template_path == str(tpl.resolve())
    assert report.slides_written == 2
    assert report.notes_migrated == 2
    assert report.media_reused == 1

    ir = extract_deck(src)
    source_ids = [element.id for element in ir.all_elements()]
    assert [m.source_id for m in report.mappings] == source_ids
    coverage = report.coverage
    assert coverage["total"] == len(source_ids)
    assert (
        coverage["preserved"] + coverage["unsupported"] + coverage["needs_user"]
        == coverage["total"]
    )
    assert coverage["unsupported"] == 1
    assert coverage["needs_user"] == 0
    assert report.unsupported and len(report.unsupported) == 1
    unsupported = next(m for m in report.mappings if m.status == "unsupported")
    assert unsupported.kind == "other" and unsupported.target_page is None

    assert validate_pptx_package(out).ok
    prs = Presentation(str(out))
    assert run_gates(prs).ok
    assert len(prs.slides) == 2
    # template theme/master/layout inherited
    assert len(list_layouts(prs)) >= 11
    assert _theme_bytes(out) == _theme_bytes(tpl)
    assert prs.slide_width == Presentation(str(tpl)).slide_width

    first, second = prs.slides[0], prs.slides[1]
    first_texts = [shape.text_frame.text for shape in first.shapes if shape.has_text_frame]
    assert "季度复盘" in first_texts
    assert first.has_notes_slide
    assert first.notes_slide.notes_text_frame.text == "第一页备注"

    table_shapes = [shape for shape in second.shapes if getattr(shape, "has_table", False)]
    assert len(table_shapes) == 1
    table = table_shapes[0].table
    assert [[table.cell(r, c).text for c in range(2)] for r in range(2)] == [
        ["指标", "值"],
        ["成功率", "68%"],
    ]
    chart_shapes = [shape for shape in second.shapes if getattr(shape, "has_chart", False)]
    assert len(chart_shapes) == 1
    chart = chart_shapes[0].chart
    assert chart.chart_title.text_frame.text == "季度趋势"
    assert [float(v) for v in chart.series[0].values] == [12.0, 18.0]
    assert chart.series[0].name == "改造前"
    pictures = [shape for shape in second.shapes if shape.shape_type == MSO_SHAPE_TYPE.PICTURE]
    assert len(pictures) == 1
    assert second.notes_slide.notes_text_frame.text == "第二页备注"
    # unsupported oval was not recreated
    assert not any(shape.name == "装饰圆" for shape in second.shapes)


def test_transform_without_template_inherits_source_theme(tmp_path: Path) -> None:
    src = _rich_source(tmp_path)
    out = tmp_path / "out" / "inherited.pptx"
    report = transform_deck(src, out)
    assert report.template_origin == "source"
    assert report.template_path is None
    assert _theme_bytes(out) == _theme_bytes(src)
    prs = Presentation(str(out))
    assert len(list_layouts(prs)) >= 11
    assert run_gates(prs).ok


def test_transform_accepts_plan_and_validates_consistency(tmp_path: Path) -> None:
    src = _rich_source(tmp_path)
    plan = plan_deck(src)
    out = tmp_path / "out" / "from_plan.pptx"
    report = transform_deck(src, out, plan=plan)
    assert report.coverage["total"] == len(plan.pages[0].elements) + len(
        plan.pages[1].elements
    )

    with pytest.raises(ValueError, match="需人工确认"):
        single = tmp_path / "single.pptx"
        prs = Presentation()
        prs.slide_width = Inches(13.333)
        prs.slide_height = Inches(7.5)
        slide = prs.slides.add_slide(prs.slide_layouts[6])
        _text(slide, 1, 1, 2.0, 0.4, "这是一段明显超出文本框容量的长文本内容" * 3, size=20)
        prs.save(str(single))
        transform_deck(single, tmp_path / "out" / "single_out.pptx")

    with pytest.raises(ValueError, match="不一致"):
        transform_deck(single, tmp_path / "out" / "mismatch.pptx", plan=plan)

    with pytest.raises(ValueError, match="仅支持 verbatim"):
        transform_deck(src, tmp_path / "out" / "normalize.pptx", content_mode="normalize")

    with pytest.raises(ValueError, match="不能与源文件相同"):
        transform_deck(src, src)

    with pytest.raises(FileNotFoundError):
        transform_deck(tmp_path / "missing.pptx", tmp_path / "out" / "missing_out.pptx")


def test_transform_report_is_json_serializable(tmp_path: Path) -> None:
    src = _rich_source(tmp_path)
    report = transform_deck(src, tmp_path / "out" / "report.pptx")
    payload = json.loads(report.to_json())
    assert payload["schema_version"] == TRANSFORM_SCHEMA_VERSION
    assert set(payload) >= {
        "source_path",
        "source_sha256",
        "output_path",
        "template_origin",
        "content_mode",
        "slides_written",
        "coverage",
        "unsupported",
        "fallbacks",
        "mappings",
    }
    assert payload["coverage"]["total"] == len(payload["mappings"])
    target = write_transform_report(report, tmp_path / "out" / "transform.json")
    loaded = json.loads(target.read_text(encoding="utf-8"))
    assert loaded == payload
    assert report.to_json() == report.to_json()


def _split_source(tmp_path: Path) -> Path:
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    _text(slide, 1, 1, 2.0, 0.4, "这是一段明显超出文本框容量的长文本内容" * 3, size=20)
    _text(slide, 1, 2.2, 4, 0.8, "第二页内容", size=18)
    slide.notes_slide.notes_text_frame.text = "拆分页备注"
    out = tmp_path / "split.pptx"
    prs.save(str(out))
    return out


def test_transform_executes_planned_split_pages(tmp_path: Path) -> None:
    src = _split_source(tmp_path)
    plan = plan_deck(src)
    page = plan.pages[0]
    assert page.action == "split" and page.target_pages == [1, 2]
    out = tmp_path / "out" / "split_out.pptx"
    report = transform_deck(src, out, plan=plan)
    assert report.slides_written == 2
    assert report.coverage["preserved"] == 2
    assert report.coverage["unsupported"] == 0
    by_id = {m.source_id: m for m in report.mappings}
    assert by_id["p1:s1"].target_page == 1
    assert by_id["p1:s2"].target_page == 2
    prs = Presentation(str(out))
    assert len(prs.slides) == 2
    first_text = "\n".join(
        shape.text_frame.text for shape in prs.slides[0].shapes if shape.has_text_frame
    )
    second_text = "\n".join(
        shape.text_frame.text for shape in prs.slides[1].shapes if shape.has_text_frame
    )
    assert "这是一段明显超出文本框容量的长文本内容" in first_text
    assert "第二页内容" in second_text
    assert prs.slides[0].has_notes_slide
    assert prs.slides[0].notes_slide.notes_text_frame.text == "拆分页备注"
    assert not prs.slides[1].has_notes_slide
    assert report.notes_migrated == 1
    assert validate_pptx_package(out).ok


def test_transform_layout_fallback_records_rd006(tmp_path: Path) -> None:
    src = _rich_source(tmp_path)
    tpl = _template(tmp_path)
    ir = extract_deck(src)
    profile = dataclasses.replace(
        load_template_profile(src, template=tpl), layouts=[]
    )
    plan = build_plan(ir, diagnose_ir(ir), profile)
    assert all(page.layout_name is None for page in plan.pages)
    out = tmp_path / "out" / "fallback.pptx"
    report = transform_deck(src, out, template=tpl, plan=plan)
    assert report.slides_written == 2
    assert report.coverage["preserved"] == 5
    rd006 = [note for note in report.fallbacks if note.get("code") == "RD006"]
    assert any("回退基础版式" in note["message"] for note in rd006)
    prs = Presentation(str(out))
    assert len(prs.slides) == 2
    assert run_gates(prs).ok


def test_refine_cli_transform_and_error_paths(tmp_path: Path, capsys) -> None:
    from pptforge.refine import cli as refine_cli

    src = _rich_source(tmp_path)
    tpl = _template(tmp_path)
    before = _sha(src)
    out = tmp_path / "out" / "cli.pptx"
    report_path = tmp_path / "out" / "transform.json"
    rc = refine_cli.main(
        [
            "transform",
            str(src),
            "--template",
            str(tpl),
            "--out",
            str(out),
            "--report",
            str(report_path),
        ]
    )
    captured = capsys.readouterr()
    assert rc == 0
    assert "transform 完成" in captured.out
    assert out.is_file()
    assert _sha(src) == before
    data = json.loads(report_path.read_text(encoding="utf-8"))
    assert data["coverage"]["total"] == 6
    assert data["coverage"]["preserved"] == 5
    assert data["template_origin"] == "template"

    assert (
        refine_cli.main(["transform", str(tmp_path / "missing.pptx"), "--out", str(out)])
        == 2
    )
    assert "错误" in capsys.readouterr().err
    assert refine_cli.main(["transform", str(src), "--out", str(src)]) == 2
    assert "错误" in capsys.readouterr().err
    assert (
        refine_cli.main(
            [
                "transform",
                str(src),
                "--out",
                str(tmp_path / "x.pptx"),
                "--content-mode",
                "normalize",
            ]
        )
        == 2
    )
    assert "错误" in capsys.readouterr().err
    assert _sha(src) == before

