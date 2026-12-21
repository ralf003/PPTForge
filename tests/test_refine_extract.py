"""RF-002 regression: content IR extraction from existing PPTX without mutation."""

from __future__ import annotations

import hashlib
import json
from pathlib import Path

import pytest
from PIL import Image
from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.dml.color import RGBColor
from pptx.enum.chart import XL_CHART_TYPE
from pptx.enum.shapes import MSO_SHAPE
from pptx.util import Inches, Pt

from pptforge.refine.extract import extract_deck
from pptforge.refine.ir import ContentIR


def _rich_source(tmp_path: Path) -> Path:
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    slide = prs.slides.add_slide(prs.slide_layouts[6])

    box = slide.shapes.add_textbox(Inches(1), Inches(0.8), Inches(8), Inches(1))
    para = box.text_frame.paragraphs[0]
    run = para.add_run()
    run.text = "原始标题"
    run.font.bold = True
    run.font.size = Pt(28)
    run.font.name = "Microsoft YaHei"
    run.font.color.rgb = RGBColor.from_string("0B1F3A")
    para2 = box.text_frame.add_paragraph()
    para2.level = 1
    para2.add_run().text = "第二段"

    table = slide.shapes.add_table(2, 2, Inches(1), Inches(2), Inches(5), Inches(1.4)).table
    table.cell(0, 0).text = "指标"
    table.cell(0, 1).text = "值"
    table.cell(1, 0).text = "成功率"
    table.cell(1, 1).text = "68%"

    chart_data = CategoryChartData()
    chart_data.categories = ["Q1", "Q2"]
    chart_data.add_series("改造前", [12, 18])
    chart_data.add_series("改造后", [20, 36])
    chart = slide.shapes.add_chart(
        XL_CHART_TYPE.COLUMN_CLUSTERED,
        Inches(7),
        Inches(2),
        Inches(4),
        Inches(3),
        chart_data,
    ).chart
    chart.has_title = True
    chart.chart_title.text_frame.text = "季度趋势"

    img = tmp_path / "pic.png"
    Image.new("RGB", (120, 80), (30, 90, 150)).save(img)
    pic = slide.shapes.add_picture(str(img), Inches(1), Inches(4), width=Inches(2))
    pic._element.nvPicPr.cNvPr.set("descr", "示例图片")

    group = slide.shapes.add_group_shape()
    gbox = group.shapes.add_textbox(Inches(4), Inches(4), Inches(2), Inches(0.5))
    gbox.text_frame.text = "组内文本"

    decorative = slide.shapes.add_shape(
        MSO_SHAPE.OVAL, Inches(11), Inches(0.5), Inches(0.5), Inches(0.5)
    )
    decorative.name = "装饰圆"
    slide.notes_slide.notes_text_frame.text = "演讲者备注内容"

    second = prs.slides.add_slide(prs.slide_layouts[6])
    for idx in range(4):
        second.shapes.add_textbox(
            Inches(1), Inches(1 + idx), Inches(5), Inches(0.6)
        ).text_frame.text = f"第二页要点{idx + 1}"
    out = tmp_path / "rich.pptx"
    prs.save(str(out))
    return out


def test_extract_rich_deck(tmp_path: Path) -> None:
    src = _rich_source(tmp_path)
    before = hashlib.sha256(src.read_bytes()).hexdigest()
    ir = extract_deck(src)
    after = hashlib.sha256(src.read_bytes()).hexdigest()
    assert before == after
    assert isinstance(ir, ContentIR)
    assert ir.source_sha256 == before
    assert ir.slide_width_in == pytest.approx(13.333, abs=0.01)
    assert ir.slide_height_in == pytest.approx(7.5, abs=0.01)
    assert len(ir.slides) == 2
    assert ir.slides[0].role_hint == "cover"
    assert ir.slides[1].role_hint == "content"
    assert ir.slides[0].notes == "演讲者备注内容"

    elements = ir.slides[0].elements
    kinds = {element.kind for element in elements}
    assert {"text", "table", "chart", "picture", "group", "other"} <= kinds
    flat = ir.all_elements()
    ids = [element.id for element in flat]
    assert len(ids) == len(set(ids))
    assert ids[0] == "p1:s1"

    text = next(element for element in elements if element.kind == "text")
    assert text.paragraphs[0].text == "原始标题"
    assert text.paragraphs[0].runs[0].bold is True
    assert text.paragraphs[0].runs[0].size_pt == pytest.approx(28.0)
    assert text.paragraphs[0].runs[0].font_name == "Microsoft YaHei"
    assert text.paragraphs[0].runs[0].color_hex == "0B1F3A"
    assert text.paragraphs[1].level == 1

    table = next(element for element in elements if element.kind == "table")
    assert table.table_rows == [["指标", "值"], ["成功率", "68%"]]

    chart = next(element for element in elements if element.kind == "chart")
    assert chart.chart_type and "COLUMN" in chart.chart_type.upper()
    assert chart.chart_title == "季度趋势"
    assert chart.chart_categories == ["Q1", "Q2"]
    assert [(s.label, s.values) for s in chart.chart_series] == [
        ("改造前", [12.0, 18.0]),
        ("改造后", [20.0, 36.0]),
    ]

    picture = next(element for element in elements if element.kind == "picture")
    assert picture.media_part == "ppt/media/image1.png"
    assert picture.media_sha256 is not None
    assert picture.alt_text == "示例图片"
    assert any(asset.part_name == picture.media_part for asset in ir.media)

    group = next(element for element in elements if element.kind == "group")
    assert len(group.children) == 1
    assert group.children[0].all_text() == "组内文本"
    other = next(element for element in elements if element.kind == "other")
    assert other.unsupported_reason
    assert ir.validate() == []


def test_extract_is_deterministic_and_json_serializable(tmp_path: Path) -> None:
    src = _rich_source(tmp_path)
    first = extract_deck(src)
    second = extract_deck(src)
    assert first.to_dict() == second.to_dict()
    payload = json.loads(first.to_json())
    assert payload["schema_version"] == 1
    assert len(payload["slides"]) == 2
    assert payload["slides"][0]["elements"][0]["id"] == "p1:s1"


def test_extract_errors(tmp_path: Path) -> None:
    with pytest.raises(FileNotFoundError):
        extract_deck(tmp_path / "missing.pptx")
    bad = tmp_path / "bad.pptx"
    bad.write_bytes(b"not a pptx")
    with pytest.raises(ValueError):
        extract_deck(bad)


def test_extract_generated_deck_notes(tmp_path: Path) -> None:
    from pptforge.engine.renderer import render_deck
    from pptforge.models import Deck, Item, Page

    deck = Deck(
        title="extract",
        pages=[
            Page(role="cover", title="封面", note="封面备注"),
            Page(
                role="content",
                skeleton="track",
                title="内容",
                items=[Item(name="要点", desc="说明", value="12%")],
                note="内容备注",
            ),
        ],
    )
    src = render_deck(deck, tmp_path / "generated.pptx")
    ir = extract_deck(src)
    assert len(ir.slides) == 2
    assert ir.slides[0].notes == "封面备注"
    assert ir.slides[1].notes == "内容备注"
    assert any("内容" in element.all_text() for element in ir.all_elements())
