"""AESTH-007a：旧 PPTX/文档 → STYLE-002 DeckOutline 内容抽取映射回归（无 skip）。"""

from __future__ import annotations

import hashlib
import json
import re
import zipfile
from pathlib import Path
from typing import Any

import pytest
from PIL import Image
from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.enum.chart import XL_CHART_TYPE
from pptx.enum.shapes import MSO_SHAPE
from pptx.util import Inches, Pt

from pptforge.design.content_outline import (
    CONTENT_OUTLINE_SCHEMA_VERSION,
    ContentOutlineResult,
    UnsupportedElement,
    _column_label,
    _format_value,
    _letters,
    _map_chart,
    _map_picture,
    _map_table_rows,
    _pick_title_unit,
    _Report,
    _TextUnit,
    _validate_relative_prefix,
    outline_from_document,
    outline_from_pptx,
)
from pptforge.design.html_template import (
    DeckOutline,
    SlideElement,
    SlideSpec,
    render_html_deck,
)
from pptforge.io.ingest import DocumentContent, ImageRef, Section, Table
from pptforge.refine.ir import ChartSeriesData, SourceElement

STYLES: tuple[str, ...] = ("editorial", "swiss", "technical")


def _add_text_lines(
    slide: Any,
    lines: list[str],
    *,
    left: float,
    top: float,
    width: float,
    height: float,
    size: int,
    bold: bool = False,
) -> Any:
    box = slide.shapes.add_textbox(Inches(left), Inches(top), Inches(width), Inches(height))
    frame = box.text_frame
    frame.word_wrap = True
    for index, line in enumerate(lines):
        paragraph = frame.paragraphs[0] if index == 0 else frame.add_paragraph()
        run = paragraph.add_run()
        run.text = line
        run.font.size = Pt(size)
        run.font.bold = bold
        run.font.name = "Microsoft YaHei"
    return box


def _write_png(path: Path) -> Path:
    Image.new("RGB", (160, 100), (30, 90, 150)).save(path)
    return path


def _build_synthetic_pptx(tmp_path: Path) -> Path:
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    prs.core_properties.title = "城市韧性数据平台"
    prs.core_properties.author = "张三"
    blank = prs.slide_layouts[6]

    cover = prs.slides.add_slide(blank)
    _add_text_lines(
        cover, ["城市韧性数据平台"], left=0.8, top=1.2, width=8.5, height=1.0, size=36, bold=True
    )
    _add_text_lines(cover, ["2026 年度复盘"], left=0.8, top=2.5, width=8.5, height=0.6, size=20)
    _add_text_lines(
        cover,
        ["汇报人：张三", "日期：2026-01"],
        left=0.8,
        top=4.8,
        width=6.0,
        height=1.2,
        size=14,
    )

    content = prs.slides.add_slide(blank)
    _add_text_lines(
        content, ["核心发现"], left=0.8, top=0.6, width=8.5, height=0.8, size=32, bold=True
    )
    _add_text_lines(
        content,
        ["故障响应时间下降 35%", "覆盖 12 个业务域", "API 可用性达到 99.95%"],
        left=0.8,
        top=1.8,
        width=8.5,
        height=2.4,
        size=20,
    )
    picture_path = _write_png(tmp_path / "diagram.png")
    picture = content.shapes.add_picture(
        str(picture_path), Inches(9.6), Inches(1.8), width=Inches(3.0)
    )
    picture._element.nvPicPr.cNvPr.set("descr", "系统架构示意图")
    content.shapes.add_shape(MSO_SHAPE.OVAL, Inches(11.8), Inches(0.4), Inches(0.4), Inches(0.4))
    content.notes_slide.notes_text_frame.text = "口径：统计周期 2026 Q1-Q4"

    key_points = prs.slides.add_slide(blank)
    _add_text_lines(
        key_points, ["关键结论"], left=0.8, top=0.6, width=8.5, height=0.8, size=32, bold=True
    )
    _add_text_lines(
        key_points,
        ["RTO 从 120 分钟降至 78 分钟", "API 可用性 99.95%", "覆盖 12 个业务域"],
        left=0.8,
        top=1.8,
        width=8.5,
        height=2.4,
        size=20,
    )

    cards = prs.slides.add_slide(blank)
    _add_text_lines(
        cards, ["关键指标卡片"], left=0.8, top=0.6, width=8.5, height=0.8, size=32, bold=True
    )
    _add_text_lines(
        cards,
        ["可用性：99.95%", "响应时间：78 分钟", "覆盖范围：12 个业务域"],
        left=0.8,
        top=1.8,
        width=8.5,
        height=2.4,
        size=20,
    )

    data = prs.slides.add_slide(blank)
    _add_text_lines(
        data, ["关键数据"], left=0.8, top=0.6, width=8.5, height=0.8, size=32, bold=True
    )
    table = data.shapes.add_table(3, 3, Inches(0.8), Inches(1.8), Inches(5.4), Inches(1.8)).table
    table_rows = [
        ["指标", "改造前", "改造后"],
        ["响应时间（分钟）", "120", "78"],
        ["可用性", "99.5%", "99.95%"],
    ]
    for r_index, row in enumerate(table_rows):
        for c_index, value in enumerate(row):
            table.cell(r_index, c_index).text = value
    chart_data = CategoryChartData()
    chart_data.categories = ["Q1", "Q2", "Q3", "Q4"]
    chart_data.add_series("改造前", [12, 18, 24, 30])
    chart_data.add_series("改造后", [20, 28, 36, 44])
    chart = data.shapes.add_chart(
        XL_CHART_TYPE.COLUMN_CLUSTERED,
        Inches(6.6),
        Inches(1.8),
        Inches(6.0),
        Inches(4.2),
        chart_data,
    ).chart
    chart.has_title = True
    chart.chart_title.text_frame.text = "季度指标趋势"
    data.notes_slide.notes_text_frame.text = "图表数据：内部系统导出"

    summary = prs.slides.add_slide(blank)
    _add_text_lines(
        summary, ["下一步行动"], left=0.8, top=0.6, width=8.5, height=0.8, size=32, bold=True
    )
    _add_text_lines(
        summary,
        ["扩展至 20 个业务域", "引用来源：[1] 年度审计报告"],
        left=0.8,
        top=1.8,
        width=8.5,
        height=1.8,
        size=20,
    )
    summary.notes_slide.notes_text_frame.text = "行动项待评审"

    output = tmp_path / "synthetic_deck.pptx"
    prs.save(str(output))
    return output


def _collect_strings(value: Any) -> list[str]:
    result: list[str] = []
    if isinstance(value, str):
        result.append(value)
    elif isinstance(value, dict):
        for item in value.values():
            result.extend(_collect_strings(item))
    elif isinstance(value, (list, tuple)):
        for item in value:
            result.extend(_collect_strings(item))
    return result


def _iter_elements(outline: DeckOutline) -> list[tuple[int, SlideElement]]:
    items: list[tuple[int, SlideElement]] = []
    for slide_index, slide in enumerate(outline.slides, start=1):
        for element in slide.elements:
            items.append((slide_index, element))
    return items


def _assert_three_style_html(outline: DeckOutline, *, must_contain: list[str]) -> None:
    for style_id in STYLES:
        deck = render_html_deck(outline, style_id=style_id)
        html = deck.html
        assert deck.width_px == 1920
        assert deck.height_px == 1080
        assert deck.slide_count == len(outline.slides)
        assert "width: 1920px; height: 1080px" in html
        assert html.count('class="slide pptf-slide') == len(outline.slides)
        assert html.count("data-notes=") == len(outline.slides)
        assert "<script" not in html.lower()
        assert "http://" not in html and "https://" not in html
        for needle in must_contain:
            assert needle in html, f"{style_id} missing {needle!r}"


def test_outline_from_pptx_preserves_content_and_renders(tmp_path: Path) -> None:
    src = _build_synthetic_pptx(tmp_path)
    before = hashlib.sha256(src.read_bytes()).hexdigest()

    result = outline_from_pptx(src)
    assert isinstance(result, ContentOutlineResult)
    assert hashlib.sha256(src.read_bytes()).hexdigest() == before
    outline = result.outline
    assert isinstance(outline, DeckOutline)
    assert deck_roundtrip(outline)
    assert outline.title == "城市韧性数据平台"
    assert outline.author == "张三"
    assert outline.subtitle == "2026 年度复盘"

    roles = [slide.role for slide in outline.slides]
    assert roles[0] == "cover"
    assert roles[-1] == "summary"
    assert {"cover", "content", "key-points", "cards", "data", "summary"} <= set(roles)

    all_text = "\n".join(_collect_strings(outline.to_dict()))
    for expected in (
        "城市韧性数据平台",
        "2026 年度复盘",
        "汇报人",
        "张三",
        "日期",
        "2026-01",
        "故障响应时间下降 35%",
        "覆盖 12 个业务域",
        "API 可用性达到 99.95%",
        "RTO 从 120 分钟降至 78 分钟",
        "扩展至 20 个业务域",
        "引用来源：[1] 年度审计报告",
    ):
        assert expected in all_text
    # 源文本没有因为卡片拆分而丢失数字/术语
    for expected in ("35%", "99.95%", "120", "78", "12", "[1]"):
        assert expected in all_text

    kv_pairs = [
        pair
        for slide_index, element in _iter_elements(outline)
        if slide_index == 1 and element.kind == "kv"
        for pair in element.pairs
    ]
    assert ("汇报人", "张三") in [(pair.label, pair.value) for pair in kv_pairs]
    assert ("日期", "2026-01") in [(pair.label, pair.value) for pair in kv_pairs]

    cards_elements = [element for _, element in _iter_elements(outline) if element.kind == "cards"]
    assert len(cards_elements) == 1
    card_pairs = [(pair.label, pair.value) for pair in cards_elements[0].pairs]
    assert ("可用性", "99.95%") in card_pairs
    assert ("响应时间", "78 分钟") in card_pairs
    assert ("覆盖范围", "12 个业务域") in card_pairs

    table_elements = [element for _, element in _iter_elements(outline) if element.kind == "table"]
    assert len(table_elements) == 1
    table = table_elements[0]
    assert table.headers == ("指标", "改造前", "改造后")
    assert table.rows == (
        ("响应时间（分钟）", "120", "78"),
        ("可用性", "99.5%", "99.95%"),
    )

    chart_elements = [element for _, element in _iter_elements(outline) if element.kind == "chart"]
    assert len(chart_elements) == 1
    chart = chart_elements[0]
    assert chart.title == "季度指标趋势"
    assert chart.categories == ("Q1", "Q2", "Q3", "Q4")
    assert [(series.name, series.values) for series in chart.series] == [
        ("改造前", (12.0, 18.0, 24.0, 30.0)),
        ("改造后", (20.0, 28.0, 36.0, 44.0)),
    ]

    notes_by_title = {slide.title: slide.notes for slide in outline.slides}
    assert notes_by_title["核心发现"] == "口径：统计周期 2026 Q1-Q4"
    assert notes_by_title["关键数据"] == "图表数据：内部系统导出"
    assert notes_by_title["下一步行动"] == "行动项待评审"

    image_elements = [element for _, element in _iter_elements(outline) if element.kind == "image"]
    assert len(image_elements) == 1
    image = image_elements[0]
    assert image.alt == "系统架构示意图"
    assert image.image_path.startswith("assets/")
    assert not image.image_path.startswith("/")
    assert ".." not in image.image_path

    assert result.unsupported
    assert any(
        item.slide == 2 and item.source_kind in ("other", "autoshape")
        for item in result.unsupported
    )
    assert all(isinstance(item, UnsupportedElement) for item in result.unsupported)
    assert result.warnings
    assert any("未导出" in warning for warning in result.warnings)

    assert result.provenance["schema_version"] == CONTENT_OUTLINE_SCHEMA_VERSION
    assert result.provenance["source"]["format"] == "pptx"
    assert result.provenance["source"]["sha256"] == before
    assert result.provenance["source"]["slide_count"] == 6
    assert result.provenance["source"]["mapped_slide_count"] == 6
    assert len(result.provenance["slide_map"]) == 6
    assert all(record["mapped"] is True for record in result.provenance["slide_map"])
    assert result.provenance["media"][0]["exported"] is False
    assert result.provenance["media"][0]["asset"] == image.image_path
    chart_record = next(
        record
        for slide_record in result.provenance["slide_map"]
        for record in slide_record["mappings"]
        if record["source_kind"] == "chart"
    )
    assert "chart_type" in chart_record["extra"]
    assert chart_record["extra"]["mapping"] == "chart"

    # 报告与 provenance 脱敏：无绝对路径、无私有正文
    report_blob = json.dumps(
        {
            "provenance": result.to_dict()["provenance"],
            "warnings": result.to_dict()["warnings"],
            "unsupported": result.to_dict()["unsupported"],
        },
        ensure_ascii=False,
    )
    assert str(tmp_path.resolve()) not in report_blob
    assert str(tmp_path) not in report_blob
    for private_text in ("城市韧性数据平台", "汇报人", "年度审计报告", "故障响应时间"):
        assert private_text not in report_blob

    # 确定性
    again = outline_from_pptx(src)
    assert again.to_dict() == result.to_dict()
    assert again.to_json() == result.to_json()

    # 三风格 standalone HTML（无外链/脚本、含 data-notes）
    _assert_three_style_html(
        outline,
        must_contain=[
            "城市韧性数据平台",
            "35%",
            "99.95%",
            "季度指标趋势",
            "改造前",
            "改造后",
            "口径：统计周期 2026 Q1-Q4",
        ],
    )


def test_outline_from_pptx_asset_export_and_determinism(tmp_path: Path) -> None:
    src = _build_synthetic_pptx(tmp_path)
    asset_dir = tmp_path / "exported_assets"
    result = outline_from_pptx(src, asset_dir=asset_dir, asset_prefix="assets")
    assert deck_roundtrip(result.outline)
    media = result.provenance["media"]
    assert len(media) == 1
    assert media[0]["exported"] is True
    image = next(
        element
        for _, element in _iter_elements(result.outline)
        if element.kind == "image"
    )
    assert image.image_path == media[0]["asset"]
    filename = image.image_path.split("/", 1)[1]
    exported_file = asset_dir / filename
    assert exported_file.is_file()
    with zipfile.ZipFile(src) as archive:
        original = archive.read("ppt/media/image1.png")
    assert exported_file.read_bytes() == original
    assert not any("图片资产未导出" in warning for warning in result.warnings)
    assert str(tmp_path.resolve()) not in result.to_json()
    first_json = result.to_json()
    second_json = outline_from_pptx(
        src, asset_dir=asset_dir, asset_prefix="assets"
    ).to_json()
    assert first_json == second_json


def test_outline_from_pptx_chart_fallback_and_merged_table(tmp_path: Path) -> None:
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    blank = prs.slide_layouts[6]
    cover = prs.slides.add_slide(blank)
    _add_text_lines(cover, ["回退验证"], left=0.8, top=1.2, width=8.0, height=0.9, size=36)
    _add_text_lines(cover, ["unsupported 报告"], left=0.8, top=2.4, width=8.0, height=0.6, size=20)
    data = prs.slides.add_slide(blank)
    _add_text_lines(data, ["负值图表"], left=0.8, top=0.6, width=8.0, height=0.8, size=32)
    chart_data = CategoryChartData()
    chart_data.categories = ["Q1", "Q2"]
    chart_data.add_series("净变化", [-5, 10])
    chart = data.shapes.add_chart(
        XL_CHART_TYPE.COLUMN_CLUSTERED,
        Inches(6.5),
        Inches(1.8),
        Inches(5.5),
        Inches(3.8),
        chart_data,
    ).chart
    chart.has_title = True
    chart.chart_title.text_frame.text = "净变化趋势"
    table = data.shapes.add_table(2, 2, Inches(0.8), Inches(1.8), Inches(4.8), Inches(1.4)).table
    table.cell(0, 0).text = "指标"
    table.cell(0, 1).text = "值"
    table.cell(1, 0).text = "成功率"
    table.cell(1, 1).text = "68%"
    table.cell(0, 0).merge(table.cell(0, 1))
    data.notes_slide.notes_text_frame.text = "含负值与合并表头"
    out = tmp_path / "fallback.pptx"
    prs.save(str(out))

    result = outline_from_pptx(out)
    assert deck_roundtrip(result.outline)
    data_slide = next(slide for slide in result.outline.slides if slide.title == "负值图表")
    assert data_slide.role == "table"
    all_elements = [element for _, element in _iter_elements(result.outline)]
    assert not any(element.kind == "chart" for element in all_elements)
    tables = [element for element in all_elements if element.kind == "table"]
    assert tables
    assert any(
        table.headers == ("类别", "净变化")
        and table.rows == (("Q1", "-5"), ("Q2", "10"))
        for table in tables
    )
    assert any(
        table.headers == ("指标\n值", "列B") and table.rows == (("成功率", "68%"),)
        for table in tables
    )
    reasons = {item.reason for item in result.unsupported}
    assert "chart_fallback_table" in reasons
    assert "table_merged_cells" in reasons
    assert any(
        "chart_fallback_table" in warning for warning in result.warnings
    )
    assert str(tmp_path.resolve()) not in result.to_json()
    _assert_three_style_html(
        result.outline, must_contain=["回退验证", "净变化", "-5", "10", "68%"]
    )


def _write_image_docx(
    path: Path,
    *,
    heading: str | None = None,
    paragraphs: tuple[str, ...] = (),
    image_count: int = 1,
    extra_headings: tuple[str, ...] = (),
) -> Path:
    w_ns = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
    a_ns = "http://schemas.openxmlformats.org/drawingml/2006/main"
    r_ns = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
    rel_ns = "http://schemas.openxmlformats.org/package/2006/relationships"
    body: list[str] = []
    if heading is not None:
        body.append(
            '<w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr>'
            f"<w:r><w:t>{heading}</w:t></w:r></w:p>"
        )
    for text in paragraphs:
        body.append(f"<w:p><w:r><w:t>{text}</w:t></w:r></w:p>")
    for extra_heading in extra_headings:
        body.append(
            '<w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr>'
            f"<w:r><w:t>{extra_heading}</w:t></w:r></w:p>"
        )
    relationships: list[str] = []
    for index in range(1, image_count + 1):
        body.append(
            '<w:p><w:r><w:drawing><a:blip r:embed="rId'
            f'{index}"/></w:drawing></w:r></w:p>'
        )
        relationships.append(
            f'<Relationship Id="rId{index}" '
            'Type="http://schemas.openxmlformats.org/officeDocument/2006/'
            f'relationships/image" Target="media/image{index}.png"/>'
        )
    document_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        f'<w:document xmlns:w="{w_ns}" xmlns:a="{a_ns}" xmlns:r="{r_ns}">'
        f'<w:body>{"".join(body)}</w:body></w:document>'
    )
    rels_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        f'<Relationships xmlns="{rel_ns}">{"".join(relationships)}</Relationships>'
    )
    png_path = _write_png(path.with_suffix(".png"))
    image_bytes = png_path.read_bytes()
    with zipfile.ZipFile(path, "w") as archive:
        archive.writestr("word/document.xml", document_xml)
        archive.writestr("word/_rels/document.xml.rels", rels_xml)
        for index in range(1, image_count + 1):
            archive.writestr(f"word/media/image{index}.png", image_bytes)
    return path


def _build_markdown(tmp_path: Path) -> tuple[Path, str]:
    content = (
        "# 城市韧性平台年度复盘\n"
        "\n"
        "2026 年平台整体可用性达到 99.95%，故障响应时间下降 35%，引用来源 [1]。\n"
        "\n"
        "## 一、现状\n"
        "- 覆盖 12 个业务域\n"
        "- API 可用性达到 99.95% [1]\n"
        "- 故障响应时间下降 35%\n"
        "\n"
        "## 二、方案\n"
        "| 指标 | 2025 | 2026 |\n"
        "| --- | --- | --- |\n"
        "| 可用性 | 99.5% | 99.95% |\n"
        "| 响应时间 | 120秒 | 78秒 |\n"
        "\n"
        "## 三、下一步\n"
        "- 扩展至 20 个业务域\n"
        "- 引用来源：[1] 内部审计报告\n"
    )
    path = tmp_path / "review.md"
    path.write_text(content, encoding="utf-8")
    return path, content


def test_outline_from_document_markdown_preserves_data_and_renders(tmp_path: Path) -> None:
    md_path, content = _build_markdown(tmp_path)
    before = hashlib.sha256(md_path.read_bytes()).hexdigest()
    result = outline_from_document(md_path)
    assert isinstance(result, ContentOutlineResult)
    assert hashlib.sha256(md_path.read_bytes()).hexdigest() == before
    outline = result.outline
    assert deck_roundtrip(outline)
    assert outline.title == "城市韧性平台年度复盘"

    roles = [slide.role for slide in outline.slides]
    assert roles[0] == "cover"
    assert roles[-1] == "summary"
    assert {"cover", "agenda", "section", "content", "key-points", "summary"} <= set(roles)

    all_text = "\n".join(_collect_strings(outline.to_dict()))
    for expected in (
        "99.95%",
        "35%",
        "12 个业务域",
        "120秒",
        "78秒",
        "20 个业务域",
        "[1]",
        "内部审计报告",
        "可用性",
        "响应时间",
    ):
        assert expected in all_text
    table_elements = [element for _, element in _iter_elements(outline) if element.kind == "table"]
    assert len(table_elements) == 1
    table = table_elements[0]
    assert table.headers == ("指标", "2025", "2026")
    assert table.rows == (
        ("可用性", "99.5%", "99.95%"),
        ("响应时间", "120秒", "78秒"),
    )

    for slide in outline.slides:
        if slide.role in ("content", "key-points"):
            assert slide.notes.startswith("来源：")
            assert "line:" in slide.notes
            assert "规则抽取（离线确定性）" in slide.notes

    assert result.provenance["source"]["format"] == "md"
    expected_sha = hashlib.sha256(content.encode("utf-8")).hexdigest()
    assert result.provenance["source"]["sha256"] == expected_sha
    assert result.provenance["source"]["section_count"] == 4
    assert result.provenance["source"]["table_count"] == 1
    origins = {record["origin"] for record in result.provenance["slide_map"]}
    assert {"cover", "agenda", "section", "content", "summary"} <= origins
    assert result.unsupported == ()
    report_blob = json.dumps(
        {
            "provenance": result.to_dict()["provenance"],
            "warnings": result.to_dict()["warnings"],
            "unsupported": result.to_dict()["unsupported"],
        },
        ensure_ascii=False,
    )
    assert str(tmp_path.resolve()) not in report_blob
    assert str(tmp_path) not in report_blob
    assert "99.95%" not in report_blob
    assert "内部审计报告" not in report_blob

    again = outline_from_document(md_path)
    assert again.to_dict() == result.to_dict()
    assert again.to_json() == result.to_json()

    chunked = outline_from_document(md_path, max_items_per_page=2)
    assert deck_roundtrip(chunked.outline)
    assert any("分页" in warning for warning in chunked.warnings)
    chunked_text = "\n".join(_collect_strings(chunked.outline.to_dict()))
    for expected in ("覆盖 12 个业务域", "API 可用性达到 99.95% [1]", "故障响应时间下降 35%"):
        assert expected in chunked_text

    _assert_three_style_html(
        outline,
        must_contain=[
            "城市韧性平台年度复盘",
            "99.95%",
            "120秒",
            "78秒",
            "内部审计报告",
            "来源：line:",
        ],
    )


def test_outline_from_document_txt_preserves_numbers_and_roles(tmp_path: Path) -> None:
    txt_path = tmp_path / "brief.txt"
    txt_path.write_text(
        "2026 年度运营简报\n"
        "\n"
        "一、现状\n"
        "可用性达到 99.95%\n"
        "故障响应下降 35%\n"
        "覆盖 12 个业务域\n"
        "\n"
        "二、计划\n"
        "扩展至 20 个业务域\n"
        "引用来源 [1]\n"
        "响应时间降至 78 分钟\n",
        encoding="utf-8",
    )
    result = outline_from_document(txt_path)
    assert deck_roundtrip(result.outline)
    assert result.outline.title == "2026 年度运营简报"
    roles = [slide.role for slide in result.outline.slides]
    assert roles[0] == "cover"
    assert roles[-1] == "summary"
    assert {"cover", "agenda", "section", "content", "key-points", "summary"} <= set(roles)
    all_text = "\n".join(_collect_strings(result.outline.to_dict()))
    for expected in (
        "2026 年度运营简报",
        "一、现状",
        "二、计划",
        "99.95%",
        "35%",
        "12 个业务域",
        "20 个业务域",
        "[1]",
        "78 分钟",
    ):
        assert expected in all_text
    assert result.provenance["source"]["format"] == "txt"
    txt_sha = hashlib.sha256(txt_path.read_bytes()).hexdigest()
    assert result.provenance["source"]["sha256"] == txt_sha
    assert result.unsupported == ()
    assert str(tmp_path.resolve()) not in result.to_json()
    _assert_three_style_html(
        result.outline,
        must_contain=["2026 年度运营简报", "99.95%", "78 分钟", "来源："],
    )


def test_outline_errors_are_explicit(tmp_path: Path) -> None:
    missing_pptx = tmp_path / "nope.pptx"
    with pytest.raises(FileNotFoundError):
        outline_from_pptx(missing_pptx)
    empty_pptx = tmp_path / "empty.pptx"
    empty_pptx.write_bytes(b"")
    with pytest.raises(ValueError):
        outline_from_pptx(empty_pptx)
    corrupt_pptx = tmp_path / "broken.pptx"
    corrupt_pptx.write_bytes(b"this is not a pptx package")
    with pytest.raises(ValueError):
        outline_from_pptx(corrupt_pptx)
    md_path, _ = _build_markdown(tmp_path)
    with pytest.raises(ValueError):
        outline_from_pptx(md_path)
    with pytest.raises(ValueError):
        outline_from_pptx(tmp_path / "whatever", asset_prefix="../escape")
    with pytest.raises(ValueError):
        outline_from_pptx(tmp_path / "whatever", asset_prefix="https://example.com")

    with pytest.raises(FileNotFoundError):
        outline_from_document(tmp_path / "missing.md")
    unsupported = tmp_path / "notes.xyz"
    unsupported.write_text("hello", encoding="utf-8")
    with pytest.raises(ValueError):
        outline_from_document(unsupported)
    empty_txt = tmp_path / "empty.txt"
    empty_txt.write_text("", encoding="utf-8")
    with pytest.raises(ValueError):
        outline_from_document(empty_txt)
    whitespace_txt = tmp_path / "blank.txt"
    whitespace_txt.write_text("   \n\t\n", encoding="utf-8")
    with pytest.raises(ValueError):
        outline_from_document(whitespace_txt)
    title_only = tmp_path / "title_only.md"
    title_only.write_text("# 只有标题\n", encoding="utf-8")
    with pytest.raises(ValueError):
        outline_from_document(title_only)
    corrupt_docx = tmp_path / "broken.docx"
    corrupt_docx.write_bytes(b"not a docx zip")
    with pytest.raises(ValueError):
        outline_from_document(corrupt_docx)
    with pytest.raises(ValueError):
        outline_from_document(md_path, max_items_per_page=0)
    with pytest.raises(ValueError):
        outline_from_document(md_path, max_items_per_page=True)  # type: ignore[arg-type]
    with pytest.raises(ValueError):
        outline_from_document(md_path, title="   ")
    with pytest.raises(ValueError):
        outline_from_document(md_path, author="")


def test_title_ignores_larger_metric_only_unit(tmp_path: Path) -> None:
    units = [
        _TextUnit("p2:s1", "text", 0, "99.95%", 48.0, 0.1, 0.1),
        _TextUnit("p2:s2", "text", 1, "真实标题", 32.0, 1.0, 0.5),
    ]
    picked = _pick_title_unit(units)
    assert picked is not None and picked.text == "真实标题"
    only_metric = [_TextUnit("p2:s1", "text", 0, "99.95%", 48.0, 0.1, 0.1)]
    fallback = _pick_title_unit(only_metric)
    assert fallback is not None and fallback.text == "99.95%"

    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    blank = prs.slide_layouts[6]
    cover = prs.slides.add_slide(blank)
    _add_text_lines(cover, ["指标封面"], left=0.8, top=1.2, width=8.0, height=0.9, size=36)
    content = prs.slides.add_slide(blank)
    _add_text_lines(content, ["99.95%"], left=0.8, top=0.4, width=4.0, height=0.8, size=48)
    _add_text_lines(
        content, ["真实标题"], left=0.8, top=1.5, width=8.0, height=0.8, size=32, bold=True
    )
    _add_text_lines(
        content, ["正文指标 35%"], left=0.8, top=2.6, width=8.0, height=0.6, size=20
    )
    summary = prs.slides.add_slide(blank)
    _add_text_lines(summary, ["总结"], left=0.8, top=0.6, width=8.0, height=0.8, size=32)
    _add_text_lines(summary, ["保留数据"], left=0.8, top=1.8, width=8.0, height=0.6, size=20)
    out = tmp_path / "metric_title.pptx"
    prs.save(str(out))

    result = outline_from_pptx(out)
    assert deck_roundtrip(result.outline)
    content_slide = next(slide for slide in result.outline.slides if slide.title == "真实标题")
    assert content_slide.role != "cover"
    slide_text = "\n".join(_collect_strings(content_slide.to_dict()))
    assert "99.95%" in slide_text and "正文指标 35%" in slide_text


def test_single_row_table_fallback_role_uses_mapped_elements(tmp_path: Path) -> None:
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    blank = prs.slide_layouts[6]
    cover = prs.slides.add_slide(blank)
    _add_text_lines(cover, ["封面"], left=0.8, top=1.2, width=8.0, height=0.9, size=36)
    content = prs.slides.add_slide(blank)
    _add_text_lines(content, ["单行表"], left=0.8, top=0.6, width=8.0, height=0.8, size=32)
    table = content.shapes.add_table(1, 2, Inches(0.8), Inches(1.8), Inches(4.8), Inches(0.8)).table
    table.cell(0, 0).text = "项目"
    table.cell(0, 1).text = "值"
    out = tmp_path / "single_row.pptx"
    prs.save(str(out))

    result = outline_from_pptx(out)
    assert deck_roundtrip(result.outline)
    data_slide = next(slide for slide in result.outline.slides if slide.title == "单行表")
    assert data_slide.role == "key-points"
    assert all(element.kind == "bullets" for element in data_slide.elements)
    assert data_slide.elements[0].items == ("项目", "值")
    assert any("单行表格" in warning for warning in result.warnings)
    _assert_three_style_html(result.outline, must_contain=["单行表", "项目", "值"])


def test_chart_value_conversion_preserves_valid_and_invalid_values() -> None:
    element = SourceElement(
        id="p2:s1",
        kind="chart",
        name="Chart 1",
        chart_title="混合值",
        chart_categories=["A", "B", "C"],
        chart_series=[
            ChartSeriesData(label="S1", values=[1.5, "N/A", 3.0]),  # type: ignore[list-item]
            ChartSeriesData(label="S2", values=[2.0, 4.0, 6.0]),
        ],
    )
    report = _Report()
    mapped, extra = _map_chart(element, slide_index=2, report=report)
    assert mapped is not None
    assert mapped.kind == "table"
    assert mapped.title == "混合值"
    assert mapped.headers == ("类别", "S1", "S2")
    assert mapped.rows == (
        ("A", "1.5", "2"),
        ("B", "N/A", "4"),
        ("C", "3", "6"),
    )
    assert extra["mapping"] == "table_fallback"
    assert any(item.reason == "chart_fallback_table" for item in report.unsupported)
    detail = report.unsupported[0].detail
    assert "non_numeric_values" in detail
    report_blob = json.dumps(
        {
            "warnings": report.warnings,
            "unsupported": [item.to_dict() for item in report.unsupported],
        },
        ensure_ascii=False,
    )
    assert "混合值" not in report_blob and "N/A" not in report_blob

    non_finite = SourceElement(
        id="p2:s2",
        kind="chart",
        name="Chart 2",
        chart_title="非法数值",
        chart_categories=["A", "B"],
        chart_series=[
            ChartSeriesData(label="S", values=[1.0, "NaN"]),  # type: ignore[list-item]
        ],
    )
    report2 = _Report()
    mapped2, _ = _map_chart(non_finite, slide_index=2, report=report2)
    assert mapped2 is not None and mapped2.kind == "table"
    assert mapped2.rows == (("A", "1"), ("B", "NaN"))
    assert "non_finite_values" in report2.unsupported[0].detail

    negative = SourceElement(
        id="p2:s3",
        kind="chart",
        name="Chart 3",
        chart_title="精度",
        chart_categories=["A", "B", "C"],
        chart_series=[
            ChartSeriesData(
                label="精度",
                values=[-0.9999999995, 1e-13, -1234567890123456789],
            )
        ],
    )
    mapped3, _ = _map_chart(negative, slide_index=2, report=_Report())
    assert mapped3 is not None and mapped3.kind == "table"
    assert mapped3.rows == (
        ("A", "-0.9999999995"),
        ("B", "1e-13"),
        ("C", "-1234567890123456789"),
    )


def test_number_formatting_bijective_labels_and_wide_tables() -> None:
    assert _format_value(0.9999999995) == "0.9999999995"
    assert _format_value(1e-13) == "1e-13"
    assert _format_value(1234567890123456.0) == "1234567890123456"
    assert _format_value(1234567890123456.5) == repr(1234567890123456.5)
    assert _format_value(float("inf")) == "inf"
    assert _format_value(float("nan")) == "nan"
    assert [_letters(i) for i in (0, 25, 26, 27, 51, 52)] == [
        "A",
        "Z",
        "AA",
        "AB",
        "AZ",
        "BA",
    ]
    assert _column_label(26) == "列AA"

    report = _Report()
    rows = [["H"] + [""] * 27, ["值"] * 28]
    mapped = _map_table_rows(rows, slide_index=1, element_id="p1:s1", report=report)
    assert mapped is not None and mapped.kind == "table"
    assert len(mapped.headers) == 28
    assert mapped.headers[0] == "H"
    assert mapped.headers[1] == "列B"
    assert mapped.headers[26] == "列AA"
    assert mapped.headers[27] == "列AB"
    assert mapped.rows == (("值",) * 28,)


def test_asset_prefix_allowlist_and_media_digest_sanitized(tmp_path: Path) -> None:
    assert _validate_relative_prefix("assets/sub-1.v2") == "assets/sub-1.v2"
    bad_prefixes = (
        "",
        " ",
        " assets",
        "assets ",
        "assets x",
        'assets"x',
        "assets/<x>",
        "assets/./x",
        "assets/../x",
        "assets//x",
        "assets/.",
        "assets/..",
        "/abs",
        "C:/x",
        "https://example.com/x",
        "assets\\x",
        "assets/\x00x",
        "assets/~x",
    )
    for bad_prefix in bad_prefixes:
        with pytest.raises(ValueError):
            _validate_relative_prefix(bad_prefix)

    element = SourceElement(
        id="p2:s1",
        kind="picture",
        name="Pic",
        media_part="ppt/media/image1.png",
        media_sha256="../../etc/passwd",
        alt_text="示意图",
    )
    report = _Report()
    image = _map_picture(
        element,
        slide_index=2,
        source_path=tmp_path / "unused.pptx",
        asset_dir=None,
        asset_prefix="assets",
        report=report,
    )
    assert image is not None and image.kind == "image"
    assert image.image_path.startswith("assets/slide-02-")
    assert ".." not in image.image_path
    filename = image.image_path.rsplit("/", 1)[1]
    assert re.fullmatch(r"slide-02-[A-Za-z0-9_-]+-[A-Za-z0-9]+\.png", filename)
    assert "/" not in str(report.media[0]["sha256"])
    assert "." not in str(report.media[0]["sha256"])
    assert str(tmp_path) not in json.dumps(report.media)


def test_unsupported_to_dict_and_warnings_are_redacted() -> None:
    item = UnsupportedElement(
        slide=2,
        element_id="p2:s1\nx",
        source_kind="other",
        reason="token=supersecret123",
        detail="/home/10053917/private/case.txt\n第二行",
    )
    cleaned = item.to_dict()
    blob = json.dumps(cleaned, ensure_ascii=False)
    assert "\n" not in json.dumps(cleaned)
    assert "/home/10053917" not in blob
    assert "supersecret123" not in blob
    assert "<redacted" in blob
    outline = DeckOutline(title="T", slides=(SlideSpec(role="cover", title="T"),))
    result = ContentOutlineResult(
        outline=outline,
        warnings=("/tmp/secret/file.txt Bearer abcdefghijklmnop",),
        unsupported=(item,),
    )
    payload = result.to_dict()
    payload_blob = json.dumps(payload, ensure_ascii=False)
    assert "/tmp/secret" not in payload_blob
    assert "abcdefghijklmnop" not in payload_blob


def test_document_reports_do_not_leak_source_text(tmp_path: Path) -> None:
    path = tmp_path / "secret_notes.txt"
    path.write_text(
        "机密首句 35%\n机密第二行 12%\n机密第三行 99%\n机密第四行 78%\n机密第五行 20%\n",
        encoding="utf-8",
    )
    result = outline_from_document(path, max_items_per_page=2)
    assert deck_roundtrip(result.outline)
    assert any("章节#" in warning and "分页" in warning for warning in result.warnings)
    report_blob = json.dumps(
        {
            "provenance": result.to_dict()["provenance"],
            "warnings": result.to_dict()["warnings"],
            "unsupported": result.to_dict()["unsupported"],
        },
        ensure_ascii=False,
    )
    for sensitive in ("机密首句", "35%", "12%", "99%", str(tmp_path.resolve())):
        assert sensitive not in report_blob


def test_document_image_only_blocks_are_reported_not_dropped(tmp_path: Path) -> None:
    image_only = _write_image_docx(tmp_path / "image_only.docx", image_count=2)
    result = outline_from_document(image_only)
    assert deck_roundtrip(result.outline)
    assert [slide.role for slide in result.outline.slides] == ["cover"]
    assert result.provenance["source"]["image_count"] == 2
    image_items = [
        item for item in result.unsupported if item.reason == "document_image_not_extracted"
    ]
    assert len(image_items) == 2
    assert all(item.slide is None and item.source_kind == "image" for item in image_items)
    assert any("仅生成封面" in warning for warning in result.warnings)
    assert str(tmp_path.resolve()) not in result.to_json()
    _assert_three_style_html(result.outline, must_contain=["未命名文档"])

    section_only = _write_image_docx(
        tmp_path / "image_section.docx",
        heading="报告",
        image_count=1,
        extra_headings=("附图",),
    )
    result2 = outline_from_document(section_only)
    assert deck_roundtrip(result2.outline)
    assert [slide.role for slide in result2.outline.slides] == ["cover", "section"]
    image_items2 = [
        item for item in result2.unsupported if item.reason == "document_image_not_extracted"
    ]
    assert len(image_items2) == 1
    assert image_items2[0].slide == 2

    mixed = _write_image_docx(
        tmp_path / "mixed.docx",
        heading="一、正文",
        paragraphs=("关键数据 99.95%",),
        image_count=1,
    )
    result3 = outline_from_document(mixed)
    assert deck_roundtrip(result3.outline)
    mixed_items = [
        item for item in result3.unsupported if item.reason == "document_image_not_extracted"
    ]
    assert len(mixed_items) == 1
    assert "99.95%" in "\n".join(_collect_strings(result3.outline.to_dict()))

    titled_image_only = _write_image_docx(
        tmp_path / "titled_image_only.docx", heading="标题图", image_count=1
    )
    result4 = outline_from_document(titled_image_only)
    assert deck_roundtrip(result4.outline)
    assert [slide.role for slide in result4.outline.slides] == ["cover"]
    titled_items = [
        item for item in result4.unsupported if item.reason == "document_image_not_extracted"
    ]
    assert len(titled_items) == 1
    assert titled_items[0].slide is None


def test_table_empty_header_row_is_not_promoted(tmp_path: Path) -> None:
    report = _Report()
    rows = [["", ""], ["甲区域", "99.95%"], ["", ""], ["乙区域", "98.5%"]]
    mapped = _map_table_rows(rows, slide_index=1, element_id="p1:s1", report=report)
    assert isinstance(mapped, SlideElement)
    assert mapped.kind == "table"
    assert mapped.headers == ("列A", "列B")
    assert mapped.rows == (("甲区域", "99.95%"), ("乙区域", "98.5%"))
    assert any("空表头" in warning for warning in report.warnings)
    assert any("全空表格数据行" in warning for warning in report.warnings)

    all_empty_report = _Report()
    assert (
        _map_table_rows(
            [["", ""], ["", ""]], slide_index=1, element_id="p1:s2", report=all_empty_report
        )
        is None
    )
    assert any(item.reason == "empty_table" for item in all_empty_report.unsupported)

    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    blank = prs.slide_layouts[6]
    cover = prs.slides.add_slide(blank)
    _add_text_lines(cover, ["表格封面"], left=0.8, top=1.2, width=8.0, height=0.9, size=36)
    content = prs.slides.add_slide(blank)
    _add_text_lines(content, ["空表头表"], left=0.8, top=0.6, width=8.0, height=0.8, size=32)
    table = content.shapes.add_table(
        3, 2, Inches(0.8), Inches(1.8), Inches(5.0), Inches(1.8)
    ).table
    values = [["", ""], ["甲区域", "99.95%"], ["乙区域", "98.5%"]]
    for row_index, row in enumerate(values):
        for col_index, value in enumerate(row):
            table.cell(row_index, col_index).text = value
    out = tmp_path / "empty_header.pptx"
    prs.save(str(out))

    result = outline_from_pptx(out)
    assert deck_roundtrip(result.outline)
    data_slide = next(slide for slide in result.outline.slides if slide.title == "空表头表")
    assert data_slide.role == "table"
    table_elements = [element for element in data_slide.elements if element.kind == "table"]
    assert len(table_elements) == 1
    assert table_elements[0].headers == ("列A", "列B")
    assert table_elements[0].rows == (("甲区域", "99.95%"), ("乙区域", "98.5%"))


def test_title_without_font_size_uses_source_order(tmp_path: Path) -> None:
    units = [
        _TextUnit("p2:s1", "text", 0, "源序第一段", 0.0, 5.0, 5.0),
        _TextUnit("p2:s2", "text", 1, "左上第二段", 0.0, 0.1, 0.1),
    ]
    picked = _pick_title_unit(units)
    assert picked is not None and picked.text == "源序第一段"

    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    blank = prs.slide_layouts[6]
    cover = prs.slides.add_slide(blank)
    cover_box = cover.shapes.add_textbox(Inches(1.0), Inches(1.0), Inches(6.0), Inches(1.0))
    cover_box.text_frame.text = "无字号封面"
    content = prs.slides.add_slide(blank)
    first = content.shapes.add_textbox(Inches(4.0), Inches(3.0), Inches(5.0), Inches(0.8))
    first.text_frame.text = "源序标题"
    second = content.shapes.add_textbox(Inches(0.2), Inches(0.2), Inches(5.0), Inches(0.8))
    second.text_frame.text = "左上正文"
    summary = prs.slides.add_slide(blank)
    summary_box = summary.shapes.add_textbox(Inches(0.8), Inches(0.6), Inches(5.0), Inches(0.8))
    summary_box.text_frame.text = "总结"
    summary_body = summary.shapes.add_textbox(Inches(0.8), Inches(1.8), Inches(5.0), Inches(0.8))
    summary_body.text_frame.text = "保留内容"
    out = tmp_path / "no_font_order.pptx"
    prs.save(str(out))

    result = outline_from_pptx(out)
    assert deck_roundtrip(result.outline)
    content_slide = next(slide for slide in result.outline.slides if slide.title == "源序标题")
    assert content_slide.role != "cover"
    slide_text = "\n".join(_collect_strings(content_slide.to_dict()))
    assert "左上正文" in slide_text


def test_document_multiline_paragraph_splits_multiple_headings(tmp_path: Path) -> None:
    path = tmp_path / "multi_heading.txt"
    path.write_text(
        "一、现状\n"
        "可用性达到 99.95%\n"
        "二、计划\n"
        "扩展至 20 个业务域\n"
        "三、总结\n"
        "引用来源 [1]\n",
        encoding="utf-8",
    )
    result = outline_from_document(path)
    assert deck_roundtrip(result.outline)

    content_one = next(
        slide
        for slide in result.outline.slides
        if slide.title == "一、现状" and slide.role in ("content", "key-points")
    )
    text_one = "\n".join(_collect_strings(content_one.to_dict()))
    assert "可用性达到 99.95%" in text_one
    assert "二、计划" not in text_one and "三、总结" not in text_one

    content_two = next(
        slide
        for slide in result.outline.slides
        if slide.title == "二、计划" and slide.role in ("content", "key-points")
    )
    text_two = "\n".join(_collect_strings(content_two.to_dict()))
    assert "扩展至 20 个业务域" in text_two
    assert "三、总结" not in text_two

    content_three = next(
        slide
        for slide in result.outline.slides
        if slide.title == "三、总结" and slide.role in ("content", "key-points")
    )
    text_three = "\n".join(_collect_strings(content_three.to_dict()))
    assert "引用来源 [1]" in text_three


def test_document_image_reported_before_skipping_unmappable_table(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    fake = tmp_path / "fake.txt"
    fake.write_text("placeholder", encoding="utf-8")
    document = DocumentContent(
        format="txt",
        source_path=str(fake),
        sha256="a" * 64,
        sections=[
            Section(
                title="",
                level=0,
                locator="table:1",
                tables=[Table(rows=[["", ""]], locator="table:1")],
                images=[
                    ImageRef(
                        media_path="word/media/image1.png",
                        content_type="image/png",
                        size_bytes=10,
                        locator="p:1",
                        relationship_id="rId1",
                    )
                ],
            )
        ],
    )
    monkeypatch.setattr(
        "pptforge.design.content_outline.ingest_document",
        lambda _path: document,
    )
    result = outline_from_document(fake)
    assert deck_roundtrip(result.outline)
    assert any(item.reason == "empty_table" for item in result.unsupported)
    image_items = [
        item for item in result.unsupported if item.reason == "document_image_not_extracted"
    ]
    assert len(image_items) == 1
    assert image_items[0].source_kind == "image"
    assert image_items[0].slide is None


def deck_roundtrip(outline: DeckOutline) -> bool:
    payload = outline.to_dict()
    again = DeckOutline.from_dict(payload)
    return again.to_dict() == payload
