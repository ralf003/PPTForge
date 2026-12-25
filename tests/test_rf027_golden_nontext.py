"""RF-027 regression: opt-in optimize for native table/chart/picture content."""

from __future__ import annotations

import hashlib
import re
import shutil
from collections import Counter
from copy import deepcopy
from dataclasses import replace
from pathlib import Path

import pytest
from PIL import Image, ImageDraw
from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.dml.color import RGBColor
from pptx.enum.chart import XL_CHART_TYPE, XL_LEGEND_POSITION
from pptx.enum.text import PP_ALIGN
from pptx.oxml.ns import qn
from pptx.util import Inches, Pt

from pptforge.engine.preview import preview_pptx
from pptforge.engine.skeletons import NATIVE_LAYOUT
from pptforge.gates.checks import run_gates
from pptforge.gates.ooxml import validate_pptx_package
from pptforge.gates.visual import run_visual_gates
from pptforge.refine.extract import extract_deck
from pptforge.refine.ir import (
    SourceElement,
    SourceSlide,
    TextParagraph,
    TextRun,
)
from pptforge.refine.optimize import (
    LAYOUT_OPTIMIZE_MODE,
    LAYOUT_OPTIMIZE_SKELETON,
    NATIVE_OPTIMIZE_MODE,
    SPARSE_OPTIMIZE_MODE,
    _build_native_content_spec,
    build_native_optimized_placements,
    build_optimized_page,
    theme_from_profile,
)
from pptforge.refine.plan import plan_deck
from pptforge.refine.quality import verify_delivery_quality
from pptforge.refine.template import load_template_profile
from pptforge.refine.transform import transform_deck
from pptforge.theme import FONT_FAMILY, is_font_family_allowed

HAS_RENDER_TOOLS = (
    shutil.which("soffice") is not None and shutil.which("pdftoppm") is not None
)
FIXTURES_DIR = Path(__file__).resolve().parents[1] / "examples" / "product" / "ugly_decks"
GOLDEN_FIXTURES = (
    "quarterly_review_ugly",
    "market_insight_ugly",
    "product_launch_ugly",
    "theme_card_audit_ugly",
)
FIXTURE_ROLES = {
    "quarterly_review_ugly": ["cover"] + ["content"] * 4 + ["summary"],
    "market_insight_ugly": ["cover"] + ["content"] * 4 + ["summary"],
    "product_launch_ugly": ["cover"] + ["content"] * 4 + ["summary"],
    "theme_card_audit_ugly": ["cover", "content", "content", "content"],
}
THEME_P3 = "p3:s3"


def _sha(path: Path) -> str:
    return hashlib.sha256(path.read_bytes()).hexdigest()


def _shapes_flat(shapes):
    for shape in shapes:
        yield shape
        if shape.shape_type == 6:
            yield from _shapes_flat(shape.shapes)


def _slide_texts(prs: Presentation) -> list[str]:
    chunks: list[str] = []
    for slide in prs.slides:
        for shape in _shapes_flat(slide.shapes):
            if shape.has_text_frame and shape.text_frame.text.strip():
                chunks.append(shape.text_frame.text.strip())
            if getattr(shape, "has_table", False):
                for row in shape.table.rows:
                    for cell in row.cells:
                        if cell.text.strip():
                            chunks.append(cell.text.strip())
    return chunks


def _all_text(prs: Presentation) -> str:
    return "\n".join(_slide_texts(prs))


def _add_textbox(
    slide,
    left: float,
    top: float,
    width: float,
    height: float,
    text: str,
    *,
    name: str = "文本框",
    font: str = "Arial",
    size: float = 10,
    color: str = "1F2937",
    bold: bool = False,
    align: PP_ALIGN | None = None,
) -> None:
    shape = slide.shapes.add_textbox(
        Inches(left), Inches(top), Inches(width), Inches(height)
    )
    shape.name = name
    frame = shape.text_frame
    frame.word_wrap = True
    para = frame.paragraphs[0]
    if align is not None:
        para.alignment = align
    run = para.add_run()
    run.text = text
    run.font.name = font
    run.font.size = Pt(size)
    run.font.bold = bold
    run.font.color.rgb = RGBColor.from_string(color)


def _make_synthetic_image(path: Path) -> Path:
    image = Image.new("RGB", (640, 360), (31, 111, 235))
    draw = ImageDraw.Draw(image)
    draw.rectangle((0, 0, 640, 130), fill=(11, 31, 58))
    draw.ellipse((70, 150, 260, 330), fill=(245, 158, 11))
    draw.rectangle((330, 90, 580, 300), fill=(34, 211, 238))
    image.save(path)
    return path


def _native_source(tmp_path: Path) -> Path:
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    blank = prs.slide_layouts[6]

    cover = prs.slides.add_slide(blank)
    _add_textbox(
        cover, 0.6, 0.5, 11.0, 0.9, "原生对象合成样张", name="封面标题",
        font="Arial", size=13, bold=True,
    )
    _add_textbox(
        cover, 0.6, 1.6, 11.0, 0.5, "仅用于 RF-027 回归验证", name="封面副标题",
        font="Arial", size=9,
    )
    _add_textbox(
        cover, 0.6, 6.7, 11.0, 0.4, "2026-12-25", name="封面日期",
        font="Arial", size=8,
    )
    cover.notes_slide.notes_text_frame.text = "封面备注：保留日期 2026-12-25。"

    table_slide = prs.slides.add_slide(blank)
    _add_textbox(
        table_slide, 0.6, 0.25, 10.0, 0.7, "区域收入明细（万元）", name="表格标题",
        font="Comic Sans MS", size=13, bold=True,
    )
    table_shape = table_slide.shapes.add_table(
        4, 4, Inches(0.6), Inches(1.4), Inches(9.4), Inches(3.4)
    )
    table_shape.name = "合成表格"
    table = table_shape.table
    tbl_pr = table._tbl.tblPr
    tbl_pr.set("firstRow", "1")
    tbl_pr.set("bandRow", "1")
    tbl_pr.set("firstCol", "1")
    table_data = [
        ["区域", "收入", "同比", "负责人"],
        ["华东", "4,280", "+18.2%", "张敏"],
        ["华南", "3,150", "+9.4%", "李强"],
        ["合计 7,430", "", "+14.0%", "待复核"],
    ]
    fills = [
        ["DCE6F5", "FFFFFF", "F3F4F6", "FEF3C7"],
        ["FFFFFF", "F3F4F6", "FEF3C7", "DCE6F5"],
        ["F3F4F6", "FEF3C7", "DCE6F5", "FFFFFF"],
        ["DCE6F5", "", "FFFFFF", "EEF2F7"],
    ]
    for row_idx, row in enumerate(table_data):
        for col_idx, text in enumerate(row):
            if not text:
                continue
            cell = table.cell(row_idx, col_idx)
            cell.text = text
            cell.fill.solid()
            cell.fill.fore_color.rgb = RGBColor.from_string(fills[row_idx][col_idx])
            para = cell.text_frame.paragraphs[0]
            run = para.runs[0]
            run.font.name = "Arial"
            run.font.size = Pt(9 if row_idx == 0 else 10)
            run.font.bold = row_idx in (0, 3)
            run.font.color.rgb = RGBColor.from_string("1F2937")
    table.cell(3, 0).merge(table.cell(3, 1))
    _add_textbox(
        table_slide, 0.6, 6.5, 8.0, 0.4, "注：口径待审计。", name="表格注释",
        font="Arial", size=8, color="6B7280",
    )
    table_slide.notes_slide.notes_text_frame.text = "表格备注：保留合并与数据。"

    chart_slide = prs.slides.add_slide(blank)
    _add_textbox(
        chart_slide, 0.6, 0.25, 10.0, 0.7, "季度收入与毛利", name="图表标题",
        font="Comic Sans MS", size=13, bold=True,
    )
    chart_data = CategoryChartData()
    chart_data.categories = ["Q1", "Q2", "Q3"]
    chart_data.add_series("收入", (2100, 2440, 2670))
    chart_data.add_series("毛利", (630, 720, 845))
    chart_shape = chart_slide.shapes.add_chart(
        XL_CHART_TYPE.COLUMN_CLUSTERED,
        Inches(0.6),
        Inches(1.2),
        Inches(6.0),
        Inches(3.4),
        chart_data,
    )
    chart_shape.name = "合成图表"
    chart = chart_shape.chart
    chart.has_title = True
    chart.chart_title.text_frame.text = "收入 / 毛利（万元）"
    chart.has_legend = True
    chart.legend.position = XL_LEGEND_POSITION.BOTTOM
    chart.font.name = "Consolas"
    chart.font.size = Pt(8)
    _add_textbox(
        chart_slide, 7.2, 1.5, 4.5, 0.4, "单位：万元", name="图表注释一",
        font="Arial", size=9,
    )
    _add_textbox(
        chart_slide, 7.2, 2.1, 4.5, 0.4, "数据来源：ERP 导出（未审计）", name="图表注释二",
        font="Arial", size=9,
    )
    chart_slide.notes_slide.notes_text_frame.text = "图表备注：2 系列 3 分类保留。"

    picture_slide = prs.slides.add_slide(blank)
    _add_textbox(
        picture_slide, 0.6, 0.25, 10.0, 0.7, "门店改造前后对比", name="图片标题",
        font="Comic Sans MS", size=13, bold=True,
    )
    image_path = _make_synthetic_image(tmp_path / "synthetic.png")
    picture = picture_slide.shapes.add_picture(
        str(image_path), Inches(0.6), Inches(1.4), Inches(4.6), Inches(2.8)
    )
    picture.name = "合成图片-裁切旋转"
    picture._element.nvPicPr.cNvPr.set("descr", "合成图片替代文本")
    picture.crop_left = 0.1
    picture.crop_right = 0.18
    picture.crop_top = 0.06
    picture.crop_bottom = 0.12
    picture.rotation = 12.0
    long_body = (
        "本期门店改造覆盖华东 12 家、华南 8 家与西南 5 家门店，单店平均改造周期 21 天，"
        "改造后客流提升 17%，客单价提升 6.8%，但部分门店因动线调整导致高峰时段排队时间"
        "增加 2.4 分钟，需要在下季度重新评估冷柜摆放、收银台数量与导视系统，同时结合会员"
        "复购数据持续跟踪改造收益，避免一次性投入之后缺乏运营跟进。"
    )
    _add_textbox(
        picture_slide, 5.8, 1.5, 3.0, 0.85, long_body, name="图片正文",
        font="Arial", size=9,
    )
    _add_textbox(
        picture_slide, 6.1, 2.1, 3.0, 0.5, "重点：排队时长上升", name="图片要点",
        font="Arial", size=11, bold=True,
    )
    _add_textbox(
        picture_slide, 5.8, 4.8, 5.0, 0.4, "图 1 门店改造示意（裁切旋转）", name="图片图注",
        font="Arial", size=8,
    )
    picture_slide.notes_slide.notes_text_frame.text = "图片备注：裁切与旋转保留。"

    summary_slide = prs.slides.add_slide(blank)
    _add_textbox(
        summary_slide, 0.6, 0.5, 8.0, 0.8, "结论", name="结论标题",
        font="Arial", size=11, bold=True,
    )
    _add_textbox(
        summary_slide, 0.6, 2.2, 10.0, 0.6, "整体达成目标，交付仍需改进。", name="结论正文",
        font="Arial", size=10,
    )
    summary_slide.notes_slide.notes_text_frame.text = "结论备注：保留结论文本。"

    path = tmp_path / "native_source.pptx"
    prs.save(str(path))
    return path


def _clean_table_source(tmp_path: Path) -> Path:
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    blank = prs.slide_layouts[6]
    cover = prs.slides.add_slide(blank)
    _add_textbox(
        cover, 1.0, 2.0, 8.0, 1.0, "复杂页测试", name="封面",
        font="Microsoft YaHei", size=30, color="1B2B3A", bold=True,
    )
    content = prs.slides.add_slide(blank)
    _add_textbox(
        content, 0.8, 0.5, 8.0, 0.6, "含表格页", name="标题",
        font="Microsoft YaHei", size=24, color="1B2B3A", bold=True,
    )
    table = content.shapes.add_table(
        2, 2, Inches(0.8), Inches(2.0), Inches(5.0), Inches(1.5)
    ).table
    table.cell(0, 0).text = "指标"
    table.cell(0, 1).text = "值"
    table.cell(1, 0).text = "成功率"
    table.cell(1, 1).text = "68%"
    _add_textbox(
        content, 6.5, 2.2, 5.0, 0.8, "保留表格与文字", name="说明",
        font="Microsoft YaHei", size=18, color="1B2B3A",
    )
    path = tmp_path / "clean_table.pptx"
    prs.save(str(path))
    return path


def _text_element(
    element_id: str,
    text: str,
    *,
    left: float = 0.6,
    top: float = 0.3,
    width: float = 10.0,
    height: float = 0.8,
    font: str = "Arial",
    size: float = 10,
) -> SourceElement:
    return SourceElement(
        id=element_id,
        kind="text",
        name=element_id,
        left_in=left,
        top_in=top,
        width_in=width,
        height_in=height,
        paragraphs=[
            TextParagraph(
                text=text,
                runs=[
                    TextRun(
                        text=text,
                        font_name=font,
                        size_pt=size,
                        color_hex="1F2937",
                    )
                ]
            )
        ],
    )


def _assert_typography(prs: Presentation) -> None:
    for slide_idx, slide in enumerate(prs.slides, start=1):
        for shape in _shapes_flat(slide.shapes):
            frames = []
            if shape.has_text_frame:
                frames.append(shape.text_frame)
            if getattr(shape, "has_table", False):
                for row in shape.table.rows:
                    for cell in row.cells:
                        frames.append(cell.text_frame)
            for frame in frames:
                for para in frame.paragraphs:
                    for run in para.runs:
                        if not run.text.strip():
                            continue
                        r_pr = run._r.find(qn("a:rPr"))
                        names = [run.font.name]
                        for tag in ("a:ea", "a:cs"):
                            node = r_pr.find(qn(tag)) if r_pr is not None else None
                            names.append(node.get("typeface") if node is not None else None)
                        assert all(
                            name and is_font_family_allowed(name)
                            for name in names
                        ), f"P{slide_idx} 字体未统一 {names}：{run.text[:12]!r}"
                        assert run.font.name == FONT_FAMILY
                        assert run.font.size is not None
                        assert run.font.size.pt >= 13
            if getattr(shape, "has_chart", False):
                root = shape.chart._chartSpace
                for tag in ("a:defRPr", "a:rPr"):
                    for r_pr in root.iter(qn(tag)):
                        raw_sz = r_pr.get("sz")
                        assert raw_sz is not None
                        assert float(raw_sz) / 100.0 >= 13
                        typefaces = []
                        for font_tag in ("a:latin", "a:ea", "a:cs"):
                            node = r_pr.find(qn(font_tag))
                            assert node is not None
                            typeface = node.get("typeface")
                            assert typeface and is_font_family_allowed(typeface)
                            typefaces.append(typeface)
                        assert all(t == FONT_FAMILY for t in typefaces)


def _assert_native_fidelity(
    src_path: Path, out_path: Path, *, check_cell_fills: bool = False
) -> None:
    src = Presentation(str(src_path))
    out = Presentation(str(out_path))
    src_texts = _slide_texts(src)
    out_texts = _slide_texts(out)
    assert not (Counter(src_texts) - Counter(out_texts)), "输出丢失源文本"
    src_numbers = Counter(re.findall(r"\d[\d,.\-]*%?", _all_text(src)))
    out_numbers = Counter(re.findall(r"\d[\d,.\-]*%?", _all_text(out)))
    assert src_numbers == out_numbers
    src_notes = [
        slide.notes_slide.notes_text_frame.text if slide.has_notes_slide else ""
        for slide in src.slides
    ]
    out_notes = [
        slide.notes_slide.notes_text_frame.text if slide.has_notes_slide else ""
        for slide in out.slides
    ]
    assert out_notes == src_notes

    src_tables = [
        shape
        for slide in src.slides
        for shape in slide.shapes
        if getattr(shape, "has_table", False)
    ]
    out_tables = [
        shape
        for slide in out.slides
        for shape in slide.shapes
        if getattr(shape, "has_table", False)
    ]
    assert len(src_tables) == len(out_tables)
    for src_shape, out_shape in zip(src_tables, out_tables, strict=True):
        src_table = src_shape.table
        out_table = out_shape.table
        assert [
            [cell.text for cell in row.cells] for row in src_table.rows
        ] == [[cell.text for cell in row.cells] for row in out_table.rows]
        src_merges = sorted(
            (row_idx, col_idx, cell.span_height, cell.span_width)
            for row_idx, row in enumerate(src_table.rows)
            for col_idx, cell in enumerate(row.cells)
            if cell.is_merge_origin
            and (cell.span_height > 1 or cell.span_width > 1)
        )
        out_merges = sorted(
            (row_idx, col_idx, cell.span_height, cell.span_width)
            for row_idx, row in enumerate(out_table.rows)
            for col_idx, cell in enumerate(row.cells)
            if cell.is_merge_origin
            and (cell.span_height > 1 or cell.span_width > 1)
        )
        assert out_merges == src_merges

        def ratio(values: list[float]) -> list[float]:
            total = sum(values)
            return [round(value / total, 3) for value in values] if total else []

        assert ratio([col.width for col in src_table.columns]) == pytest.approx(
            ratio([col.width for col in out_table.columns]), abs=1e-3
        )
        assert ratio([row.height for row in src_table.rows]) == pytest.approx(
            ratio([row.height for row in out_table.rows]), abs=1e-3
        )
        style_xpath = "{http://schemas.openxmlformats.org/drawingml/2006/main}tableStyleId"
        src_style = src_table._tbl.tblPr.find(style_xpath)
        out_style = out_table._tbl.tblPr.find(style_xpath)
        assert (src_style.text if src_style is not None else None) == (
            out_style.text if out_style is not None else None
        )
        flags = (
            "firstRow",
            "bandRow",
            "firstCol",
            "lastCol",
            "bandCol",
            "lastRow",
            "rtl",
        )

        def flag_values(table, keys=flags) -> dict[str, bool]:
            pr = table._tbl.tblPr
            return {
                key: (pr.get(key) or "").strip().lower() in ("1", "true", "on")
                for key in keys
            }

        assert flag_values(src_table) == flag_values(out_table)
        if check_cell_fills:
            for row_idx, src_row in enumerate(src_table.rows):
                for col_idx, src_cell in enumerate(src_row.cells):
                    # Explicit source cell fills/colors must survive explicit rebuilds.
                    try:
                        fill_hex = str(src_cell.fill.fore_color.rgb)
                    except Exception:
                        fill_hex = None
                    if fill_hex is None or src_cell.is_spanned:
                        continue
                    out_cell = out_table.cell(row_idx, col_idx)
                    try:
                        out_fill = str(out_cell.fill.fore_color.rgb)
                    except Exception:
                        out_fill = None
                    assert out_fill == fill_hex
                    src_run = (
                        src_cell.text_frame.paragraphs[0].runs[0]
                        if src_cell.text_frame.paragraphs[0].runs
                        else None
                    )
                    out_run = (
                        out_cell.text_frame.paragraphs[0].runs[0]
                        if out_cell.text_frame.paragraphs[0].runs
                        else None
                    )
                    if src_run is not None and out_run is not None:
                        try:
                            src_color = str(src_run.font.color.rgb)
                            out_color = str(out_run.font.color.rgb)
                        except Exception:
                            src_color = out_color = None
                        if src_color is not None:
                            assert out_color == src_color

    src_charts = [
        shape
        for slide in src.slides
        for shape in slide.shapes
        if getattr(shape, "has_chart", False)
    ]
    out_charts = [
        shape
        for slide in out.slides
        for shape in slide.shapes
        if getattr(shape, "has_chart", False)
    ]
    assert len(src_charts) == len(out_charts)

    def chart_info(chart) -> tuple:
        plots = list(chart.plots)
        categories = [str(item) for item in plots[0].categories] if plots else []
        series = [
            (str(item.name), [float(value) for value in item.values])
            for item in chart.series
        ]
        title = chart.chart_title.text_frame.text if chart.has_title else None
        return str(chart.chart_type), categories, series, title

    for src_shape, out_shape in zip(src_charts, out_charts, strict=True):
        assert chart_info(src_shape.chart) == chart_info(out_shape.chart)
        assert out_shape.chart.has_legend == src_shape.chart.has_legend

    src_pictures = [
        shape
        for slide in src.slides
        for shape in _shapes_flat(slide.shapes)
        if shape.shape_type == 13
    ]
    out_pictures = [
        shape
        for slide in out.slides
        for shape in _shapes_flat(slide.shapes)
        if shape.shape_type == 13
    ]
    assert len(src_pictures) == len(out_pictures)
    for src_pic, out_pic in zip(src_pictures, out_pictures, strict=True):
        assert hashlib.sha256(src_pic.image.blob).hexdigest() == hashlib.sha256(
            out_pic.image.blob
        ).hexdigest()
        assert out_pic.name == src_pic.name
        assert out_pic.rotation == pytest.approx(src_pic.rotation, abs=0.01)
        assert out_pic.crop_left == pytest.approx(src_pic.crop_left, abs=1e-3)
        assert out_pic.crop_right == pytest.approx(src_pic.crop_right, abs=1e-3)
        assert out_pic.crop_top == pytest.approx(src_pic.crop_top, abs=1e-3)
        assert out_pic.crop_bottom == pytest.approx(src_pic.crop_bottom, abs=1e-3)
        assert out_pic._element.nvPicPr.cNvPr.get("descr") == (
            src_pic._element.nvPicPr.cNvPr.get("descr")
        )


def test_rf027_extracts_table_cell_styles_and_chart_font(tmp_path: Path) -> None:
    src = _native_source(tmp_path)
    ir = extract_deck(src, preserve_theme_shapes=True)
    assert ir.validate() == []
    table = next(
        element for slide in ir.slides for element in slide.elements
        if element.kind == "table"
    )
    assert len(table.table_cell_styles) == 4
    assert table.table_cell_styles[0][0].fill_hex == "DCE6F5"
    assert table.table_cell_styles[0][0].font_name == "Arial"
    assert table.table_cell_styles[0][0].font_size_pt == 9.0
    assert table.table_cell_styles[0][0].bold is True
    assert table.table_cell_styles[1][0].font_size_pt == 10.0
    chart = next(
        element for slide in ir.slides for element in slide.elements
        if element.kind == "chart"
    )
    assert chart.chart_font_name == "Consolas"
    assert chart.chart_font_size_pt == 8.0


def test_rf027_native_spec_deterministic_and_uses_layout_tokens(
    tmp_path: Path,
) -> None:
    src = _native_source(tmp_path)
    first = plan_deck(src, strategy="optimize", preserve_theme_shapes=True)
    second = plan_deck(src, strategy="optimize", preserve_theme_shapes=True)
    assert first.to_json() == second.to_json()
    assert first.fallbacks == []
    modes = [
        page.optimized_page["mode"] if page.optimized_page else None
        for page in first.pages
    ]
    assert modes == [
        SPARSE_OPTIMIZE_MODE,
        NATIVE_OPTIMIZE_MODE,
        NATIVE_OPTIMIZE_MODE,
        NATIVE_OPTIMIZE_MODE,
        SPARSE_OPTIMIZE_MODE,
    ]
    table_spec = first.pages[1].optimized_page
    assert table_spec is not None
    assert table_spec["skeleton"] == LAYOUT_OPTIMIZE_SKELETON
    assert table_spec["roles"] == {
        "p2:s1": "title",
        "p2:s2": "native_table",
        "p2:s3": "note",
    }
    assert table_spec["stats"]["native_objects"] == 1
    table_entry = next(
        entry for entry in table_spec["elements"] if entry["kind"] == "table"
    )
    assert "preserve_native" in table_entry["actions"]
    assert table_entry["sizes_after_pt"] == [18.0]
    chart_entry = next(
        entry
        for entry in first.pages[2].optimized_page["elements"]
        if entry["kind"] == "chart"
    )
    assert chart_entry["sizes_before_pt"] == [8.0]
    assert chart_entry["sizes_after_pt"] == [14.0]
    assert chart_entry["size_changed"] is True
    assert first.pages[3].optimized_page["roles"]["p4:s2"] == "native_picture"
    assert first.pages[3].optimized_page["roles"]["p4:s3"] == "body"
    assert first.pages[3].optimized_page["roles"]["p4:s4"] == "key"
    assert first.pages[3].optimized_page["roles"]["p4:s5"] == "caption"

    # Layout coordinates must come from NATIVE_LAYOUT tokens (base 13.333x7.5).
    ir = extract_deck(src, preserve_theme_shapes=True)
    table_slide = ir.slides[1]
    profile = load_template_profile(src)
    theme = theme_from_profile(profile, 13.333, 7.5)
    placements, reason = build_native_optimized_placements(
        table_slide,
        13.333,
        7.5,
        source_width_in=13.333,
        source_height_in=7.5,
        theme=theme,
    )
    assert reason == ""
    title_placement = next(
        placement
        for placement in placements
        if placement.text is not None and placement.source_id == "p2:s1"
    )
    assert title_placement.box == pytest.approx(
        (
            NATIVE_LAYOUT["title_x"],
            NATIVE_LAYOUT["title_y"],
            NATIVE_LAYOUT["title_w"],
            NATIVE_LAYOUT["title_h"],
        )
    )
    header = next(
        placement
        for placement in placements
        if placement.source_id == "__deco__:header-bar"
    )
    assert header.box == pytest.approx(
        (
            NATIVE_LAYOUT["header_bar_x"],
            NATIVE_LAYOUT["header_bar_y"],
            NATIVE_LAYOUT["header_bar_w"],
            NATIVE_LAYOUT["header_bar_h"],
        )
    )
    table_placement = next(
        placement for placement in placements if placement.kind == "table"
    )
    assert table_placement.box[0] == pytest.approx(NATIVE_LAYOUT["content_x"])
    assert table_placement.box[2] == pytest.approx(NATIVE_LAYOUT["content_w"])
    note_placement = next(
        placement
        for placement in placements
        if placement.source_id == "p2:s3"
    )
    assert (
        note_placement.box[1] + note_placement.box[3]
        <= NATIVE_LAYOUT["content_bottom"] + 0.01
    )


def test_rf027_synthetic_native_transform_fidelity_and_quality(
    tmp_path: Path,
) -> None:
    src = _native_source(tmp_path)
    before = _sha(src)
    plan = plan_deck(src, strategy="optimize", preserve_theme_shapes=True)
    out = tmp_path / "out" / "native_optimized.pptx"
    report = transform_deck(
        src,
        out,
        plan=plan,
        strategy="optimize",
        preserve_theme_shapes=True,
        verify_quality=True,
    )
    assert _sha(src) == before
    assert report.slides_written == 5
    assert report.coverage == {
        "total": 17,
        "preserved": 17,
        "unsupported": 0,
        "needs_user": 0,
    }
    assert report.fallbacks == []
    assert report.notes_migrated == 5
    assert report.media_reused == 1
    assert all(mapping.status == "preserved" for mapping in report.mappings)
    assert validate_pptx_package(out).ok
    rebuilt = Presentation(str(out))
    assert run_gates(rebuilt).issues == []
    _assert_native_fidelity(src, out, check_cell_fills=True)
    _assert_typography(rebuilt)
    # All source pages must stay on one target page each and preserve roles.
    assert [page.target_pages for page in plan.pages] == [[1], [2], [3], [4], [5]]
    assert [page.role_hint for page in plan.pages] == [
        "cover",
        "content",
        "content",
        "content",
        "summary",
    ]

    quality = report.quality
    assert quality is not None
    assert quality["ok"] is True
    assert quality["static"]["status"] == "passed"
    assert quality["static"]["issues"] == []
    assert quality["ooxml"]["status"] == "passed"
    assert quality["visual"]["roles"] == [
        "cover",
        "content",
        "content",
        "content",
        "summary",
    ]
    if HAS_RENDER_TOOLS:
        assert quality["render"] == "passed"
        assert quality["visual"]["status"] == "passed"
        assert len(quality["visual"]["pages"]) == 5
        thresholds = {
            "cover": (0.02, 0.72),
            "content": (0.15, 0.28),
            "summary": (0.02, 0.60),
        }
        for page in quality["visual"]["pages"]:
            minimum_ink, maximum_blank = thresholds[page["role"]]
            assert page["ink_ratio"] >= minimum_ink
            assert page["max_empty_ratio"] <= maximum_blank
            assert page["issues"] == []
        pngs = preview_pptx(out, tmp_path / "png", dpi=110)
        visual = run_visual_gates(
            pngs, roles=["cover", "content", "content", "content", "summary"]
        )
        assert visual.ok, visual.issues
    else:
        assert quality["render"] == "unavailable"
        assert quality["visual"]["status"] == "unavailable"
        assert quality["visual"]["pages"] == []


def test_rf027_theme_mixed_page_layout_optimize_native(tmp_path: Path) -> None:
    src = FIXTURES_DIR / "theme_card_audit_ugly.pptx"
    plan = plan_deck(src, strategy="optimize", preserve_theme_shapes=True)
    assert plan.fallbacks == []
    page = plan.pages[2]
    assert page.action == "redesign"
    assert page.skeleton == LAYOUT_OPTIMIZE_SKELETON
    spec = page.optimized_page
    assert spec is not None
    assert spec["mode"] == LAYOUT_OPTIMIZE_MODE
    assert spec["roles"]["p3:s4"] == "native_table"
    assert spec["roles"]["p3:s5"] == "native_chart"
    assert spec["stats"]["native_objects"] == 2
    table_entry = next(
        entry for entry in spec["elements"] if entry["kind"] == "table"
    )
    chart_entry = next(
        entry for entry in spec["elements"] if entry["kind"] == "chart"
    )
    assert table_entry["sizes_before_pt"] == [9.0, 10.0]
    assert table_entry["sizes_after_pt"] == [18.0]
    assert chart_entry["sizes_before_pt"] == [9.0]
    assert chart_entry["sizes_after_pt"] == [13.0]
    out = tmp_path / "out" / "theme_optimized.pptx"
    report = transform_deck(
        src,
        out,
        plan=plan,
        strategy="optimize",
        preserve_theme_shapes=True,
    )
    assert report.coverage["unsupported"] == 0
    assert report.coverage["needs_user"] == 0
    assert validate_pptx_package(out).ok
    source_ir = extract_deck(src, preserve_theme_shapes=True)
    source_slide = source_ir.slides[2]
    assert source_slide.role_hint == "content"
    rebuilt = Presentation(str(out))
    assert run_gates(rebuilt).issues == []
    _assert_typography(rebuilt)
    _assert_native_fidelity(src, out, check_cell_fills=True)
    src_prs = Presentation(str(src))
    style_count_before = len(
        list(src_prs.slides[2]._element.iter(qn("p:style")))
    )
    style_count_after = len(list(rebuilt.slides[2]._element.iter(qn("p:style"))))
    assert style_count_after == style_count_before
    assert style_count_before > 0


def test_rf027_clean_table_page_keeps_legacy_fallback(tmp_path: Path) -> None:
    src = _clean_table_source(tmp_path)
    ir = extract_deck(src, preserve_theme_shapes=True)
    spec, reason = build_optimized_page(
        ir.slides[1],
        13.333,
        7.5,
        preserve_theme_shapes=True,
        source_width_in=13.333,
        source_height_in=7.5,
    )
    assert spec is None
    assert reason == "含非文本对象（table）"
    plan = plan_deck(src, strategy="optimize", preserve_theme_shapes=True)
    table_page = plan.pages[1]
    assert table_page.action == "layout"
    assert table_page.optimized_page is None
    assert any(
        "未应用 optimize 重排" in note["message"] and "非文本对象" in note["message"]
        for note in plan.fallbacks
    )
    out = tmp_path / "out" / "clean_table_preserved.pptx"
    report = transform_deck(
        src,
        out,
        plan=plan,
        strategy="optimize",
        preserve_theme_shapes=True,
    )
    assert report.coverage["preserved"] == 4
    assert report.coverage["unsupported"] == 0
    assert validate_pptx_package(out).ok
    rebuilt = Presentation(str(out))
    assert any(
        getattr(shape, "has_table", False)
        for shape in rebuilt.slides[1].shapes
    )
    _assert_native_fidelity(src, out)


def test_rf027_default_and_non_opt_in_paths_stay_unchanged(tmp_path: Path) -> None:
    src = _native_source(tmp_path)
    ir = extract_deck(src, preserve_theme_shapes=True)
    for slide in ir.slides[1:4]:
        spec_default, reason_default = build_optimized_page(
            slide,
            13.333,
            7.5,
            preserve_theme_shapes=False,
            source_width_in=13.333,
            source_height_in=7.5,
        )
        assert spec_default is None
        assert "含非文本对象" in reason_default
    plan_default = plan_deck(src, strategy="optimize")
    assert plan_default.preserve_theme_shapes is False
    for page in plan_default.pages[1:4]:
        assert page.action in ("layout", "split")
        assert page.optimized_page is None
    assert any(
        "未应用 optimize 重排" in note["message"] and "非文本对象" in note["message"]
        for note in plan_default.fallbacks
    )
    out = tmp_path / "out" / "default_optimize_preserved.pptx"
    before = _sha(src)
    report = transform_deck(src, out, strategy="optimize")
    assert _sha(src) == before
    assert report.coverage["unsupported"] == 0
    assert report.coverage["needs_user"] == 0
    rebuilt = Presentation(str(out))
    assert any(
        getattr(shape, "has_table", False)
        for shape in rebuilt.slides[1].shapes
    )
    assert any(
        getattr(shape, "has_chart", False)
        for shape in rebuilt.slides[2].shapes
    )
    assert any(shape.shape_type == 13 for shape in rebuilt.slides[3].shapes)
    assert not (Counter(_slide_texts(Presentation(str(src)))) - Counter(
        _slide_texts(rebuilt)
    ))
    src_prs = Presentation(str(src))
    src_pictures = [
        shape
        for slide in src_prs.slides
        for shape in slide.shapes
        if shape.shape_type == 13
    ]
    out_pictures = [
        shape
        for slide in rebuilt.slides
        for shape in slide.shapes
        if shape.shape_type == 13
    ]
    assert len(out_pictures) == len(src_pictures)
    assert hashlib.sha256(src_pictures[0].image.blob).hexdigest() == hashlib.sha256(
        out_pictures[0].image.blob
    ).hexdigest()
    # Default preserve strategy keeps every page and all object types.
    preserve_plan = plan_deck(src, strategy="preserve")
    assert all(
        page.action in ("layout", "split") for page in preserve_plan.pages
    )
    assert all(page.optimized_page is None for page in preserve_plan.pages)
    preserve_out = tmp_path / "out" / "preserve.pptx"
    preserve_report = transform_deck(src, preserve_out, strategy="preserve")
    assert preserve_report.slides_written == 6
    assert preserve_report.notes_migrated == 5
    preserve_prs = Presentation(str(preserve_out))
    assert any(
        getattr(shape, "has_table", False)
        for shape in preserve_prs.slides[1].shapes
    )
    assert any(
        getattr(shape, "has_chart", False)
        for shape in preserve_prs.slides[2].shapes
    )
    assert any(shape.shape_type == 13 for shape in preserve_prs.slides[3].shapes)


def test_rf027_native_error_paths_fall_back_explicitly(tmp_path: Path) -> None:
    title = _text_element("p1:s1", "标题")
    picture = SourceElement(
        id="p1:s2",
        kind="picture",
        name="图",
        left_in=1.0,
        top_in=1.6,
        width_in=4.0,
        height_in=2.5,
        media_part="ppt/media/image1.png",
        media_sha256="a" * 64,
    )
    huge_text = _text_element(
        "p1:s3",
        "超长文本" * 1200,
        left=5.8,
        top=1.6,
        width=5.0,
        height=1.0,
        size=9,
    )
    huge_slide = SourceSlide(
        index=1,
        layout_name="Blank",
        role_hint="content",
        elements=[title, picture, huge_text],
    )
    spec, reason = _build_native_content_spec(huge_slide, 13.333, 7.5)
    assert spec is None
    assert "超出安全区域容量" in reason or "标题" in reason

    missing_geometry = SourceElement(
        id="p1:s2",
        kind="table",
        name="缺坐标表格",
        table_rows=[["甲", "乙"], ["1", "2"]],
    )
    slide_missing = SourceSlide(
        index=1,
        layout_name="Blank",
        role_hint="content",
        elements=[title, missing_geometry],
    )
    spec, reason = build_optimized_page(
        slide_missing, 13.333, 7.5, preserve_theme_shapes=True
    )
    assert spec is None
    assert "几何信息" in reason

    slide_background = SourceSlide(
        index=1,
        layout_name="Blank",
        role_hint="content",
        background_state="gradient",
        elements=[title, picture],
    )
    spec, reason = _build_native_content_spec(slide_background, 13.333, 7.5)
    assert spec is None
    assert "背景" in reason

    degraded = replace(picture, degradation_note="图片颜色无法解析")
    slide_degraded = SourceSlide(
        index=1,
        layout_name="Blank",
        role_hint="content",
        elements=[title, degraded],
    )
    spec, reason = build_optimized_page(
        slide_degraded, 13.333, 7.5, preserve_theme_shapes=True
    )
    assert spec is None
    assert "含不支持/降级对象" in reason

    no_title = SourceSlide(
        index=1,
        layout_name="Blank",
        role_hint="content",
        elements=[picture],
    )
    spec, reason = _build_native_content_spec(no_title, 13.333, 7.5)
    assert spec is None
    assert "标题" in reason

    # An unprocessable page falls back explicitly in plan/transform without loss.
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    blank = prs.slide_layouts[6]
    first = prs.slides.add_slide(blank)
    _add_textbox(
        first, 0.6, 1.0, 8.0, 0.8, "封面", font="Arial", size=13
    )
    second = prs.slides.add_slide(blank)
    _add_textbox(
        second, 0.6, 0.3, 10.0, 0.8, "超长文本页", font="Arial", size=13
    )
    _add_textbox(
        second, 5.8, 1.6, 5.0, 1.0, "超长文本" * 1200,
        font="Arial", size=9,
    )
    _add_textbox(
        second, 0.6, 1.6, 4.0, 2.0, "保留侧栏文本", font="Arial", size=9
    )
    second.notes_slide.notes_text_frame.text = "错误路径备注"
    src = tmp_path / "huge_source.pptx"
    prs.save(str(src))
    plan = plan_deck(src, strategy="optimize", preserve_theme_shapes=True)
    assert any(
        "未应用 optimize 重排" in note["message"]
        for note in plan.fallbacks
    )
    out = tmp_path / "out" / "huge_fallback.pptx"
    report = transform_deck(
        src,
        out,
        plan=plan,
        strategy="optimize",
        preserve_theme_shapes=True,
    )
    assert report.coverage["unsupported"] == 0
    rebuilt = Presentation(str(out))
    all_text = _all_text(rebuilt)
    assert "保留侧栏文本" in all_text
    assert "超长文本" in all_text
    assert any(
        notes.notes_text_frame.text == "错误路径备注"
        for slide in rebuilt.slides
        for notes in [slide.notes_slide]
        if slide.has_notes_slide
    )


def test_rf027_tampered_spec_is_rejected(tmp_path: Path) -> None:
    src = _native_source(tmp_path)
    plan = plan_deck(src, strategy="optimize", preserve_theme_shapes=True)
    table_page = deepcopy(plan.pages[1])
    assert table_page.optimized_page is not None
    table_page.optimized_page["roles"]["p2:s2"] = "text"
    bad_pages = list(plan.pages)
    bad_pages[1] = table_page
    bad_plan = replace(plan, pages=bad_pages)
    with pytest.raises(ValueError, match="优化规格与源内容不一致"):
        transform_deck(
            src,
            tmp_path / "out" / "tampered.pptx",
            plan=bad_plan,
            strategy="optimize",
            preserve_theme_shapes=True,
        )


def test_rf027_golden_fixtures_regression(tmp_path: Path) -> None:
    for name in GOLDEN_FIXTURES:
        src = FIXTURES_DIR / f"{name}.pptx"
        assert src.exists()
        before = _sha(src)
        plan = plan_deck(src, strategy="optimize", preserve_theme_shapes=True)
        assert plan.fallbacks == [], (name, plan.fallbacks)
        assert all(page.action == "redesign" for page in plan.pages)
        assert all(page.needs_user == [] for page in plan.pages)
        if name == "theme_card_audit_ugly":
            assert all(
                page.optimized_page["mode"] == LAYOUT_OPTIMIZE_MODE
                for page in plan.pages
            )
            assert plan.pages[2].optimized_page["roles"]["p3:s4"] == "native_table"
            assert plan.pages[2].optimized_page["roles"]["p3:s5"] == "native_chart"
        else:
            assert plan.pages[0].optimized_page["mode"] == SPARSE_OPTIMIZE_MODE
            assert plan.pages[1].skeleton == "track"
            for page_idx in (2, 3, 4):
                page = plan.pages[page_idx]
                assert page.skeleton == LAYOUT_OPTIMIZE_SKELETON
                assert page.optimized_page["mode"] == NATIVE_OPTIMIZE_MODE
                roles = page.optimized_page["roles"]
                assert any(
                    role.startswith("native_")
                    for role in roles.values()
                )
            assert plan.pages[5].optimized_page["mode"] == SPARSE_OPTIMIZE_MODE
        out = tmp_path / "out" / f"{name}_optimized.pptx"
        report = transform_deck(
            src,
            out,
            plan=plan,
            strategy="optimize",
            preserve_theme_shapes=True,
        )
        assert _sha(src) == before
        assert report.coverage["unsupported"] == 0
        assert report.coverage["needs_user"] == 0
        assert report.coverage["preserved"] == report.coverage["total"]
        assert report.fallbacks == []
        assert report.notes_migrated == len(plan.pages)
        assert all(mapping.status == "preserved" for mapping in report.mappings)
        assert validate_pptx_package(out).ok
        rebuilt = Presentation(str(out))
        assert run_gates(rebuilt).issues == []
        _assert_native_fidelity(src, out, check_cell_fills=True)
        _assert_typography(rebuilt)
        if name == "quarterly_review_ugly":
            # Rendering-heavy acceptance for all four fixtures lives in the local
            # Golden A acceptance record; the suite still exercises one real render
            # branch when LibreOffice/poppler are available and deterministic static
            # assertions otherwise.
            if HAS_RENDER_TOOLS:
                quality = verify_delivery_quality(
                    out, roles=FIXTURE_ROLES[name]
                )
                assert quality["ok"] is True, quality["blocking"]
                assert quality["render"] == "passed"
                assert quality["visual"]["status"] == "passed"
                assert len(quality["visual"]["pages"]) == len(
                    FIXTURE_ROLES[name]
                )
                assert [page["role"] for page in quality["visual"]["pages"]] == (
                    FIXTURE_ROLES[name]
                )
                for page in quality["visual"]["pages"]:
                    assert page["issues"] == []
                    if page["role"] == "cover":
                        assert page["ink_ratio"] >= 0.02
                        assert page["max_empty_ratio"] <= 0.72
                    elif page["role"] == "summary":
                        assert page["ink_ratio"] >= 0.02
                        assert page["max_empty_ratio"] <= 0.60
                    else:
                        assert page["ink_ratio"] >= 0.15
                        assert page["max_empty_ratio"] <= 0.28
            else:
                assert report.quality is None
                assert rebuilt.slides is not None


def test_rf027_static_gate_covers_table_and_chart_fonts(tmp_path: Path) -> None:
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    table = slide.shapes.add_table(
        1, 1, Inches(0.6), Inches(1.0), Inches(4.0), Inches(1.0)
    ).table
    cell = table.cell(0, 0)
    cell.text = "低字号非雅黑"
    run = cell.text_frame.paragraphs[0].runs[0]
    run.font.name = "Consolas"
    run.font.size = Pt(9)
    data = CategoryChartData()
    data.categories = ["Q1", "Q2"]
    data.add_series("收入", (10, 20))
    chart_shape = slide.shapes.add_chart(
        XL_CHART_TYPE.COLUMN_CLUSTERED,
        Inches(5.5),
        Inches(1.0),
        Inches(6.0),
        Inches(3.5),
        data,
    )
    chart = chart_shape.chart
    chart.font.name = "Consolas"
    chart.font.size = Pt(8)
    path = tmp_path / "bad_native.pptx"
    prs.save(str(path))
    report = run_gates(Presentation(str(path)))
    assert any("表格字体非" in issue for issue in report.issues)
    assert any("表格字号" in issue for issue in report.issues)
    assert any(
        "图表" in issue and "字体非" in issue for issue in report.issues
    )
    assert any("图表" in issue and "字号" in issue for issue in report.issues)


def test_rf027_verify_quality_without_render_tools_branch(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    src = _native_source(tmp_path)
    plan = plan_deck(src, strategy="optimize", preserve_theme_shapes=True)
    out = tmp_path / "out" / "native_no_render_tools.pptx"
    monkeypatch.setattr(
        "pptforge.refine.quality._missing_render_tools",
        lambda: ["soffice", "pdftoppm"],
    )
    report = transform_deck(
        src,
        out,
        plan=plan,
        strategy="optimize",
        preserve_theme_shapes=True,
        verify_quality=True,
    )
    quality = report.quality
    assert quality is not None
    assert quality["ok"] is True
    assert quality["static"]["status"] == "passed"
    assert quality["ooxml"]["status"] == "passed"
    assert quality["render"] == "unavailable"
    assert quality["visual"]["status"] == "unavailable"
    assert quality["visual"]["pages"] == []
    assert "跳过真实渲染" in quality["visual"]["reason"]
    assert any("待渲染验证" in note for note in quality["notes"])
