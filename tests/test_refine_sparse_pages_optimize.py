"""RF-026 regression: opt-in sparse cover/summary semantic optimize."""

from __future__ import annotations

import hashlib
import io
import json
import shutil
import xml.etree.ElementTree as ET
import zipfile
from copy import deepcopy
from dataclasses import replace
from pathlib import Path

import pytest
from PIL import Image
from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.dml.color import RGBColor
from pptx.enum.chart import XL_CHART_TYPE
from pptx.enum.dml import MSO_FILL_TYPE
from pptx.enum.shapes import MSO_SHAPE
from pptx.oxml import parse_xml
from pptx.oxml.ns import qn
from pptx.util import Inches, Pt

from pptforge.engine.preview import preview_pptx
from pptforge.engine.renderer import Renderer, render_deck
from pptforge.engine.skeletons import COVER_LAYOUT, SUMMARY_LAYOUT, _background_slide
from pptforge.gates.checks import _contrast_ratio, _slide_background_hex, run_gates
from pptforge.gates.ooxml import validate_pptx_package
from pptforge.gates.visual import run_visual_gates
from pptforge.models import Deck, Item, Page
from pptforge.refine.extract import extract_deck
from pptforge.refine.ir import (
    ChartSeriesData,
    SourceElement,
    SourceSlide,
    TextParagraph,
    TextRun,
)
from pptforge.refine.optimize import (
    COVER_OPTIMIZE_SKELETON,
    LAYOUT_OPTIMIZE_MODE,
    LAYOUT_OPTIMIZE_SKELETON,
    SPARSE_OPTIMIZE_MODE,
    SUMMARY_OPTIMIZE_SKELETON,
    _build_sparse_page_spec,
    build_layout_optimized_placements,
    build_optimized_page,
    optimized_page_model,
    theme_from_profile,
)
from pptforge.refine.plan import plan_deck
from pptforge.refine.template import load_template_profile
from pptforge.refine.transform import transform_deck
from pptforge.theme import FontScale, LayoutSpec, Palette, Theme

HAS_RENDER_TOOLS = (
    shutil.which("soffice") is not None and shutil.which("pdftoppm") is not None
)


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
    color: str = "1F2937",
    bold: bool = False,
) -> None:
    box = slide.shapes.add_textbox(
        Inches(left), Inches(top), Inches(width), Inches(height)
    )
    run = box.text_frame.paragraphs[0].add_run()
    run.text = text
    run.font.name = font
    run.font.size = Pt(size)
    run.font.bold = bold
    run.font.color.rgb = RGBColor.from_string(color)


def _set_shape_text(
    shape,
    text: str,
    *,
    color: str = "FFFFFF",
    size: float = 18,
) -> None:
    shape.text_frame.clear()
    run = shape.text_frame.paragraphs[0].add_run()
    run.text = text
    run.font.name = "Microsoft YaHei"
    run.font.size = Pt(size)
    run.font.color.rgb = RGBColor.from_string(color)


def _blank_deck() -> Presentation:
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    return prs


def _sparse_source(tmp_path: Path, name: str = "sparse.pptx") -> Path:
    prs = _blank_deck()
    cover = prs.slides.add_slide(prs.slide_layouts[6])
    _text(
        cover,
        0.8,
        0.9,
        8.0,
        0.7,
        "2026 Q3 经营复盘（草稿版）",
        font="Calibri",
        size=15,
        color="7C3AED",
        bold=True,
    )
    _text(
        cover,
        0.8,
        1.6,
        8.0,
        0.4,
        "汇报人：运营部 · 内部临时稿 · 目标 12.5%",
        font="Arial",
        size=10,
        color="6B7280",
    )
    _text(
        cover,
        0.8,
        6.9,
        6.0,
        0.35,
        "2026-10-08 · 内部评审用",
        font="Arial",
        size=8,
        color="9CA3AF",
    )
    cover.notes_slide.notes_text_frame.text = "封面备注：保留元信息与数字 12.5%。"
    summary = prs.slides.add_slide(prs.slide_layouts[6])
    _text(
        summary,
        0.8,
        0.6,
        7.5,
        0.5,
        "结论（待补充）",
        font="Calibri",
        size=11,
        color="0F766E",
    )
    _text(
        summary,
        0.9,
        6.4,
        7.0,
        0.6,
        "整体达成收入目标 104.8%，但交付与门店体验仍需专项改进。",
        font="Arial",
        size=10,
        color="1F2937",
    )
    summary.notes_slide.notes_text_frame.text = "结论备注：数字 104.8% 与术语门店体验保留。"
    path = tmp_path / name
    prs.save(str(path))
    return path


def _cover_with_meta_lines(tmp_path: Path, count: int) -> Path:
    prs = _blank_deck()
    cover = prs.slides.add_slide(prs.slide_layouts[6])
    _text(cover, 0.8, 0.8, 8.0, 0.8, "封面标题", size=28, bold=True)
    for idx in range(count):
        _text(
            cover,
            0.8,
            5.6 + idx * 0.35,
            6.0,
            0.3,
            f"元信息 {idx + 1}",
            size=8,
        )
    cover.notes_slide.notes_text_frame.text = "元信息回退备注"
    path = tmp_path / f"cover_meta_{count}.pptx"
    prs.save(str(path))
    return path


def _summary_with_long_claim(tmp_path: Path, count: int) -> Path:
    prs = _blank_deck()
    cover = prs.slides.add_slide(prs.slide_layouts[6])
    _text(cover, 0.8, 0.8, 8.0, 0.8, "封面标题", size=28, bold=True)
    summary = prs.slides.add_slide(prs.slide_layouts[6])
    _text(summary, 0.8, 0.2, 6.0, 0.6, "结论", size=24, bold=True)
    _text(
        summary,
        0.8,
        6.0,
        8.0,
        0.5,
        "结论要点" * (count * 100),
        size=14,
    )
    path = tmp_path / f"summary_long_{count}.pptx"
    prs.save(str(path))
    return path


def _texts_by_slide(path: Path) -> list[list[str]]:
    prs = Presentation(str(path))
    result: list[list[str]] = []
    for slide in prs.slides:
        paragraphs: list[str] = []
        for shape in slide.shapes:
            if not shape.has_text_frame:
                continue
            for paragraph in shape.text_frame.paragraphs:
                text = paragraph.text
                if text.strip():
                    paragraphs.append(text)
        result.append(paragraphs)
    return result


def _tiny_png(path: Path) -> Path:
    if not path.exists():
        Image.new("RGB", (32, 32), (31, 111, 235)).save(path)
    return path


def _add_non_text(slide, kind: str, png: Path) -> None:
    if kind in ("picture", "mixed"):
        slide.shapes.add_picture(
            str(png), Inches(0.8), Inches(2.5), Inches(2.0), Inches(2.0)
        )
    if kind in ("table", "mixed"):
        left = 3.1 if kind == "mixed" else 0.8
        table = slide.shapes.add_table(
            2, 2, Inches(left), Inches(2.5), Inches(4.0), Inches(1.8)
        ).table
        table.cell(0, 0).text = "指标"
        table.cell(0, 1).text = "值"
        table.cell(1, 0).text = "达成率"
        table.cell(1, 1).text = "104.8%"
    if kind in ("chart", "mixed"):
        left = 7.5 if kind == "mixed" else 0.8
        data = CategoryChartData()
        data.categories = ["Q1", "Q2"]
        data.add_series("收入", (12.5, 18.0))
        slide.shapes.add_chart(
            XL_CHART_TYPE.COLUMN_CLUSTERED,
            Inches(left),
            Inches(2.5),
            Inches(4.5),
            Inches(3.0),
            data,
        )


def _non_text_cover_source(tmp_path: Path, kind: str) -> Path:
    png = _tiny_png(tmp_path / "tiny.png")
    prs = _blank_deck()
    cover = prs.slides.add_slide(prs.slide_layouts[6])
    _text(
        cover,
        0.8,
        0.4,
        11.0,
        0.8,
        "带非文本对象的封面",
        font="Microsoft YaHei",
        size=24,
        color="0B1F3A",
        bold=True,
    )
    _text(
        cover,
        0.8,
        1.3,
        11.0,
        0.5,
        "副标题 104.8%",
        font="Microsoft YaHei",
        size=14,
        color="4B5563",
    )
    _add_non_text(cover, kind, png)
    cover.notes_slide.notes_text_frame.text = f"非文本回归备注 {kind}"
    path = tmp_path / f"non_text_{kind}.pptx"
    prs.save(str(path))
    return path


def _cover_with_long_subtitle(tmp_path: Path) -> Path:
    long_text = "长副标题" * 60
    prs = _blank_deck()
    cover = prs.slides.add_slide(prs.slide_layouts[6])
    _text(cover, 0.8, 0.8, 8.0, 0.8, "封面标题", size=28, bold=True)
    _text(cover, 0.8, 1.9, 11.0, 2.5, long_text, size=10)
    _text(cover, 0.8, 6.9, 6.0, 0.35, "2026-10-08", size=8)
    cover.notes_slide.notes_text_frame.text = "长副标题回退备注"
    path = tmp_path / "cover_long_subtitle.pptx"
    prs.save(str(path))
    return path


def _text_element(eid: str, text: str, *, top: float = 0.5) -> SourceElement:
    run = TextRun(
        text=text,
        font_name="Microsoft YaHei",
        size_pt=16,
        color_hex="0F766E",
    )
    return SourceElement(
        id=eid,
        kind="text",
        name=eid,
        left_in=0.8,
        top_in=top,
        width_in=8.0,
        height_in=0.5,
        paragraphs=[TextParagraph(text=text, runs=[run])],
    )


def _non_text_element(kind: str, eid: str = "p2:s9") -> SourceElement:
    if kind == "table":
        return SourceElement(
            id=eid,
            kind="table",
            name="数据表",
            left_in=1.0,
            top_in=2.0,
            width_in=4.0,
            height_in=2.0,
            table_rows=[["指标", "值"], ["达成率", "104.8%"]],
        )
    if kind == "picture":
        return SourceElement(
            id=eid,
            kind="picture",
            name="图片",
            left_in=1.0,
            top_in=2.0,
            width_in=2.0,
            height_in=2.0,
        )
    return SourceElement(
        id=eid,
        kind="chart",
        name="图表",
        left_in=1.0,
        top_in=2.0,
        width_in=4.0,
        height_in=3.0,
        chart_title="收入趋势",
        chart_categories=["Q1"],
        chart_series=[ChartSeriesData(label="收入", values=[12.5])],
    )


def _shared_layout_sparse_source(tmp_path: Path, layout_name: str) -> Path:
    prs = _blank_deck()
    prs.slide_layouts[5].name = layout_name
    layout = prs.slide_layouts[5]
    cover = prs.slides.add_slide(layout)
    for shape in list(cover.shapes):
        if shape.is_placeholder:
            sp = shape._element
            sp.getparent().remove(sp)
    _text(cover, 0.8, 0.9, 8.0, 0.7, "自定义版式封面", size=15, bold=True)
    _text(cover, 0.8, 1.6, 8.0, 0.4, "副标题 12.5%", size=10)
    _text(cover, 0.8, 6.9, 6.0, 0.35, "2026-10-08", size=8)
    cover.notes_slide.notes_text_frame.text = "自定义版式封面备注"
    summary = prs.slides.add_slide(layout)
    for shape in list(summary.shapes):
        if shape.is_placeholder:
            sp = shape._element
            sp.getparent().remove(sp)
    _text(summary, 0.8, 0.6, 7.5, 0.5, "结论", size=11)
    _text(summary, 0.9, 6.4, 7.0, 0.6, "达成目标 104.8%", size=10)
    summary.notes_slide.notes_text_frame.text = "自定义版式结论备注"
    path = tmp_path / f"layout_{layout_name.replace(' ', '_')}.pptx"
    prs.save(str(path))
    return path


def _rewrite_theme_colors(pptx: Path, colors: dict[str, str]) -> None:
    a_ns = "http://schemas.openxmlformats.org/drawingml/2006/main"
    with zipfile.ZipFile(pptx) as zf:
        infos = zf.infolist()
        payload = {info.filename: zf.read(info.filename) for info in infos}
    theme_names = [
        name
        for name in payload
        if name.startswith("ppt/theme/theme") and name.endswith(".xml")
    ]
    assert theme_names
    root = ET.fromstring(payload[theme_names[0]])
    ns = {"a": a_ns}
    clr = root.find(".//a:clrScheme", ns)
    assert clr is not None
    for slot_name, value in colors.items():
        slot = clr.find(f"a:{slot_name}", ns)
        assert slot is not None
        for child in list(slot):
            slot.remove(child)
        srgb = ET.SubElement(slot, f"{{{a_ns}}}srgbClr")
        srgb.set("val", value)
    payload[theme_names[0]] = ET.tostring(
        root, xml_declaration=True, encoding="UTF-8"
    )
    tmp = pptx.with_suffix(".tmp")
    with zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as out:
        for info in infos:
            out.writestr(info, payload[info.filename])
    tmp.replace(pptx)


def _assert_slide_contrast(
    prs: Presentation, slide, *, min_ratio: float = 4.5
) -> str:
    bg_hex = _slide_background_hex(slide, prs.slide_width, prs.slide_height)
    assert bg_hex is not None
    seen = 0
    for shape in slide.shapes:
        if not shape.has_text_frame:
            continue
        for para in shape.text_frame.paragraphs:
            for run in para.runs:
                if not run.text.strip():
                    continue
                seen += 1
                ratio = _contrast_ratio(str(run.font.color.rgb), bg_hex)
                assert ratio >= min_ratio, (
                    f"对比度不足：fg={run.font.color.rgb} bg={bg_hex} ratio={ratio:.2f}"
                )
    assert seen > 0
    return bg_hex


def _set_bg_xml(root, bg_xml: str) -> None:
    c_sld = root.find(qn("p:cSld"))
    assert c_sld is not None
    existing = c_sld.find(qn("p:bg"))
    if existing is not None:
        c_sld.remove(existing)
    bg = parse_xml(
        '<p:bg xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" '
        'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
        'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
        f"{bg_xml}</p:bg>"
    )
    c_sld.insert(0, bg)


def _bg_solid_xml(color_xml: str) -> str:
    return (
        f"<p:bgPr><a:solidFill>{color_xml}</a:solidFill>"
        "<a:effectLst/></p:bgPr>"
    )


def _canvas_cover_source(
    tmp_path: Path,
    width_in: float,
    height_in: float,
    subtitle_top: float,
    meta_top: float,
    name: str,
) -> Path:
    prs = Presentation()
    prs.slide_width = Inches(width_in)
    prs.slide_height = Inches(height_in)
    cover = prs.slides.add_slide(prs.slide_layouts[6])
    _text(cover, 0.8, 0.6, 8.0, 0.8, "非默认画布封面", size=15, bold=True)
    _text(cover, 0.8, subtitle_top, 8.0, 0.5, "副标题文本", size=10)
    _text(cover, 0.8, meta_top, 8.0, 0.4, "元信息日期", size=8)
    cover.notes_slide.notes_text_frame.text = "非默认画布备注"
    path = tmp_path / name
    prs.save(str(path))
    return path


_GRAD_BG_XML = (
    '<p:bgPr><a:gradFill><a:gsLst>'
    '<a:gs pos="0"><a:srgbClr val="1F6FEB"/></a:gs>'
    '<a:gs pos="100000"><a:srgbClr val="0B1F3A"/></a:gs>'
    "</a:gsLst></a:gradFill><a:effectLst/></p:bgPr>"
)


def _art_bg_source(
    tmp_path: Path,
    level: str,
    *,
    blip_png: Path | None = None,
    name: str | None = None,
) -> Path:
    prs = _blank_deck()
    target = {
        "slide": None,
        "layout": prs.slide_layouts[6],
        "master": prs.slide_masters[0],
    }[level]
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    bg_target = slide._element if target is None else target._element
    if blip_png is not None:
        _image_part, r_id = slide.part.get_or_add_image_part(
            io.BytesIO(blip_png.read_bytes())
        )
        _set_bg_xml(
            bg_target,
            f"<p:bgPr><a:blipFill><a:blip r:embed=\"{r_id}\"/>"
            "<a:stretch><a:fillRect/></a:stretch></a:blipFill>"
            "<a:effectLst/></p:bgPr>",
        )
    else:
        _set_bg_xml(bg_target, _GRAD_BG_XML)
    _text(
        slide,
        0.8,
        0.8,
        8.0,
        0.7,
        "艺术背景封面",
        font="Microsoft YaHei",
        size=15,
        bold=True,
        color="FFFFFF",
    )
    _text(
        slide,
        0.8,
        1.6,
        8.0,
        0.4,
        "副标题 12.5%",
        font="Microsoft YaHei",
        size=10,
        color="FFFFFF",
    )
    _text(
        slide,
        0.8,
        6.9,
        6.0,
        0.35,
        "2026-10-08",
        font="Microsoft YaHei",
        size=8,
        color="FFFFFF",
    )
    slide.notes_slide.notes_text_frame.text = "艺术背景备注"
    path = tmp_path / (name or f"art_bg_{level}.pptx")
    prs.save(str(path))
    return path


def test_sparse_plan_is_opt_in_deterministic_and_preserves_defaults(
    tmp_path: Path,
) -> None:
    src = _sparse_source(tmp_path)
    before = _sha(src)

    default_plan = plan_deck(src)
    default_payload = json.loads(default_plan.to_json())
    assert all(page.optimized_page is None for page in default_plan.pages)
    assert all(page.action != "redesign" for page in default_plan.pages)
    assert "strategy" not in default_payload
    assert all("optimized_page" not in page for page in default_payload["pages"])

    preserve_opt_in = plan_deck(src, preserve_theme_shapes=True)
    assert preserve_opt_in.pages[0].action != "redesign"
    assert preserve_opt_in.pages[1].action != "redesign"
    assert preserve_opt_in.pages[0].optimized_page is None
    assert preserve_opt_in.pages[1].optimized_page is None

    legacy_optimize = plan_deck(src, strategy="optimize")
    assert legacy_optimize.pages[0].optimized_page is None
    assert legacy_optimize.pages[1].optimized_page is None
    assert legacy_optimize.pages[0].action != "redesign"
    assert legacy_optimize.pages[1].action != "redesign"

    plan = plan_deck(src, strategy="optimize", preserve_theme_shapes=True)
    repeat = plan_deck(src, strategy="optimize", preserve_theme_shapes=True)
    assert plan.pages[0].action == "redesign"
    assert plan.pages[0].skeleton == COVER_OPTIMIZE_SKELETON
    assert plan.pages[1].action == "redesign"
    assert plan.pages[1].skeleton == SUMMARY_OPTIMIZE_SKELETON
    cover_spec = plan.pages[0].optimized_page
    summary_spec = plan.pages[1].optimized_page
    assert cover_spec is not None and summary_spec is not None
    assert cover_spec["mode"] == SPARSE_OPTIMIZE_MODE
    assert cover_spec["title"] == "2026 Q3 经营复盘（草稿版）"
    assert cover_spec["subtitle"] == "汇报人：运营部 · 内部临时稿 · 目标 12.5%"
    assert cover_spec["items"] == [{"name": "2026-10-08 · 内部评审用", "desc": None}]
    assert cover_spec["claim"] is None
    assert summary_spec["mode"] == SPARSE_OPTIMIZE_MODE
    assert summary_spec["title"] == "结论（待补充）"
    assert summary_spec["subtitle"] is None
    assert summary_spec["items"] == [
        {
            "name": "整体达成收入目标 104.8%，但交付与门店体验仍需专项改进。",
            "desc": None,
        }
    ]
    assert cover_spec["stats"]["contrast_fixed"] == 0
    assert summary_spec["stats"]["contrast_fixed"] == 0
    assert plan.pages[0].optimized_page == repeat.pages[0].optimized_page
    assert plan.pages[1].optimized_page == repeat.pages[1].optimized_page
    assert plan.to_json() == repeat.to_json()
    assert plan.fallbacks == []
    assert plan.needs_user == []
    assert _sha(src) == before


def test_sparse_transform_preserves_all_text_numbers_notes_and_gates(
    tmp_path: Path,
) -> None:
    src = _sparse_source(tmp_path)
    before = _sha(src)
    plan = plan_deck(src, strategy="optimize", preserve_theme_shapes=True)
    out = tmp_path / "out" / "sparse_optimized.pptx"
    report = transform_deck(
        src,
        out,
        plan=plan,
        strategy="optimize",
        preserve_theme_shapes=True,
    )

    assert _sha(src) == before
    assert validate_pptx_package(out).ok
    assert report.slides_written == 2
    assert report.coverage == {
        "total": 5,
        "preserved": 5,
        "unsupported": 0,
        "needs_user": 0,
    }
    assert report.notes_migrated == 2
    assert report.fallbacks == []
    assert all(mapping.status == "preserved" for mapping in report.mappings)
    assert all("骨架重排" in mapping.note for mapping in report.mappings)
    assert any("副标题/元信息→副标题区" in m.note for m in report.mappings)
    assert any("元信息/日期→页脚元信息区" in m.note for m in report.mappings)
    assert any("结论要点→结论行" in m.note for m in report.mappings)

    rebuilt = Presentation(str(out))
    assert run_gates(rebuilt).ok, run_gates(rebuilt).issues
    assert len(rebuilt.slides) == 2

    paragraphs = _texts_by_slide(out)
    expected = [
        [
            "2026 Q3 经营复盘（草稿版）",
            "汇报人：运营部 · 内部临时稿 · 目标 12.5%",
            "2026-10-08 · 内部评审用",
        ],
        [
            "结论（待补充）",
            "整体达成收入目标 104.8%，但交付与门店体验仍需专项改进。",
        ],
    ]
    for actual, wanted in zip(paragraphs, expected, strict=True):
        assert actual == wanted
    all_text = "\n".join(text for page in paragraphs for text in page)
    for token in ("2026 Q3", "12.5%", "2026-10-08", "104.8%", "门店体验"):
        assert token in all_text

    for slide, note in zip(
        rebuilt.slides,
        [
            "封面备注：保留元信息与数字 12.5%。",
            "结论备注：数字 104.8% 与术语门店体验保留。",
        ],
        strict=True,
    ):
        assert slide.notes_slide.notes_text_frame.text == note
        for shape in slide.shapes:
            if shape.has_text_frame and shape.text_frame.text.strip():
                assert shape.text_frame.text.strip()

    rebuilt_ir = extract_deck(out, preserve_theme_shapes=True)
    for slide in rebuilt_ir.slides:
        for element in slide.elements:
            if element.kind != "text":
                continue
            for paragraph in element.paragraphs:
                for run in paragraph.runs:
                    assert run.font_name == "Microsoft YaHei"
                    if run.size_pt is not None:
                        assert run.size_pt >= 13

    quality_plan = plan_deck(
        src, strategy="optimize", preserve_theme_shapes=True
    )
    quality_out = tmp_path / "out" / "sparse_quality.pptx"
    transform_deck(
        src,
        quality_out,
        plan=quality_plan,
        strategy="optimize",
        preserve_theme_shapes=True,
    )
    assert run_gates(Presentation(str(quality_out))).ok


def test_sparse_optimize_uses_template_canvas_and_keeps_layout_inheritance(
    tmp_path: Path,
) -> None:
    src = _sparse_source(tmp_path)
    template = _blank_deck()
    template.slide_width = Inches(10)
    template_path = tmp_path / "template_43.pptx"
    template.save(str(template_path))

    plan = plan_deck(
        src,
        template=template_path,
        strategy="optimize",
        preserve_theme_shapes=True,
    )
    assert plan.pages[0].skeleton == COVER_OPTIMIZE_SKELETON
    assert plan.pages[1].skeleton == SUMMARY_OPTIMIZE_SKELETON
    out = tmp_path / "out" / "sparse_template.pptx"
    report = transform_deck(
        src,
        out,
        template=template_path,
        plan=plan,
        strategy="optimize",
        preserve_theme_shapes=True,
    )
    assert report.coverage["preserved"] == 5
    assert report.notes_migrated == 2
    assert report.fallbacks == []
    rebuilt = Presentation(str(out))
    assert rebuilt.slide_width == Inches(10)
    assert rebuilt.slide_height == Inches(7.5)
    assert run_gates(rebuilt).ok, run_gates(rebuilt).issues
    for slide in rebuilt.slides:
        assert slide.slide_layout.name == "Blank"
        for shape in slide.shapes:
            assert shape.left >= 0
            assert shape.top >= 0
            assert shape.left + shape.width <= rebuilt.slide_width + 1000
            assert shape.top + shape.height <= rebuilt.slide_height + 1000
    assert _texts_by_slide(out) == [
        [
            "2026 Q3 经营复盘（草稿版）",
            "汇报人：运营部 · 内部临时稿 · 目标 12.5%",
            "2026-10-08 · 内部评审用",
        ],
        [
            "结论（待补充）",
            "整体达成收入目标 104.8%，但交付与门店体验仍需专项改进。",
        ],
    ]


def test_sparse_multiparagraph_text_is_preserved_verbatim(tmp_path: Path) -> None:
    prs = _blank_deck()
    cover = prs.slides.add_slide(prs.slide_layouts[6])
    title_box = cover.shapes.add_textbox(
        Inches(0.8), Inches(1.0), Inches(8.0), Inches(1.2)
    )
    first = title_box.text_frame.paragraphs[0]
    run = first.add_run()
    run.text = "第一行标题"
    run.font.name = "Arial"
    run.font.size = Pt(16)
    second = title_box.text_frame.add_paragraph()
    run2 = second.add_run()
    run2.text = "第二行标题 12.5%"
    run2.font.name = "Arial"
    run2.font.size = Pt(16)
    _text(cover, 0.8, 6.8, 6.0, 0.4, "2026-10-08", size=9)
    _text(cover, 0.8, 2.8, 6.0, 0.4, "副标题", size=10)
    summary = prs.slides.add_slide(prs.slide_layouts[6])
    _text(summary, 0.8, 0.5, 6.0, 0.5, "结论", size=14)
    claim_box = summary.shapes.add_textbox(
        Inches(0.8), Inches(6.0), Inches(8.0), Inches(0.8)
    )
    claim_first = claim_box.text_frame.paragraphs[0]
    claim_run = claim_first.add_run()
    claim_run.text = "第一条结论 104.8%"
    claim_run.font.name = "Arial"
    claim_run.font.size = Pt(10)
    claim_second = claim_box.text_frame.add_paragraph()
    claim_run2 = claim_second.add_run()
    claim_run2.text = "补充说明保持原样。"
    claim_run2.font.name = "Arial"
    claim_run2.font.size = Pt(10)
    src = tmp_path / "multiparagraph.pptx"
    prs.save(str(src))

    plan = plan_deck(src, strategy="optimize", preserve_theme_shapes=True)
    assert plan.pages[0].optimized_page is not None
    assert plan.pages[0].optimized_page["title"] == "第一行标题\n第二行标题 12.5%"
    assert plan.pages[1].optimized_page is not None
    assert plan.pages[1].optimized_page["items"] == [
        {"name": "第一条结论 104.8%", "desc": "补充说明保持原样。"}
    ]
    out = tmp_path / "out" / "multiparagraph.pptx"
    report = transform_deck(
        src, out, plan=plan, strategy="optimize", preserve_theme_shapes=True
    )
    assert report.coverage["preserved"] == 5
    assert run_gates(Presentation(str(out))).ok
    paragraphs = _texts_by_slide(out)
    assert paragraphs[0] == [
        "第一行标题",
        "第二行标题 12.5%",
        "副标题",
        "2026-10-08",
    ]
    assert paragraphs[1] == [
        "结论",
        "第一条结论 104.8%",
        "补充说明保持原样。",
    ]


def test_sparse_transform_rejects_tampered_spec_without_artifact(
    tmp_path: Path,
) -> None:
    src = _sparse_source(tmp_path)
    plan = plan_deck(src, strategy="optimize", preserve_theme_shapes=True)
    tampered = deepcopy(plan)
    assert tampered.pages[0].optimized_page is not None
    tampered.pages[0].optimized_page["title"] = "篡改标题"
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

    summary_tampered = deepcopy(plan)
    assert summary_tampered.pages[1].optimized_page is not None
    summary_tampered.pages[1].optimized_page["items"][0]["name"] = "篡改结论"
    with pytest.raises(ValueError, match="优化规格与源内容不一致"):
        transform_deck(
            src,
            out,
            plan=summary_tampered,
            strategy="optimize",
            preserve_theme_shapes=True,
        )
    assert not out.exists()


def test_sparse_cover_meta_overflow_falls_back_to_layout_optimize(
    tmp_path: Path,
) -> None:
    src = _cover_with_meta_lines(tmp_path, 4)
    plan = plan_deck(src, strategy="optimize", preserve_theme_shapes=True)
    page = plan.pages[0]
    assert page.action == "redesign"
    assert page.skeleton == LAYOUT_OPTIMIZE_SKELETON
    assert page.optimized_page is not None
    assert page.optimized_page["mode"] == LAYOUT_OPTIMIZE_MODE
    assert not any(
        item.get("code") == "OPT-001" for item in plan.fallbacks
    ), plan.fallbacks
    ir = extract_deck(src, preserve_theme_shapes=True)
    source_ids = {element.id for element in ir.slides[0].flat_elements()}
    assert set(page.optimized_page["roles"]) == source_ids
    out = tmp_path / "out" / "cover_meta_fallback.pptx"
    report = transform_deck(
        src, out, plan=plan, strategy="optimize", preserve_theme_shapes=True
    )
    assert report.coverage == {
        "total": 5,
        "preserved": 5,
        "unsupported": 0,
        "needs_user": 0,
    }
    assert report.notes_migrated == 1
    assert report.fallbacks == []
    assert _texts_by_slide(out) == [
        ["封面标题", "元信息 1", "元信息 2", "元信息 3", "元信息 4"]
    ]
    assert run_gates(Presentation(str(out))).ok


def test_sparse_long_subtitle_falls_back_to_layout_optimize(tmp_path: Path) -> None:
    src = _cover_with_long_subtitle(tmp_path)
    long_text = "长副标题" * 60
    ir = extract_deck(src, preserve_theme_shapes=True)
    sparse_spec, sparse_reason = _build_sparse_page_spec(
        ir.slides[0], ir.slide_width_in, ir.slide_height_in
    )
    assert sparse_spec is None
    assert "cover 副标题超出骨架容量" in sparse_reason
    plan = plan_deck(src, strategy="optimize", preserve_theme_shapes=True)
    page = plan.pages[0]
    assert page.action == "redesign"
    assert page.skeleton == LAYOUT_OPTIMIZE_SKELETON
    assert page.optimized_page is not None
    assert page.optimized_page["mode"] == LAYOUT_OPTIMIZE_MODE
    assert not any(
        item.get("code") == "OPT-001" for item in plan.fallbacks
    ), plan.fallbacks
    out = tmp_path / "out" / "long_subtitle_fallback.pptx"
    report = transform_deck(
        src, out, plan=plan, strategy="optimize", preserve_theme_shapes=True
    )
    assert report.coverage["preserved"] == 3
    assert report.notes_migrated == 1
    paragraphs = _texts_by_slide(out)[0]
    assert "封面标题" in paragraphs
    assert long_text in paragraphs
    assert "2026-10-08" in paragraphs
    assert run_gates(Presentation(str(out))).ok


def test_sparse_summary_points_overflow_falls_back_to_layout_optimize() -> None:
    elements = [_text_element("p2:s1", "结论")]
    for idx in range(5):
        elements.append(
            _text_element(f"p2:s{idx + 2}", f"结论要点 {idx + 1}", top=1.2 + idx * 0.7)
        )
    slide = SourceSlide(
        index=2, layout_name="Blank", role_hint="summary", elements=elements
    )
    sparse_spec, sparse_reason = _build_sparse_page_spec(slide, 13.333, 7.5)
    assert sparse_spec is None
    assert "summary 要点超过骨架容量" in sparse_reason
    spec, reason = build_optimized_page(
        slide, 13.333, 7.5, preserve_theme_shapes=True
    )
    assert spec is not None, reason
    assert spec["skeleton"] == LAYOUT_OPTIMIZE_SKELETON
    assert spec["mode"] == LAYOUT_OPTIMIZE_MODE
    assert set(spec["roles"]) == {element.id for element in elements}
    placements, layout_reason = build_layout_optimized_placements(slide)
    assert layout_reason == ""
    assert {placement.source_id for placement in placements} == {
        element.id for element in elements
    }
    source_texts = {
        element.id: element.all_text() for element in elements
    }
    for placement in placements:
        payload = placement.text or placement.shape
        assert payload is not None
        assert payload.id in source_texts
        assert payload.all_text() in source_texts[payload.id]


def test_sparse_layout_overflow_reports_combined_reason_when_both_fail(
    tmp_path: Path,
) -> None:
    # 稀疏骨架与原布局安全容量都失败时才 OPT-001，并保留两段合并原因。
    src = _summary_with_long_claim(tmp_path, 4)
    ir = extract_deck(src, preserve_theme_shapes=True)
    spec, reason = build_optimized_page(
        ir.slides[1],
        ir.slide_width_in,
        ir.slide_height_in,
        preserve_theme_shapes=True,
    )
    assert spec is None
    assert "summary 要点文本超出骨架容量" in reason
    assert "；" in reason
    plan = plan_deck(src, strategy="optimize", preserve_theme_shapes=True)
    fallback_messages = [
        str(item.get("message"))
        for item in plan.fallbacks
        if item.get("code") == "OPT-001"
    ]
    assert any(
        "summary 要点文本超出骨架容量" in message
        for message in fallback_messages
    )
    assert plan.needs_user == []


def test_sparse_unfittable_text_explicitly_falls_back(tmp_path: Path) -> None:
    prs = _blank_deck()
    cover = prs.slides.add_slide(prs.slide_layouts[6])
    _text(cover, 1.0, 2.0, 8.0, 1.0, "超长标题" * 400, size=14)
    path = tmp_path / "too_long_cover.pptx"
    prs.save(str(path))
    ir = extract_deck(path, preserve_theme_shapes=True)
    spec, reason = build_optimized_page(
        ir.slides[0],
        ir.slide_width_in,
        ir.slide_height_in,
        preserve_theme_shapes=True,
    )
    assert spec is None
    assert "cover 标题超出骨架容量" in reason
    assert "；" in reason
    plan = plan_deck(path, strategy="optimize", preserve_theme_shapes=True)
    assert plan.pages[0].action != "redesign"
    assert any(item.get("code") == "OPT-001" for item in plan.fallbacks)


def test_sparse_cover_with_shapes_keeps_preserve_layout_contract(
    tmp_path: Path,
) -> None:
    prs = _blank_deck()
    cover = prs.slides.add_slide(prs.slide_layouts[6])
    bg = cover.shapes.add_shape(
        MSO_SHAPE.RECTANGLE, Inches(0), Inches(0), Inches(13.333), Inches(7.5)
    )
    bg.fill.solid()
    bg.fill.fore_color.rgb = RGBColor.from_string("0B1F3A")
    _text(
        cover,
        1.0,
        2.0,
        8.0,
        1.0,
        "深底封面",
        font="Microsoft YaHei",
        size=24,
        color="FFFFFF",
    )
    path = tmp_path / "shaped_cover.pptx"
    prs.save(str(path))
    plan = plan_deck(path, strategy="optimize", preserve_theme_shapes=True)
    assert plan.pages[0].action == "redesign"
    spec = plan.pages[0].optimized_page
    assert spec is not None
    assert spec["skeleton"] == LAYOUT_OPTIMIZE_SKELETON


def test_summary_title_only_sparse_is_supported_and_gates_pass(
    tmp_path: Path,
) -> None:
    prs = _blank_deck()
    cover = prs.slides.add_slide(prs.slide_layouts[6])
    _text(cover, 1.0, 2.0, 8.0, 1.0, "封面", font="Microsoft YaHei", size=24)
    summary = prs.slides.add_slide(prs.slide_layouts[6])
    _text(summary, 1.0, 2.0, 8.0, 1.0, "总结论", font="Microsoft YaHei", size=22)
    src = tmp_path / "title_only_summary.pptx"
    prs.save(str(src))
    plan = plan_deck(src, strategy="optimize", preserve_theme_shapes=True)
    assert plan.pages[1].action == "redesign"
    assert plan.pages[1].skeleton == SUMMARY_OPTIMIZE_SKELETON
    assert plan.pages[1].optimized_page is not None
    assert plan.pages[1].optimized_page["items"] == []
    out = tmp_path / "out" / "title_only.pptx"
    report = transform_deck(
        src, out, plan=plan, strategy="optimize", preserve_theme_shapes=True
    )
    assert report.coverage["preserved"] == 2
    assert run_gates(Presentation(str(out))).ok


def test_optimized_page_model_validates_sparse_specs() -> None:
    cover = optimized_page_model(
        {
            "skeleton": "cover",
            "title": "封面标题",
            "subtitle": "副标题",
            "items": [{"name": "2026-10-08", "desc": None}],
            "claim": None,
        }
    )
    assert cover.role == "cover"
    assert cover.skeleton == "cover"
    assert cover.items[0].name == "2026-10-08"

    summary = optimized_page_model(
        {
            "skeleton": "summary",
            "title": "结论",
            "items": [{"name": "唯一结论文本", "desc": None}],
            "claim": None,
        }
    )
    assert summary.role == "summary"
    assert summary.skeleton == "summary"

    with pytest.raises(ValueError, match="未知优化骨架"):
        optimized_page_model({"skeleton": "grid", "title": "x", "items": []})
    with pytest.raises(ValueError, match="副标题"):
        optimized_page_model(
            {"skeleton": "cover", "title": "标题", "subtitle": " ", "items": []}
        )
    with pytest.raises(ValueError, match="条目"):
        optimized_page_model(
            {"skeleton": "summary", "title": "标题", "items": [{"name": " "}]}
        )
    with pytest.raises(ValueError, match="结论句"):
        optimized_page_model(
            {"skeleton": "summary", "title": "标题", "items": [], "claim": " "}
        )


def test_sparse_notes_use_theme_skeleton_and_static_gate_zero_issues(
    tmp_path: Path,
) -> None:
    src = _sparse_source(tmp_path)
    plan = plan_deck(src, strategy="optimize", preserve_theme_shapes=True)
    out = tmp_path / "out" / "sparse_static.pptx"
    transform_deck(
        src, out, plan=plan, strategy="optimize", preserve_theme_shapes=True
    )
    prs = Presentation(str(out))
    report = run_gates(prs)
    assert report.issues == []
    assert all(slide.has_notes_slide for slide in prs.slides)


@pytest.mark.parametrize(
    "kind,expected_kind",
    [
        ("picture", "picture"),
        ("table", "table"),
        ("chart", "chart"),
        ("mixed", "picture"),
    ],
)
def test_sparse_never_enters_on_non_text_cover(
    tmp_path: Path, kind: str, expected_kind: str
) -> None:
    src = _non_text_cover_source(tmp_path, kind)
    ir = extract_deck(src, preserve_theme_shapes=True)
    spec, reason = build_optimized_page(
        ir.slides[0],
        ir.slide_width_in,
        ir.slide_height_in,
        preserve_theme_shapes=True,
    )
    assert spec is None
    assert "含非文本对象" in reason
    assert expected_kind in reason
    plan = plan_deck(src, strategy="optimize", preserve_theme_shapes=True)
    page = plan.pages[0]
    assert page.action != "redesign"
    assert page.optimized_page is None
    assert plan.needs_user == []
    assert any(
        item.get("code") == "OPT-001"
        and "含非文本对象" in str(item.get("message"))
        for item in plan.fallbacks
    ), plan.fallbacks
    out = tmp_path / "out" / f"non_text_{kind}.pptx"
    report = transform_deck(
        src, out, plan=plan, strategy="optimize", preserve_theme_shapes=True
    )
    total = report.coverage["total"]
    assert report.coverage["preserved"] == total
    assert report.coverage["unsupported"] == 0
    assert report.notes_migrated == 1
    assert all(mapping.status == "preserved" for mapping in report.mappings)
    out_ir = extract_deck(out, preserve_theme_shapes=True)
    out_kinds = {element.kind for element in out_ir.slides[0].flat_elements()}
    expected_kinds = (
        {"picture", "table", "chart"} if kind == "mixed" else {kind}
    )
    assert expected_kinds <= out_kinds
    texts = _texts_by_slide(out)[0]
    assert "带非文本对象的封面" in texts
    assert "副标题 104.8%" in texts


@pytest.mark.parametrize("role_hint", ["cover", "summary"])
@pytest.mark.parametrize("kind", ["picture", "table", "chart", "mixed"])
def test_sparse_builder_rejects_non_text_without_roles_keyerror(
    role_hint: str, kind: str
) -> None:
    elements = [_text_element("p2:s1", "标题文本")]
    kinds = ["picture", "table", "chart"] if kind == "mixed" else [kind]
    for idx, item_kind in enumerate(kinds, start=2):
        elements.append(_non_text_element(item_kind, eid=f"p2:s{idx}"))
    slide = SourceSlide(
        index=2,
        layout_name="Blank",
        role_hint=role_hint,
        elements=elements,
    )
    sparse_spec, sparse_reason = _build_sparse_page_spec(slide, 13.333, 7.5)
    assert sparse_spec is None
    assert "非文本对象" in sparse_reason
    spec, reason = build_optimized_page(
        slide, 13.333, 7.5, preserve_theme_shapes=True
    )
    assert spec is None
    assert "含非文本对象" in reason


def test_sparse_optimize_inherits_non_blank_source_layout(tmp_path: Path) -> None:
    layout_name = "RF026 Source Layout"
    src = _shared_layout_sparse_source(tmp_path, layout_name)
    plan = plan_deck(src, strategy="optimize", preserve_theme_shapes=True)
    assert plan.pages[0].layout_name == layout_name
    assert plan.pages[0].layout_matched_by == "name"
    assert plan.pages[0].skeleton == COVER_OPTIMIZE_SKELETON
    assert plan.pages[1].layout_name == layout_name
    assert plan.pages[1].skeleton == SUMMARY_OPTIMIZE_SKELETON
    out = tmp_path / "out" / "custom_source_layout.pptx"
    report = transform_deck(
        src, out, plan=plan, strategy="optimize", preserve_theme_shapes=True
    )
    assert report.coverage["preserved"] == 5
    assert report.notes_migrated == 2
    rebuilt = Presentation(str(out))
    assert [slide.slide_layout.name for slide in rebuilt.slides] == [
        layout_name,
        layout_name,
    ]
    assert run_gates(rebuilt).ok


def test_sparse_optimize_inherits_non_blank_template_layout(
    tmp_path: Path,
) -> None:
    layout_name = "RF026 Shared Layout"
    src = _shared_layout_sparse_source(tmp_path, layout_name)
    template = _blank_deck()
    template.slide_width = Inches(10)
    template.slide_height = Inches(7.5)
    template.slide_layouts[5].name = layout_name
    template_path = tmp_path / "custom_layout_template.pptx"
    template.save(str(template_path))
    plan = plan_deck(
        src,
        template=template_path,
        strategy="optimize",
        preserve_theme_shapes=True,
    )
    assert plan.pages[0].layout_name == layout_name
    assert plan.pages[0].layout_matched_by == "name"
    assert plan.pages[0].skeleton == COVER_OPTIMIZE_SKELETON
    assert plan.pages[1].layout_name == layout_name
    assert plan.pages[1].skeleton == SUMMARY_OPTIMIZE_SKELETON
    out = tmp_path / "out" / "custom_template_layout.pptx"
    report = transform_deck(
        src,
        out,
        template=template_path,
        plan=plan,
        strategy="optimize",
        preserve_theme_shapes=True,
    )
    assert report.coverage["preserved"] == 5
    assert report.notes_migrated == 2
    rebuilt = Presentation(str(out))
    assert rebuilt.slide_width == Inches(10)
    assert rebuilt.slide_height == Inches(7.5)
    assert [slide.slide_layout.name for slide in rebuilt.slides] == [
        layout_name,
        layout_name,
    ]
    assert run_gates(rebuilt).ok


def test_sparse_output_background_is_gate_visible_and_contrast_safe(
    tmp_path: Path,
) -> None:
    src = _sparse_source(tmp_path)
    plan = plan_deck(src, strategy="optimize", preserve_theme_shapes=True)
    out = tmp_path / "out" / "sparse_contrast.pptx"
    transform_deck(
        src, out, plan=plan, strategy="optimize", preserve_theme_shapes=True
    )
    rebuilt = Presentation(str(out))
    assert run_gates(rebuilt).issues == []
    for slide in rebuilt.slides:
        bg_hex = _assert_slide_contrast(rebuilt, slide)
        assert bg_hex == Palette().dark
        assert not any(
            shape.width == rebuilt.slide_width
            and shape.height == rebuilt.slide_height
            for shape in slide.shapes
        ), "稀疏页背景应使用 slide 级 p:bg，不新增满版形状"
    extracted = extract_deck(out, preserve_theme_shapes=True)
    assert extracted.slides[0].elements[0].kind == "text"


def test_sparse_skeleton_low_contrast_theme_fails_static_gate(
    tmp_path: Path,
) -> None:
    unsafe_palette = replace(
        Palette(),
        dark="F5F5F5",
        panel="F0F0F0",
        blue="F0F0F0",
        cyan="F0F0F0",
        white="FFFFFF",
    )
    unsafe_theme = replace(Theme(), palette=unsafe_palette)
    deck = Deck(
        title="低对比度回归",
        pages=[
            Page(
                role="cover",
                skeleton="cover",
                title="低对比度封面",
                subtitle="副标题文字",
                items=[Item(name="2026-10-08")],
                note="低对比度测试",
            )
        ],
    )
    out = render_deck(
        deck, tmp_path / "low_contrast_skeleton.pptx", theme=unsafe_theme
    )
    report = run_gates(Presentation(str(out)))
    assert not report.ok
    assert any("对比度" in issue for issue in report.issues), report.issues


def test_sparse_low_contrast_light_template_falls_back_to_safe_palette(
    tmp_path: Path,
) -> None:
    src = _sparse_source(tmp_path)
    template = _blank_deck()
    template.slide_width = Inches(10)
    template.slide_height = Inches(7.5)
    template_path = tmp_path / "light_low_contrast_template.pptx"
    template.save(str(template_path))
    _rewrite_theme_colors(
        template_path,
        {
            "dk1": "F5F5F5",
            "lt1": "FFFFFF",
            "lt2": "FFFFFF",
            "dk2": "F8F8F8",
            "accent1": "F0F0F0",
            "accent2": "EEEEEE",
            "accent3": "F1F1F1",
            "accent4": "F2F2F2",
            "accent5": "F3F3F3",
            "accent6": "F4F4F4",
        },
    )
    profile = load_template_profile(src, template=template_path)
    assert profile.theme.colors.get("dk1") == "F5F5F5"
    safe_theme = theme_from_profile(profile, 10.0, 7.5)
    assert safe_theme.palette.dark == Palette().dark
    plan = plan_deck(
        src,
        template=template_path,
        strategy="optimize",
        preserve_theme_shapes=True,
    )
    assert plan.pages[0].skeleton == COVER_OPTIMIZE_SKELETON
    out = tmp_path / "out" / "low_contrast_template.pptx"
    report = transform_deck(
        src,
        out,
        template=template_path,
        plan=plan,
        strategy="optimize",
        preserve_theme_shapes=True,
    )
    assert report.coverage["preserved"] == 5
    assert report.notes_migrated == 2
    rebuilt = Presentation(str(out))
    assert run_gates(rebuilt).issues == []
    for slide in rebuilt.slides:
        bg_hex = _assert_slide_contrast(rebuilt, slide)
        assert bg_hex == Palette().dark


@pytest.mark.parametrize("level", ["slide", "layout", "master"])
def test_gate_reads_p_bg_solid_fill_for_contrast(tmp_path: Path, level: str) -> None:
    prs = _blank_deck()
    if level == "layout":
        prs.slide_layouts[6].background.fill.solid()
        prs.slide_layouts[6].background.fill.fore_color.rgb = RGBColor.from_string(
            "F5F5F5"
        )
    elif level == "master":
        prs.slide_masters[0].background.fill.solid()
        prs.slide_masters[0].background.fill.fore_color.rgb = RGBColor.from_string(
            "F5F5F5"
        )
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    if level == "slide":
        slide.background.fill.solid()
        slide.background.fill.fore_color.rgb = RGBColor.from_string("F5F5F5")
    _text(
        slide,
        1.0,
        1.0,
        8.0,
        1.0,
        "低对比文本",
        font="Microsoft YaHei",
        size=18,
        color="FFFFFF",
    )
    path = tmp_path / f"p_bg_{level}.pptx"
    prs.save(str(path))
    report = run_gates(Presentation(str(path)))
    assert any(
        "对比度" in issue and "F5F5F5" in issue for issue in report.issues
    ), report.issues


def test_gate_keeps_full_bleed_shape_priority_over_p_bg(tmp_path: Path) -> None:
    prs = _blank_deck()
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    slide.background.fill.solid()
    slide.background.fill.fore_color.rgb = RGBColor.from_string("F5F5F5")
    bg = slide.shapes.add_shape(
        MSO_SHAPE.RECTANGLE, Inches(0), Inches(0), Inches(13.333), Inches(7.5)
    )
    bg.fill.solid()
    bg.fill.fore_color.rgb = RGBColor.from_string("0B1F3A")
    bg.line.fill.background()
    _text(
        slide,
        1.0,
        1.0,
        8.0,
        1.0,
        "深底白字",
        font="Microsoft YaHei",
        size=18,
        color="FFFFFF",
    )
    path = tmp_path / "shape_priority.pptx"
    prs.save(str(path))
    report = run_gates(Presentation(str(path)))
    assert not any("对比度" in issue for issue in report.issues), report.issues


def test_sparse_skeleton_geometry_is_declared_in_layout_tokens() -> None:
    assert {
        "rule_x",
        "rule_y",
        "rule_w",
        "rule_h",
    } <= set(COVER_LAYOUT)
    assert {
        "desc_gap",
        "empty_rule_x",
        "empty_rule_y",
        "empty_rule_w",
        "empty_rule_h",
    } <= set(SUMMARY_LAYOUT)


@pytest.mark.parametrize(
    "label,bg_xml",
    [
        (
            "gradFill",
            "<p:bgPr><a:gradFill><a:gsLst>"
            '<a:gs pos="0"><a:srgbClr val="F5F5F5"/></a:gs>'
            '<a:gs pos="100000"><a:srgbClr val="F5F5F5"/></a:gs>'
            "</a:gsLst></a:gradFill><a:effectLst/></p:bgPr>",
        ),
        (
            "bgRef",
            '<p:bgRef idx="1001"><a:schemeClr val="bg1"/></p:bgRef>',
        ),
        (
            "blipFill",
            "<p:bgPr><a:blipFill><a:blip r:embed=\"rId1\"/>"
            "<a:stretch><a:fillRect/></a:stretch></a:blipFill>"
            "<a:effectLst/></p:bgPr>",
        ),
    ],
)
def test_gate_unsupported_slide_bg_does_not_fall_back_to_lower_levels(
    label: str, bg_xml: str
) -> None:
    prs = _blank_deck()
    prs.slide_layouts[6].background.fill.solid()
    prs.slide_layouts[6].background.fill.fore_color.rgb = RGBColor.from_string(
        "F5F5F5"
    )
    prs.slide_masters[0].background.fill.solid()
    prs.slide_masters[0].background.fill.fore_color.rgb = RGBColor.from_string(
        "F5F5F5"
    )
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    _set_bg_xml(slide._element, bg_xml)
    _text(
        slide,
        1.0,
        1.0,
        8.0,
        1.0,
        f"白字-{label}",
        font="Microsoft YaHei",
        size=18,
        color="FFFFFF",
    )
    assert _slide_background_hex(slide, prs.slide_width, prs.slide_height) is None
    report = run_gates(prs)
    assert not any("对比度" in issue for issue in report.issues), report.issues


def test_gate_unsupported_layout_bg_stops_master_fallback() -> None:
    prs = _blank_deck()
    prs.slide_masters[0].background.fill.solid()
    prs.slide_masters[0].background.fill.fore_color.rgb = RGBColor.from_string(
        "F5F5F5"
    )
    layout = prs.slide_layouts[6]
    _set_bg_xml(
        layout._element,
        "<p:bgPr><a:gradFill><a:gsLst>"
        '<a:gs pos="0"><a:srgbClr val="F5F5F5"/></a:gs>'
        '<a:gs pos="100000"><a:srgbClr val="F5F5F5"/></a:gs>'
        "</a:gsLst></a:gradFill><a:effectLst/></p:bgPr>",
    )
    slide = prs.slides.add_slide(layout)
    assert _slide_background_hex(slide, prs.slide_width, prs.slide_height) is None


def test_gate_slide_without_bg_falls_back_to_layout_then_master() -> None:
    prs = _blank_deck()
    prs.slide_layouts[6].background.fill.solid()
    prs.slide_layouts[6].background.fill.fore_color.rgb = RGBColor.from_string(
        "112233"
    )
    prs.slide_masters[0].background.fill.solid()
    prs.slide_masters[0].background.fill.fore_color.rgb = RGBColor.from_string(
        "445566"
    )
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    assert _slide_background_hex(slide, prs.slide_width, prs.slide_height) == "112233"

    prs2 = _blank_deck()
    prs2.slide_masters[0].background.fill.solid()
    prs2.slide_masters[0].background.fill.fore_color.rgb = RGBColor.from_string(
        "445566"
    )
    slide2 = prs2.slides.add_slide(prs2.slide_layouts[6])
    assert _slide_background_hex(slide2, prs2.slide_width, prs2.slide_height) == "445566"


def test_gate_full_bleed_picture_stops_p_bg_fallback(tmp_path: Path) -> None:
    png = _tiny_png(tmp_path / "tiny.png")
    prs = _blank_deck()
    prs.slide_layouts[6].background.fill.solid()
    prs.slide_layouts[6].background.fill.fore_color.rgb = RGBColor.from_string(
        "F5F5F5"
    )
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    slide.shapes.add_picture(
        str(png), 0, 0, prs.slide_width, prs.slide_height
    )
    _text(
        slide,
        1.0,
        1.0,
        8.0,
        1.0,
        "图片上白字",
        font="Microsoft YaHei",
        size=18,
        color="FFFFFF",
    )
    assert _slide_background_hex(slide, prs.slide_width, prs.slide_height) is None
    report = run_gates(prs)
    assert not any("对比度" in issue for issue in report.issues), report.issues


def test_gate_full_bleed_gradient_shape_stops_p_bg_fallback() -> None:
    prs = _blank_deck()
    prs.slide_layouts[6].background.fill.solid()
    prs.slide_layouts[6].background.fill.fore_color.rgb = RGBColor.from_string(
        "F5F5F5"
    )
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    shape = slide.shapes.add_shape(
        MSO_SHAPE.RECTANGLE, 0, 0, prs.slide_width, prs.slide_height
    )
    shape.fill.gradient()
    assert _slide_background_hex(slide, prs.slide_width, prs.slide_height) is None


@pytest.mark.parametrize(
    "color_xml",
    [
        '<a:srgbClr val="000000"><a:tint val="50000"/></a:srgbClr>',
        '<a:srgbClr val="FFFFFF"><a:shade val="50000"/></a:srgbClr>',
        '<a:srgbClr val="808080"><a:lumMod val="50000"/></a:srgbClr>',
        '<a:srgbClr val="000000"><a:lumOff val="20000"/></a:srgbClr>',
        '<a:srgbClr val="808080"><a:satMod val="50000"/></a:srgbClr>',
        '<a:srgbClr val="000000"><a:lumOff val="10000"/>'
        '<a:shade val="50000"/></a:srgbClr>',
        '<a:schemeClr val="bg1"><a:lumMod val="50000"/></a:schemeClr>',
    ],
)
def test_gate_p_bg_color_transforms_are_unsupported(color_xml: str) -> None:
    prs = _blank_deck()
    prs.slide_layouts[6].background.fill.solid()
    prs.slide_layouts[6].background.fill.fore_color.rgb = RGBColor.from_string(
        "F5F5F5"
    )
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    _set_bg_xml(slide._element, _bg_solid_xml(color_xml))
    _text(
        slide,
        1.0,
        1.0,
        8.0,
        1.0,
        "变换背景白字",
        font="Microsoft YaHei",
        size=18,
        color="FFFFFF",
    )
    assert _slide_background_hex(slide, prs.slide_width, prs.slide_height) is None
    report = run_gates(prs)
    assert not any("对比度" in issue for issue in report.issues), report.issues


@pytest.mark.parametrize(
    "color_xml",
    [
        '<a:srgbClr val="FFFFFF"><a:alpha val="50000"/></a:srgbClr>',
        '<a:srgbClr val="FFFFFF"><a:redMod val="50000"/></a:srgbClr>',
    ],
)
def test_gate_p_bg_unsupported_color_transform_stops_fallback(
    color_xml: str,
) -> None:
    prs = _blank_deck()
    prs.slide_layouts[6].background.fill.solid()
    prs.slide_layouts[6].background.fill.fore_color.rgb = RGBColor.from_string(
        "F5F5F5"
    )
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    _set_bg_xml(slide._element, _bg_solid_xml(color_xml))
    _text(
        slide,
        1.0,
        1.0,
        8.0,
        1.0,
        "变换不支持白字",
        font="Microsoft YaHei",
        size=18,
        color="FFFFFF",
    )
    assert _slide_background_hex(slide, prs.slide_width, prs.slide_height) is None
    report = run_gates(prs)
    assert not any("对比度" in issue for issue in report.issues), report.issues


def test_gate_full_bleed_style_fill_autoshape_not_transparent() -> None:
    prs = _blank_deck()
    prs.slide_layouts[6].background.fill.solid()
    prs.slide_layouts[6].background.fill.fore_color.rgb = RGBColor.from_string(
        "F5F5F5"
    )
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    shape = slide.shapes.add_shape(
        MSO_SHAPE.RECTANGLE, 0, 0, prs.slide_width, prs.slide_height
    )
    _set_shape_text(shape, "样式填充白字")
    assert shape.fill.type is None
    style = shape._element.find(qn("p:style"))
    assert style is not None
    fill_ref = style.find(qn("a:fillRef"))
    assert fill_ref is not None
    assert int(fill_ref.get("idx") or "0") > 0
    assert _slide_background_hex(slide, prs.slide_width, prs.slide_height) is None
    report = run_gates(prs)
    assert not any("对比度" in issue for issue in report.issues), report.issues


def test_gate_full_bleed_explicit_nofill_text_shape_is_transparent() -> None:
    prs = _blank_deck()
    prs.slide_layouts[6].background.fill.solid()
    prs.slide_layouts[6].background.fill.fore_color.rgb = RGBColor.from_string(
        "F5F5F5"
    )
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    shape = slide.shapes.add_shape(
        MSO_SHAPE.RECTANGLE, 0, 0, prs.slide_width, prs.slide_height
    )
    shape.fill.background()
    _set_shape_text(shape, "显式无填充白字")
    assert shape.fill.type == MSO_FILL_TYPE.BACKGROUND
    assert _slide_background_hex(slide, prs.slide_width, prs.slide_height) == "F5F5F5"
    report = run_gates(prs)
    assert any("对比度" in issue for issue in report.issues), report.issues


def test_gate_full_bleed_textbox_none_fill_without_style_is_transparent() -> None:
    prs = _blank_deck()
    prs.slide_layouts[6].background.fill.solid()
    prs.slide_layouts[6].background.fill.fore_color.rgb = RGBColor.from_string(
        "F5F5F5"
    )
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    box = slide.shapes.add_textbox(
        0, 0, prs.slide_width, prs.slide_height
    )
    sp_pr = box._element.find(qn("p:spPr"))
    assert sp_pr is not None
    for no_fill in sp_pr.findall(qn("a:noFill")):
        sp_pr.remove(no_fill)
    assert box.fill.type is None
    assert box._element.find(qn("p:style")) is None
    _set_shape_text(box, "无填充文本框白字")
    assert _slide_background_hex(slide, prs.slide_width, prs.slide_height) == "F5F5F5"
    report = run_gates(prs)
    assert any("对比度" in issue for issue in report.issues), report.issues


def test_gate_full_bleed_fillref_idx_zero_handling() -> None:
    prs = _blank_deck()
    prs.slide_layouts[6].background.fill.solid()
    prs.slide_layouts[6].background.fill.fore_color.rgb = RGBColor.from_string(
        "F5F5F5"
    )
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    autoshape = slide.shapes.add_shape(
        MSO_SHAPE.RECTANGLE, 0, 0, prs.slide_width, prs.slide_height
    )
    style = autoshape._element.find(qn("p:style"))
    assert style is not None
    fill_ref = style.find(qn("a:fillRef"))
    assert fill_ref is not None
    fill_ref.set("idx", "0")
    _set_shape_text(autoshape, "idx零样式白字")
    assert autoshape.fill.type is None
    # autoshape（非 textbox）即便 fillRef idx=0 也不得回退下层 p:bg 误判
    assert _slide_background_hex(slide, prs.slide_width, prs.slide_height) is None
    report = run_gates(prs)
    assert not any("对比度" in issue for issue in report.issues), report.issues

    prs2 = _blank_deck()
    prs2.slide_layouts[6].background.fill.solid()
    prs2.slide_layouts[6].background.fill.fore_color.rgb = RGBColor.from_string(
        "F5F5F5"
    )
    slide2 = prs2.slides.add_slide(prs2.slide_layouts[6])
    textbox = slide2.shapes.add_textbox(
        0, 0, prs2.slide_width, prs2.slide_height
    )
    tb_sp_pr = textbox._element.find(qn("p:spPr"))
    assert tb_sp_pr is not None
    for no_fill in tb_sp_pr.findall(qn("a:noFill")):
        tb_sp_pr.remove(no_fill)
    tb_style = parse_xml(
        '<p:style xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" '
        'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">'
        '<a:lnRef idx="0"><a:schemeClr val="accent1"/></a:lnRef>'
        '<a:fillRef idx="0"><a:schemeClr val="accent1"/></a:fillRef>'
        '<a:effectRef idx="0"><a:schemeClr val="accent1"/></a:effectRef>'
        '<a:fontRef idx="minor"><a:schemeClr val="tx1"/></a:fontRef>'
        "</p:style>"
    )
    tb_sp_pr.addnext(tb_style)
    assert textbox.fill.type is None
    # textbox + fillRef idx=0 视为无填充文本盒子，可回退布局背景
    assert (
        _slide_background_hex(slide2, prs2.slide_width, prs2.slide_height)
        == "F5F5F5"
    )


@pytest.mark.parametrize("idx_value", ["abc", "3", None])
def test_gate_full_bleed_unknown_or_nonzero_style_fill_stops_fallback(
    idx_value: str | None,
) -> None:
    prs = _blank_deck()
    prs.slide_layouts[6].background.fill.solid()
    prs.slide_layouts[6].background.fill.fore_color.rgb = RGBColor.from_string(
        "F5F5F5"
    )
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    shape = slide.shapes.add_shape(
        MSO_SHAPE.RECTANGLE, 0, 0, prs.slide_width, prs.slide_height
    )
    style = shape._element.find(qn("p:style"))
    assert style is not None
    fill_ref = style.find(qn("a:fillRef"))
    assert fill_ref is not None
    if idx_value is None:
        style.remove(fill_ref)
    else:
        fill_ref.set("idx", idx_value)
    _set_shape_text(shape, "未知样式白字")
    assert shape.fill.type is None
    assert _slide_background_hex(slide, prs.slide_width, prs.slide_height) is None
    report = run_gates(prs)
    assert not any("对比度" in issue for issue in report.issues), report.issues


def test_sparse_stats_honest_for_empty_text_and_rendered_decorations(
    tmp_path: Path,
) -> None:
    title = _text_element("p1:s1", "封面标题", top=0.8)
    subtitle = _text_element("p1:s2", "副标题", top=1.6)
    meta = _text_element("p1:s3", "2026-10-08", top=6.9)
    empty_el = SourceElement(
        id="p1:s4",
        kind="text",
        name="空文本框",
        left_in=0.8,
        top_in=4.0,
        width_in=4.0,
        height_in=0.4,
        paragraphs=[
            TextParagraph(
                text="",
                runs=[TextRun(text="", font_name="Arial", size_pt=12)],
            )
        ],
    )
    slide = SourceSlide(
        index=1,
        layout_name="Blank",
        role_hint="cover",
        elements=[title, subtitle, meta, empty_el],
    )
    spec, reason = _build_sparse_page_spec(slide, 13.333, 7.5)
    assert spec is not None, reason
    stats = spec["stats"]
    assert stats["elements"] == 4
    assert stats["text_elements"] == 4
    empty_entries = [e for e in spec["elements"] if e["role"] == "empty"]
    assert len(empty_entries) == 1
    empty = empty_entries[0]
    assert empty["font_normalized"] is False
    assert empty["spacing_normalized"] is False
    assert empty["size_changed"] is False
    assert empty["sizes_before_pt"] == []
    assert empty["sizes_after_pt"] == []
    assert empty["actions"] == []
    rendered = [e for e in spec["elements"] if e["role"] != "empty"]
    assert stats["font_normalized"] == sum(
        1 for e in rendered if e["font_normalized"]
    )
    assert stats["size_changed"] == sum(1 for e in rendered if e["size_changed"])
    assert stats["spacing_normalized"] == sum(
        1 for e in rendered if e["spacing_normalized"]
    )
    assert stats["decorations"] == 2

    src = _sparse_source(tmp_path)
    plan = plan_deck(src, strategy="optimize", preserve_theme_shapes=True)
    real_spec = plan.pages[0].optimized_page
    assert real_spec is not None
    assert real_spec["stats"]["decorations"] == 2
    out = tmp_path / "out" / "sparse_empty_text.pptx"
    transform_deck(
        src, out, plan=plan, strategy="optimize", preserve_theme_shapes=True
    )
    rebuilt = Presentation(str(out))
    decorative = [
        shape
        for shape in rebuilt.slides[0].shapes
        if not (shape.has_text_frame and shape.text_frame.text.strip())
    ]
    assert len(decorative) == real_spec["stats"]["decorations"]


def test_sparse_summary_decorations_match_rendered_shapes(tmp_path: Path) -> None:
    prs = _blank_deck()
    cover = prs.slides.add_slide(prs.slide_layouts[6])
    _text(cover, 0.8, 0.8, 8.0, 0.8, "封面标题", size=24, bold=True)
    summary = prs.slides.add_slide(prs.slide_layouts[6])
    _text(summary, 0.8, 0.4, 8.0, 0.5, "结论", size=14, bold=True)
    _text(summary, 0.8, 4.0, 8.0, 0.5, "结论要点一", size=12)
    _text(summary, 0.8, 6.0, 8.0, 0.5, "结论要点二", size=12)
    src = tmp_path / "summary_two_points.pptx"
    prs.save(str(src))
    plan = plan_deck(src, strategy="optimize", preserve_theme_shapes=True)
    summary_spec = plan.pages[1].optimized_page
    assert summary_spec is not None
    assert summary_spec["stats"]["text_elements"] == 3
    assert summary_spec["stats"]["decorations"] == 4
    out = tmp_path / "out" / "summary_two_points.pptx"
    transform_deck(
        src, out, plan=plan, strategy="optimize", preserve_theme_shapes=True
    )
    rebuilt = Presentation(str(out))
    decorative = [
        shape
        for shape in rebuilt.slides[1].shapes
        if not (shape.has_text_frame and shape.text_frame.text.strip())
    ]
    assert len(decorative) == summary_spec["stats"]["decorations"]


def test_background_slide_preserves_non_blank_layout_placeholders_and_color(
    tmp_path: Path,
) -> None:
    renderer = Renderer()
    layout = renderer.prs.slide_layouts[5]  # "Title Only" with placeholders
    layout_name = layout.name
    renderer._blank_layout = layout
    slide = _background_slide(renderer, "0B1F3A")
    assert slide.slide_layout.name == layout_name
    placeholders = [
        shape
        for shape in slide.shapes
        if getattr(shape, "is_placeholder", False)
    ]
    assert placeholders, "非 Blank layout 的占位符应随新页保留"
    extra = slide.shapes.add_textbox(
        Inches(1.0), Inches(1.0), Inches(4.0), Inches(0.6)
    )
    extra.text_frame.text = "额外内容"
    _text(slide, 1.0, 2.0, 6.0, 0.6, "正文保留", font="Microsoft YaHei", size=18)
    assert not any(
        shape.width == renderer.prs.slide_width
        and shape.height == renderer.prs.slide_height
        for shape in slide.shapes
    )
    assert extra.text_frame.text == "额外内容"
    assert _slide_background_hex(
        slide, renderer.prs.slide_width, renderer.prs.slide_height
    ) == "0B1F3A"
    for invalid in ("ZZZZZZ", "12345", "#0B1F3A", ""):
        bad_slide = _background_slide(renderer, invalid)
        assert _slide_background_hex(
            bad_slide, renderer.prs.slide_width, renderer.prs.slide_height
        ) == Palette().dark


def test_background_slide_invalid_theme_color_render_falls_back_safely(
    tmp_path: Path,
) -> None:
    bad_palette = replace(Palette(), dark="NOTHEX")
    bad_theme = replace(Theme(), palette=bad_palette)
    deck = Deck(
        title="非法颜色",
        pages=[
            Page(
                role="cover",
                skeleton="cover",
                title="非法颜色封面",
                subtitle="副标题",
                items=[Item(name="2026-10-08")],
                note="n",
            )
        ],
    )
    out = render_deck(deck, tmp_path / "invalid_color.pptx", theme=bad_theme)
    rebuilt = Presentation(str(out))
    assert _slide_background_hex(
        rebuilt.slides[0], rebuilt.slide_width, rebuilt.slide_height
    ) == Palette().dark


def test_sparse_cover_classification_uses_target_canvas_and_mapping() -> None:
    title = _text_element("p1:s1", "标题", top=0.8)
    subtitle = _text_element("p1:s2", "副标题文本", top=4.2)
    meta = _text_element("p1:s3", "元信息日期", top=8.5)
    slide = SourceSlide(
        index=1,
        layout_name="Blank",
        role_hint="cover",
        elements=[title, subtitle, meta],
    )
    # 源画布 13.333x10，目标画布 10x7.5（等比缩放 0.75）：
    # subtitle 映射 top=3.15 < 7.5/2=3.75；旧硬编码 3.75 对原坐标 4.2 会误判为 meta。
    spec, reason = _build_sparse_page_spec(
        slide, 10.0, 7.5, source_width_in=13.333, source_height_in=10.0
    )
    assert spec is not None, reason
    assert spec["subtitle"] == "副标题文本"
    assert spec["items"] == [{"name": "元信息日期", "desc": None}]
    assert spec["roles"] == {
        "p1:s1": "title",
        "p1:s2": "subtitle",
        "p1:s3": "meta",
    }
    # 源画布即目标画布（高度 10）：中点 5.0，subtitle 4.2 应归 subtitle。
    spec2, reason2 = _build_sparse_page_spec(slide, 13.333, 10.0)
    assert spec2 is not None, reason2
    assert spec2["subtitle"] == "副标题文本"
    assert spec2["items"] == [{"name": "元信息日期", "desc": None}]


def test_sparse_cover_non_default_canvas_plan_transform(tmp_path: Path) -> None:
    src = _canvas_cover_source(
        tmp_path, 13.333, 10.0, subtitle_top=4.2, meta_top=8.5, name="tall.pptx"
    )
    plan = plan_deck(src, strategy="optimize", preserve_theme_shapes=True)
    spec = plan.pages[0].optimized_page
    assert spec is not None
    assert spec["subtitle"] == "副标题文本"
    assert spec["items"] == [{"name": "元信息日期", "desc": None}]
    out = tmp_path / "out" / "tall.pptx"
    report = transform_deck(
        src, out, plan=plan, strategy="optimize", preserve_theme_shapes=True
    )
    assert report.coverage["preserved"] == 3
    assert report.notes_migrated == 1
    rebuilt = Presentation(str(out))
    assert rebuilt.slide_height == Inches(10.0)
    assert run_gates(rebuilt).issues == []
    assert _texts_by_slide(out)[0] == ["非默认画布封面", "副标题文本", "元信息日期"]


def test_sparse_cover_4x3_source_with_letterboxed_template(tmp_path: Path) -> None:
    src = _canvas_cover_source(
        tmp_path, 10.0, 7.5, subtitle_top=3.0, meta_top=6.6, name="cover_4x3.pptx"
    )
    template = Presentation()
    template.slide_width = Inches(10)
    template.slide_height = Inches(10)
    template_path = tmp_path / "template_10x10.pptx"
    template.save(str(template_path))
    plan = plan_deck(
        src,
        template=template_path,
        strategy="optimize",
        preserve_theme_shapes=True,
    )
    spec = plan.pages[0].optimized_page
    assert spec is not None
    assert spec["subtitle"] == "副标题文本"
    assert spec["items"] == [{"name": "元信息日期", "desc": None}]
    out = tmp_path / "out" / "cover_4x3_letterbox.pptx"
    report = transform_deck(
        src,
        out,
        template=template_path,
        plan=plan,
        strategy="optimize",
        preserve_theme_shapes=True,
    )
    assert report.coverage["preserved"] == 3
    assert report.notes_migrated == 1
    rebuilt = Presentation(str(out))
    assert rebuilt.slide_width == Inches(10)
    assert rebuilt.slide_height == Inches(10)
    assert run_gates(rebuilt).issues == []
    assert _texts_by_slide(out)[0] == ["非默认画布封面", "副标题文本", "元信息日期"]


@pytest.mark.parametrize("level", ["slide", "layout", "master"])
def test_sparse_rejects_gradient_bg_art_and_preserves_background(
    tmp_path: Path, level: str
) -> None:
    src = _art_bg_source(tmp_path, level)
    ir = extract_deck(src, preserve_theme_shapes=True)
    assert ir.slides[0].background_state == "unsupported"
    plan = plan_deck(src, strategy="optimize", preserve_theme_shapes=True)
    page = plan.pages[0]
    assert page.skeleton != COVER_OPTIMIZE_SKELETON
    assert page.optimized_page is not None
    assert page.optimized_page["skeleton"] != COVER_OPTIMIZE_SKELETON
    out = tmp_path / "out" / f"art_bg_{level}.pptx"
    report = transform_deck(
        src, out, plan=plan, strategy="optimize", preserve_theme_shapes=True
    )
    assert report.coverage["preserved"] == 3
    assert report.notes_migrated == 1
    assert validate_pptx_package(out).ok
    rebuilt = Presentation(str(out))
    if level == "slide":
        bg_host = rebuilt.slides[0]._element
    elif level == "layout":
        bg_host = rebuilt.slides[0].slide_layout._element
    else:
        bg_host = rebuilt.slides[0].slide_layout.slide_master._element
    c_sld = bg_host.find(qn("p:cSld"))
    assert c_sld is not None
    bg = c_sld.find(qn("p:bg"))
    assert bg is not None
    assert any(True for _ in bg.iter(qn("a:gradFill")))
    assert "艺术背景封面" in _texts_by_slide(out)[0]


def test_sparse_rejects_blip_bg_art_and_preserves_embedded_image(
    tmp_path: Path,
) -> None:
    png = _tiny_png(tmp_path / "bg.png")
    src = _art_bg_source(tmp_path, "slide", blip_png=png)
    ir = extract_deck(src, preserve_theme_shapes=True)
    assert ir.slides[0].background_state == "unsupported"
    plan = plan_deck(src, strategy="optimize", preserve_theme_shapes=True)
    page = plan.pages[0]
    assert page.optimized_page is not None
    assert page.optimized_page["skeleton"] != COVER_OPTIMIZE_SKELETON
    out = tmp_path / "out" / "art_bg_blip.pptx"
    report = transform_deck(
        src, out, plan=plan, strategy="optimize", preserve_theme_shapes=True
    )
    assert report.coverage["preserved"] == 3
    assert report.notes_migrated == 1
    assert validate_pptx_package(out).ok
    rebuilt = Presentation(str(out))
    slide = rebuilt.slides[0]
    c_sld = slide._element.find(qn("p:cSld"))
    assert c_sld is not None
    bg = c_sld.find(qn("p:bg"))
    assert bg is not None
    blips = list(bg.iter(qn("a:blip")))
    assert blips
    rid = blips[0].get(qn("r:embed"))
    assert rid
    rel = slide.part.rels[rid]
    assert rel.target_part.blob == png.read_bytes()


def test_sparse_spec_rejects_unsupported_background_state_directly() -> None:
    slide = SourceSlide(
        index=1,
        layout_name="Blank",
        role_hint="cover",
        background_state="unsupported",
        elements=[
            _text_element("p1:s1", "封面标题"),
            _text_element("p1:s2", "副标题", top=1.6),
        ],
    )
    spec, reason = _build_sparse_page_spec(slide, 13.333, 7.5)
    assert spec is None
    assert "背景" in reason
    assert "保留原背景" in reason


def test_sparse_spec_uses_resolved_theme_metrics(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    custom_theme = Theme(
        scale=FontScale(cover_title=40),
        layout=LayoutSpec(min_font_pt=16),
    )

    def fake_theme(profile, width: float, height: float) -> Theme:
        return replace(custom_theme, slide_width_in=width, slide_height_in=height)

    monkeypatch.setattr(
        "pptforge.refine.plan.theme_from_profile", fake_theme
    )
    monkeypatch.setattr(
        "pptforge.refine.transform.theme_from_profile", fake_theme
    )
    src = _sparse_source(tmp_path)
    plan = plan_deck(src, strategy="optimize", preserve_theme_shapes=True)
    spec = plan.pages[0].optimized_page
    assert spec is not None
    assert spec["elements"][0]["sizes_after_pt"] == [40.0]
    out = tmp_path / "out" / "custom_theme_metrics.pptx"
    report = transform_deck(
        src, out, plan=plan, strategy="optimize", preserve_theme_shapes=True
    )
    assert report.coverage["preserved"] == 5
    rebuilt = Presentation(str(out))
    assert run_gates(rebuilt).issues == []
    first_text = next(
        shape
        for shape in rebuilt.slides[0].shapes
        if shape.has_text_frame and shape.text_frame.text.strip()
    )
    run = first_text.text_frame.paragraphs[0].runs[0]
    assert run.font.size is not None
    assert run.font.size.pt == 40.0


def test_sparse_spec_respects_custom_theme_min_font_pt() -> None:
    subtitle_text = "长副标题" * 37
    slide = SourceSlide(
        index=1,
        layout_name="Blank",
        role_hint="cover",
        elements=[
            _text_element("p1:s1", "封面标题"),
            _text_element("p1:s2", subtitle_text, top=1.6),
            _text_element("p1:s3", "2026-10-08", top=6.9),
        ],
    )
    default_spec, default_reason = _build_sparse_page_spec(slide, 13.333, 7.5)
    assert default_spec is not None, default_reason
    assert default_spec["subtitle"] == subtitle_text
    strict_theme = Theme(layout=LayoutSpec(min_font_pt=16))
    strict_spec, strict_reason = _build_sparse_page_spec(
        slide, 13.333, 7.5, theme=strict_theme
    )
    assert strict_spec is None
    assert "cover 副标题超出骨架容量" in strict_reason


@pytest.mark.parametrize("role", ["section", "content", "other"])
def test_sparse_builder_rejects_unsupported_roles(role: str) -> None:
    slide = SourceSlide(
        index=1,
        layout_name="Blank",
        role_hint=role,
        elements=[
            _text_element("p1:s1", "标题"),
            _text_element("p1:s2", "正文", top=4.0),
        ],
    )
    spec, reason = _build_sparse_page_spec(slide, 13.333, 7.5)
    assert spec is None
    assert "cover/summary" in reason
    assert role in reason


def test_sparse_cover_summary_gates_and_fidelity(
    tmp_path: Path,
) -> None:
    src = _sparse_source(tmp_path)
    before = _sha(src)
    plan = plan_deck(src, strategy="optimize", preserve_theme_shapes=True)
    out = tmp_path / "out" / "sparse_render.pptx"
    report = transform_deck(
        src, out, plan=plan, strategy="optimize", preserve_theme_shapes=True
    )
    # 无渲染工具时也必须执行确定性断言，不允许空洞通过。
    assert _sha(src) == before
    assert out.exists()
    assert validate_pptx_package(out).ok
    assert report.slides_written == 2
    assert report.coverage == {
        "total": 5,
        "preserved": 5,
        "unsupported": 0,
        "needs_user": 0,
    }
    assert report.notes_migrated == 2
    assert report.fallbacks == []
    assert plan.pages[0].skeleton == COVER_OPTIMIZE_SKELETON
    assert plan.pages[0].optimized_page is not None
    assert plan.pages[0].optimized_page["mode"] == SPARSE_OPTIMIZE_MODE
    assert plan.pages[0].optimized_page["title"] == "2026 Q3 经营复盘（草稿版）"
    assert plan.pages[0].optimized_page["subtitle"] == (
        "汇报人：运营部 · 内部临时稿 · 目标 12.5%"
    )
    assert plan.pages[1].skeleton == SUMMARY_OPTIMIZE_SKELETON
    assert plan.pages[1].optimized_page is not None
    assert plan.pages[1].optimized_page["mode"] == SPARSE_OPTIMIZE_MODE
    assert plan.pages[1].optimized_page["items"] == [
        {
            "name": "整体达成收入目标 104.8%，但交付与门店体验仍需专项改进。",
            "desc": None,
        }
    ]
    rebuilt = Presentation(str(out))
    assert run_gates(rebuilt).issues == []
    assert _texts_by_slide(out) == [
        [
            "2026 Q3 经营复盘（草稿版）",
            "汇报人：运营部 · 内部临时稿 · 目标 12.5%",
            "2026-10-08 · 内部评审用",
        ],
        [
            "结论（待补充）",
            "整体达成收入目标 104.8%，但交付与门店体验仍需专项改进。",
        ],
    ]
    for slide, note in zip(
        rebuilt.slides,
        [
            "封面备注：保留元信息与数字 12.5%。",
            "结论备注：数字 104.8% 与术语门店体验保留。",
        ],
        strict=True,
    ):
        assert slide.notes_slide.notes_text_frame.text == note
        assert not any(
            shape.width == rebuilt.slide_width
            and shape.height == rebuilt.slide_height
            for shape in slide.shapes
        ), "稀疏页背景应为 slide 级 p:bg，不新增满版背景形状"
        bg_hex = _assert_slide_contrast(rebuilt, slide)
        assert bg_hex == Palette().dark

    if HAS_RENDER_TOOLS:
        pngs = preview_pptx(out, tmp_path / "png", dpi=110)
        visual = run_visual_gates(pngs, roles=["cover", "summary"])
        assert visual.ok, visual.issues
        assert len(visual.pages) == 2
        cover, summary = visual.pages
        assert cover.ink_ratio >= 0.02
        assert cover.max_empty_ratio <= 0.72
        assert summary.ink_ratio >= 0.02
        assert summary.max_empty_ratio <= 0.60
        assert not cover.issues
        assert not summary.issues
    else:
        # CI 无渲染工具分支：显式验证确定性替代断言覆盖输出/静态门/内容/背景。
        assert plan.pages[0].optimized_page["stats"]["contrast_fixed"] == 0
        assert plan.pages[1].optimized_page["stats"]["contrast_fixed"] == 0
        assert all(mapping.status == "preserved" for mapping in report.mappings)
        assert len(report.mappings) == 5
