#!/usr/bin/env python3
"""生成 Golden 验收 A/B 可复现语料（SV-001 / SV-002）。

产物（相对 ``examples/product/``）：
- ``ugly_decks/*.pptx``：3 份通用"真实丑稿"（封面 + 4 内容 + 结论，共 6 页），覆盖
  乱字号/非微软雅黑/文本溢出/重叠/大片空白、原生表格（列宽/合并/样式）、原生图表、
  带裁切/旋转图片，以及可被 ``refine optimize`` 命中的混乱文本页；另加 1 份
  脱敏真实案例等价合成丑稿 ``theme_card_audit_ugly.pptx``（4 页，多栏卡片含
  ``<p:style>`` 主题样式引用的 AUTO_SHAPE、中文名“微软雅黑”、9–13pt 密集注释
  标签与原生表格/图表），仅用于 RF-023 p:style 保真/optimize 回归，不含私有内容。
- ``source_docs/*``：4 份真实素材（md / txt / 标准库 zip+XML 生成的 docx /
  标准库生成的最小 PDF），供 GEN-001 摄取、GEN-002/003 生成链路使用。

设计约束：
- 仅使用项目已声明依赖（python-pptx、Pillow）与标准库，不新增依赖；
- 全部内容确定性生成（固定文本/坐标/像素/页序，固定 zip 时间戳），重复运行字节一致；
- 语料是"验收输入"，故意丑陋；它们本身不承诺通过视觉门。

用法：
    python3 examples/product/generate_fixtures.py
    python3 examples/product/generate_fixtures.py --out-dir /tmp/golden
"""

from __future__ import annotations

import argparse
import io
import re
import zipfile
from datetime import datetime
from pathlib import Path
from xml.sax.saxutils import escape

from PIL import Image, ImageDraw
from pptx import Presentation
from pptx.chart.data import ChartData
from pptx.dml.color import RGBColor
from pptx.enum.chart import XL_CHART_TYPE, XL_LEGEND_POSITION
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.oxml.ns import qn
from pptx.util import Inches, Pt

FIXED_TIME = (2026, 1, 1, 0, 0, 0)
FIXED_DT = datetime(2026, 1, 1, 0, 0, 0)
DECK_NAMES = (
    "quarterly_review_ugly.pptx",
    "market_insight_ugly.pptx",
    "product_launch_ugly.pptx",
)
THEME_DECK_NAME = "theme_card_audit_ugly.pptx"
SOURCE_DOC_NAMES = (
    "ai_ops_market_report.md",
    "manufacturing_upgrade_brief.txt",
    "quarterly_review_2026Q3.docx",
    "data_governance_policy_note.pdf",
)


def _normalize_zip_bytes(data: bytes) -> bytes:
    with zipfile.ZipFile(io.BytesIO(data)) as src:
        members = [(info.filename, src.read(info.filename)) for info in src.infolist()]
    out = io.BytesIO()
    with zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as dst:
        for name, blob in members:
            if name.endswith(".xlsx"):
                blob = _normalize_zip_bytes(blob)
            elif name == "docProps/core.xml":
                text = blob.decode("utf-8")
                text = re.sub(
                    r"(<dcterms:(?:created|modified)[^>]*>)[^<]*(</dcterms:)",
                    r"\g<1>2026-01-01T00:00:00Z\g<2>",
                    text,
                )
                blob = text.encode("utf-8")
            info = zipfile.ZipInfo(name, date_time=FIXED_TIME)
            info.compress_type = zipfile.ZIP_DEFLATED
            info.external_attr = 0o644 << 16
            dst.writestr(info, blob)
    return out.getvalue()


def _normalize_zip(path: Path) -> None:
    """固定 zip（含图表内嵌 xlsx）时间戳与核心属性时间，保证字节可复现。"""
    path.write_bytes(_normalize_zip_bytes(path.read_bytes()))


def _image_stream(kind: str) -> io.BytesIO:
    img = Image.new("RGB", (640, 360), "#E8EEF7")
    draw = ImageDraw.Draw(img)
    if kind == "gradient":
        for y in range(360):
            ratio = y / 359
            color = (
                int(18 + 70 * ratio),
                int(70 + 120 * ratio),
                int(140 + 80 * ratio),
            )
            draw.line([(0, y), (640, y)], fill=color)
        for c in range(7):
            x = 60 + c * 80
            draw.ellipse(
                [x, 90 + (c % 3) * 30, x + 110, 200 + (c % 3) * 30],
                fill="#F59E0B",
            )
        draw.line([(0, 300), (640, 60)], fill="#FFFFFF", width=8)
    elif kind == "bars":
        draw.rectangle([0, 0, 640, 360], fill="#FFF7ED")
        for i, h in enumerate((120, 180, 90, 230, 160, 260)):
            x = 60 + i * 90
            fill = "#1F6FEB" if i % 2 == 0 else "#DC2626"
            draw.rectangle([x, 320 - h, x + 60, 320], fill=fill)
        draw.line([(40, 320), (600, 320)], fill="#1F2937", width=4)
        draw.line([(40, 40), (40, 320)], fill="#1F2937", width=4)
    else:
        for y in range(360):
            ratio = y / 359
            color = (
                int(250 - 60 * ratio),
                int(240 - 90 * ratio),
                int(220 - 40 * ratio),
            )
            draw.line([(0, y), (640, y)], fill=color)
        draw.polygon([(80, 280), (280, 90), (520, 250)], fill="#0F766E")
        draw.rectangle([380, 60, 600, 180], fill="#FDE68A")
        draw.ellipse([170, 170, 420, 320], fill="#2563EB")
    buf = io.BytesIO()
    img.save(buf, format="PNG")
    buf.seek(0)
    return buf


def _set_run(
    run,
    text: str,
    *,
    font: str,
    size: float,
    color: str,
    bold: bool = False,
) -> None:
    run.text = text
    run.font.name = font
    run.font.size = Pt(size)
    run.font.bold = bold
    run.font.color.rgb = RGBColor.from_string(color)


def _add_text(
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
    align=None,
) -> None:
    box = slide.shapes.add_textbox(
        Inches(left), Inches(top), Inches(width), Inches(height)
    )
    tf = box.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = MSO_ANCHOR.TOP
    if align is not None:
        tf.paragraphs[0].alignment = align
    for index, part in enumerate(text.split("\n")):
        para = tf.paragraphs[0] if index == 0 else tf.add_paragraph()
        if align is not None:
            para.alignment = align
        run = para.add_run()
        _set_run(run, part, font=font, size=size, color=color, bold=bold)


def _set_cell(
    cell,
    text: str,
    *,
    font: str = "Arial",
    size: float = 9,
    color: str = "1F2937",
    bold: bool = False,
    fill: str | None = None,
) -> None:
    if fill:
        cell.fill.solid()
        cell.fill.fore_color.rgb = RGBColor.from_string(fill)
    tf = cell.text_frame
    tf.word_wrap = True
    tf.clear()
    para = tf.paragraphs[0]
    run = para.add_run()
    _set_run(run, text, font=font, size=size, color=color, bold=bold)


def _set_table_style(shape, style_id: str, flags: dict[str, bool]) -> None:
    tbl = shape._element.graphic.graphicData.tbl
    tbl_pr = tbl.tblPr
    for key, value in flags.items():
        tbl_pr.set(key, "1" if value else "0")
    style_el = tbl_pr.find(qn("a:tableStyleId"))
    if style_el is None:
        style_el = tbl_pr.makeelement(qn("a:tableStyleId"), {})
        tbl_pr.append(style_el)
    style_el.text = style_id


def _add_table_slide(slide, spec: dict) -> None:
    _add_text(
        slide,
        0.4,
        0.15,
        7.5,
        0.55,
        spec["title"],
        font=spec["fonts"]["head"],
        size=spec["title_size"],
        color=spec["colors"]["title"],
        bold=True,
    )
    rows = spec["rows"]
    cols = len(rows[0])
    shape = slide.shapes.add_table(
        len(rows),
        cols,
        Inches(spec["x"]),
        Inches(spec["y"]),
        Inches(spec["w"]),
        Inches(spec["h"]),
    )
    table = shape.table
    for idx, width in enumerate(spec["col_widths"]):
        table.columns[idx].width = Inches(width)
    for idx, height in enumerate(spec["row_heights"]):
        table.rows[idx].height = Inches(height)
    fills = spec["fills"]
    font = spec["fonts"]["table"]
    for r_idx, row in enumerate(rows):
        for c_idx, text in enumerate(row):
            _set_cell(
                table.cell(r_idx, c_idx),
                text,
                font=font,
                size=spec["cell_size"] if r_idx else spec["cell_size"] + 1,
                color=spec["colors"]["ink"],
                bold=r_idx == 0,
                fill=fills[(r_idx + c_idx) % len(fills)],
            )
    for r1, c1, r2, c2, merge_text in spec.get("merges", []):
        table.cell(r1, c1).merge(table.cell(r2, c2))
        if merge_text:
            _set_cell(
                table.cell(r1, c1),
                merge_text,
                font=font,
                size=spec["cell_size"] + 1,
                color=spec["colors"]["ink"],
                bold=True,
                fill=fills[0],
            )
    _set_table_style(shape, spec["style_id"], spec["style_flags"])
    if spec.get("side_note"):
        _add_text(
            slide,
            9.6,
            6.4,
            3.4,
            0.6,
            spec["side_note"],
            font=spec["fonts"]["body"],
            size=8,
            color="6B7280",
        )


def _add_chart_slide(slide, spec: dict) -> None:
    _add_text(
        slide,
        0.5,
        0.2,
        8.0,
        0.5,
        spec["title"],
        font=spec["fonts"]["head"],
        size=spec["title_size"],
        color=spec["colors"]["title"],
        bold=True,
    )
    data = ChartData()
    data.categories = spec["categories"]
    for label, values in spec["series"]:
        data.add_series(label, values)
    frame = slide.shapes.add_chart(
        spec["chart_type"],
        Inches(spec["x"]),
        Inches(spec["y"]),
        Inches(spec["w"]),
        Inches(spec["h"]),
        data,
    )
    chart = frame.chart
    chart.has_title = True
    chart.chart_title.text_frame.text = spec["chart_title"]
    chart.has_legend = True
    chart.legend.position = XL_LEGEND_POSITION.BOTTOM
    chart.legend.include_in_layout = False
    chart.font.name = spec["fonts"]["body"]
    chart.font.size = Pt(spec["chart_font"])
    for index, text in enumerate(spec["clutter"]):
        _add_text(
            slide,
            spec["clutter_xy"][index][0],
            spec["clutter_xy"][index][1],
            2.8,
            0.45,
            text,
            font=spec["fonts"]["body"],
            size=spec["body_size"],
            color="6B7280",
        )


def _add_picture_slide(slide, spec: dict) -> None:
    _add_text(
        slide,
        0.5,
        0.18,
        8.0,
        0.5,
        spec["title"],
        font=spec["fonts"]["head"],
        size=spec["title_size"],
        color=spec["colors"]["title"],
        bold=True,
    )
    pic = slide.shapes.add_picture(
        _image_stream(spec["image_kind"]),
        Inches(spec["x"]),
        Inches(spec["y"]),
        Inches(spec["w"]),
        Inches(spec["h"]),
    )
    pic.name = spec["picture_name"]
    pic._element.nvPicPr.cNvPr.set("descr", spec["alt_text"])
    pic.crop_left = spec["crop"][0]
    pic.crop_right = spec["crop"][1]
    pic.crop_top = spec["crop"][2]
    pic.crop_bottom = spec["crop"][3]
    pic.rotation = spec["rotation"]
    _add_text(
        slide,
        spec["overflow_xy"][0],
        spec["overflow_xy"][1],
        3.0,
        0.85,
        spec["overflow_text"],
        font=spec["fonts"]["body"],
        size=spec["body_size"],
        color=spec["colors"]["ink"],
    )
    _add_text(
        slide,
        spec["overlap_xy"][0],
        spec["overlap_xy"][1],
        2.4,
        0.6,
        spec["overlap_text"],
        font=spec["fonts"]["head"],
        size=spec["body_size"] + 2,
        color=spec["colors"]["title"],
        bold=True,
    )
    _add_text(
        slide,
        spec["caption_xy"][0],
        spec["caption_xy"][1],
        4.2,
        0.5,
        spec["caption"],
        font=spec["fonts"]["body"],
        size=8,
        color="6B7280",
    )


def _add_messy_text_slide(slide, spec: dict) -> None:
    _add_text(
        slide,
        spec["title_xy"][0],
        spec["title_xy"][1],
        6.0,
        0.5,
        spec["title"],
        font=spec["fonts"]["head"],
        size=spec["title_size"],
        color=spec["colors"]["title"],
        align=PP_ALIGN.CENTER,
    )
    for text, xy in zip(spec["items"], spec["item_xy"], strict=True):
        _add_text(
            slide,
            xy[0],
            xy[1],
            3.4,
            0.45,
            text,
            font=spec["fonts"]["body"],
            size=spec["body_size"],
            color=spec["colors"]["ink"],
        )


def _new_deck() -> Presentation:
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    props = prs.core_properties
    props.title = "PPTForge Golden Ugly Deck"
    props.author = "PPTForge Golden Corpus"
    props.last_modified_by = "PPTForge Golden Corpus"
    props.created = FIXED_DT
    props.modified = FIXED_DT
    props.revision = 1
    return prs


def _build_deck(deck: dict, path: Path) -> None:
    prs = _new_deck()
    blank = prs.slide_layouts[6]
    fonts = deck["fonts"]
    colors = deck["colors"]

    cover = prs.slides.add_slide(blank)
    _add_text(
        cover,
        0.6,
        0.5,
        7.0,
        0.6,
        deck["cover_title"],
        font=fonts["head"],
        size=deck["cover_title_size"],
        color=colors["title"],
        bold=True,
    )
    _add_text(
        cover,
        0.7,
        1.25,
        6.0,
        0.4,
        deck["cover_subtitle"],
        font=fonts["body"],
        size=10,
        color="6B7280",
    )
    _add_text(
        cover,
        0.7,
        6.9,
        4.0,
        0.35,
        deck["cover_footer"],
        font=fonts["body"],
        size=8,
        color="9CA3AF",
    )

    shared = {"fonts": fonts, "colors": colors}
    _add_messy_text_slide(
        prs.slides.add_slide(blank), {**deck["messy_text"], **shared}
    )
    _add_table_slide(prs.slides.add_slide(blank), {**deck["table"], **shared})
    _add_chart_slide(prs.slides.add_slide(blank), {**deck["chart"], **shared})
    _add_picture_slide(prs.slides.add_slide(blank), {**deck["picture"], **shared})

    summary = prs.slides.add_slide(blank)
    _add_text(
        summary,
        0.8,
        0.6,
        7.5,
        0.5,
        deck["summary_title"],
        font=fonts["head"],
        size=11,
        color=colors["title"],
    )
    _add_text(
        summary,
        0.9,
        6.4,
        7.0,
        0.6,
        deck["summary_line"],
        font=fonts["body"],
        size=deck["summary_size"],
        color=colors["ink"],
    )

    for slide, note in zip(prs.slides, deck["notes"], strict=True):
        if note:
            slide.notes_slide.notes_text_frame.text = note

    prs.save(str(path))
    _normalize_zip(path)


DECKS: list[dict] = [
    {
        "file": "quarterly_review_ugly.pptx",
        "fonts": {
            "head": "Comic Sans MS",
            "body": "Arial",
            "table": "Arial",
        },
        "colors": {"title": "7C3AED", "ink": "111827"},
        "cover_title": "2026 Q3 季度经营复盘（草稿版）",
        "cover_title_size": 14,
        "cover_subtitle": "汇报人：运营部 · 内部临时稿 · 请勿外传",
        "cover_footer": "2026-10-08",
        "messy_text": {
            "title": "季度核心进展",
            "title_xy": (0.6, 0.12),
            "title_size": 16,
            "body_size": 10,
            "items": [
                "增长 12.5%",
                "成本下降 8%",
                "交付周期缩短 30%",
                "客户满意度 96%",
            ],
            "item_xy": [(0.35, 1.7), (4.3, 2.1), (0.9, 4.2), (5.6, 6.35)],
        },
        "table": {
            "title": "区域业绩明细（金额：万元）",
            "title_size": 13,
            "x": 0.6,
            "y": 1.5,
            "w": 9.4,
            "h": 3.4,
            "col_widths": [3.1, 1.6, 2.2, 2.5],
            "row_heights": [0.6, 0.8, 0.9, 1.1],
            "rows": [
                ["区域", "收入", "同比", "负责人"],
                ["华东", "4,280", "+18.2%", "张敏"],
                ["华南", "3,150", "+9.4%", "李强"],
                ["合计 / 备注", "7,430", "+14.0%", "待Finance复核"],
            ],
            "merges": [(3, 0, 3, 1, "合计 7,430（含渠道返点调整）")],
            "fills": ["DCE6F5", "FFFFFF", "F3F4F6", "FEF3C7"],
            "style_id": "{5C22544A-7EE6-4342-B048-85BDC9FD1C3A}",
            "style_flags": {
                "firstRow": True,
                "bandRow": True,
                "firstCol": True,
                "lastCol": False,
                "bandCol": False,
                "lastRow": False,
                "rtl": False,
            },
            "cell_size": 9,
            "side_note": "注：华东口径含 6 月并表影响，数据待审计。",
        },
        "chart": {
            "title": "季度收入与毛利趋势",
            "title_size": 13,
            "x": 0.7,
            "y": 1.7,
            "w": 5.6,
            "h": 3.3,
            "chart_type": XL_CHART_TYPE.COLUMN_CLUSTERED,
            "chart_title": "收入 / 毛利（万元）",
            "chart_font": 8,
            "categories": ["Q1", "Q2", "Q3", "Q4E"],
            "series": [
                ("收入", [2100.0, 2440.0, 2670.0, 2910.0]),
                ("毛利", [630.0, 720.0, 845.0, 930.0]),
            ],
            "clutter": ["单位：万元", "数据来源：ERP 导出（未审计）"],
            "clutter_xy": [(8.2, 1.8), (8.2, 2.4)],
            "body_size": 9,
        },
        "picture": {
            "title": "门店改造前后对比（示意图待替换）",
            "title_size": 13,
            "image_kind": "gradient",
            "picture_name": "门店改造示意图-裁切旋转",
            "alt_text": "门店改造前后对比示意图，裁剪并旋转 12 度",
            "x": 0.7,
            "y": 1.6,
            "w": 4.6,
            "h": 2.8,
            "crop": (0.12, 0.18, 0.08, 0.14),
            "rotation": 12.0,
            "overflow_text": (
                "本期门店改造覆盖华东 12 家、华南 8 家与西南 5 家门店，"
                "单店平均改造周期 21 天，改造后客流提升 17%，客单价提升 6.8%，"
                "但部分门店因动线调整导致高峰时段排队时间增加 2.4 分钟，"
                "需要在下季度重新评估冷柜摆放、收银台数量与导视系统，"
                "同时结合会员复购数据持续跟踪改造收益，避免一次性投入之后缺乏运营跟进，"
                "并建立按周复盘机制记录异常门店的整改闭环与责任人。"
            ),
            "overflow_xy": (5.8, 1.6),
            "overlap_text": "重点：排队时长上升",
            "overlap_xy": (6.1, 2.1),
            "caption": "图 1 门店改造示意（图片已裁切并旋转，文字框故意溢出重叠）",
            "caption_xy": (5.8, 4.9),
            "body_size": 9,
        },
        "summary_title": "结论（待补充）",
        "summary_line": "整体达成收入目标，但交付与门店体验仍需专项改进。",
        "summary_size": 10,
        "notes": [
            "Golden A 丑稿 1：封面字号过小、左上角堆叠、大片空白。",
            "可被 RF-021 optimize 命中的混乱文本页（3 条轨迹 + 1 条结论带）。",
            "原生表格：列宽/行高/合并单元格/样式标志/非雅黑字体与低字号。",
            "原生柱状图：2 系列 4 分类，8pt 图例，右侧散落备注。",
            "带裁切与 12° 旋转的图片；溢出长文本与重叠文本触发 ST005/ST006。",
            "结论页仅一行 10pt 文本，大片空白（summary 视觉门预期失败）。",
        ],
    },
    {
        "file": "market_insight_ugly.pptx",
        "fonts": {
            "head": "Times New Roman",
            "body": "Verdana",
            "table": "SimSun",
        },
        "colors": {"title": "B91C1C", "ink": "1F2937"},
        "cover_title": "AI 客服市场洞察汇报",
        "cover_title_size": 13,
        "cover_subtitle": "市场部内部讨论稿 · 版本 v0.3",
        "cover_footer": "2026-11-02",
        "messy_text": {
            "title": "市场反馈速览",
            "title_xy": (0.5, 0.15),
            "title_size": 17,
            "body_size": 10,
            "items": [
                "线索转化率 23.4%",
                "客单价提升 15%",
                "响应时长下降 42%",
                "续约意向 88%",
            ],
            "item_xy": [(0.4, 1.8), (4.6, 2.35), (1.2, 4.4), (5.2, 6.4)],
        },
        "table": {
            "title": "重点行业渗透率与预算（粗表）",
            "title_size": 13,
            "x": 0.5,
            "y": 1.45,
            "w": 9.8,
            "h": 3.6,
            "col_widths": [2.6, 1.8, 2.4, 3.0],
            "row_heights": [0.55, 0.8, 0.85, 0.95],
            "rows": [
                ["行业", "渗透率", "年度预算", "关键联系人"],
                ["金融", "18%", "1,200 万", "王总监"],
                ["零售", "27%", "860 万", "陈经理"],
                ["制造", "9%", "540 万", "赵工 / 待确认"],
            ],
            "merges": [(1, 3, 2, 3, "王总监 / 陈经理（合并跟进）")],
            "fills": ["FDE2E2", "FFFFFF", "EFF6FF", "ECFDF5"],
            "style_id": "{2D5ABB26-0587-4C30-8999-92F81FD0307C}",
            "style_flags": {
                "firstRow": True,
                "bandRow": False,
                "firstCol": False,
                "lastCol": True,
                "bandCol": True,
                "lastRow": True,
                "rtl": False,
            },
            "cell_size": 9,
            "side_note": "预算为初步口径，未含渠道返点。",
        },
        "chart": {
            "title": "线索量与转化趋势",
            "title_size": 13,
            "x": 0.6,
            "y": 1.6,
            "w": 5.4,
            "h": 3.4,
            "chart_type": XL_CHART_TYPE.LINE,
            "chart_title": "月度线索 / 转化",
            "chart_font": 8,
            "categories": ["7月", "8月", "9月", "10月", "11月"],
            "series": [
                ("线索量", [820.0, 910.0, 1040.0, 980.0, 1120.0]),
                ("转化量", [180.0, 204.0, 238.0, 226.0, 262.0]),
            ],
            "clutter": ["单位：条", "口径：官网 + 渠道合并"],
            "clutter_xy": [(8.0, 1.9), (8.0, 2.5)],
            "body_size": 9,
        },
        "picture": {
            "title": "客户旅程示意（截图已拉伸/裁切）",
            "title_size": 13,
            "image_kind": "bars",
            "picture_name": "客户旅程柱状示意-裁切旋转",
            "alt_text": "客户旅程柱状示意图，裁剪并旋转 -8 度",
            "x": 0.8,
            "y": 1.55,
            "w": 4.8,
            "h": 2.9,
            "crop": (0.2, 0.1, 0.15, 0.05),
            "rotation": -8.0,
            "overflow_text": (
                "客户旅程调研覆盖 36 家企业与 214 位一线客服，"
                "发现首次响应超过 90 秒时流失率上升 12 个百分点，"
                "知识库命中率低于 70% 的团队转人工比例高出 19%，"
                "同时质检抽检覆盖率不足 5% 导致问题发现滞后，"
                "建议优先打通工单与知识库数据、建立周度质检看板，"
                "并在试点团队验证后再逐步推广到全部区域，"
                "避免一次性铺开带来培训与运维压力。"
            ),
            "overflow_xy": (6.0, 1.6),
            "overlap_text": "关键指标：90 秒",
            "overlap_xy": (6.3, 2.0),
            "caption": "图 2 客户旅程调研示意（裁切 -8° 旋转）",
            "caption_xy": (6.0, 4.9),
            "body_size": 9,
        },
        "summary_title": "小结",
        "summary_line": "市场反馈积极，下一步聚焦金融与零售两个高潜行业。",
        "summary_size": 11,
        "notes": [
            "Golden A 丑稿 2：Times New Roman/Verdana/SimSun 混用。",
            "可被 RF-021 optimize 命中的混乱文本页。",
            "原生表格：合并单元格在联系人列，自定义样式标志。",
            "原生折线图：2 系列 5 分类。",
            "带裁切与 -8° 旋转的图片；溢出文本与重叠标题。",
            "结论页稀疏，等待 optimize/redesign 覆盖。",
        ],
    },
    {
        "file": "product_launch_ugly.pptx",
        "fonts": {
            "head": "Calibri",
            "body": "Georgia",
            "table": "Comic Sans MS",
        },
        "colors": {"title": "0F766E", "ink": "1F2937"},
        "cover_title": "新产品发布计划（未排版）",
        "cover_title_size": 15,
        "cover_subtitle": "产品与增长联合草稿 · 2026-12",
        "cover_footer": "内部评审用",
        "messy_text": {
            "title": "发布目标与节奏",
            "title_xy": (0.7, 0.1),
            "title_size": 15,
            "body_size": 10,
            "items": [
                "首发覆盖 8 个城市",
                "首批种子用户 3,000 人",
                "发布周期压缩 25%",
                "上线成功率目标 99.5%",
            ],
            "item_xy": [(0.3, 1.65), (4.4, 2.05), (0.8, 4.05), (5.5, 6.45)],
        },
        "table": {
            "title": "发布排期与责任人",
            "title_size": 13,
            "x": 0.55,
            "y": 1.5,
            "w": 9.2,
            "h": 3.3,
            "col_widths": [2.4, 2.0, 1.8, 3.0],
            "row_heights": [0.55, 0.75, 0.85, 1.0],
            "rows": [
                ["阶段", "时间", "负责人", "交付物"],
                ["灰度", "12/05-12/10", "刘洋", "灰度报告"],
                ["全量", "12/12", "周宁", "发布清单"],
                ["复盘", "12/20", "产品团队", "问题与改进项"],
            ],
            "merges": [(0, 0, 0, 1, "阶段 / 时间窗口")],
            "fills": ["D1FAE5", "FFFFFF", "F0FDF4", "FEF9C3"],
            "style_id": "{5C22544A-7EE6-4342-B048-85BDC9FD1C3A}",
            "style_flags": {
                "firstRow": True,
                "bandRow": True,
                "firstCol": True,
                "lastCol": True,
                "bandCol": False,
                "lastRow": False,
                "rtl": False,
            },
            "cell_size": 9,
            "side_note": "排期依赖设计资源，待确认。",
        },
        "chart": {
            "title": "渠道占比预估",
            "title_size": 13,
            "x": 0.7,
            "y": 1.65,
            "w": 5.0,
            "h": 3.3,
            "chart_type": XL_CHART_TYPE.PIE,
            "chart_title": "首发渠道占比",
            "chart_font": 8,
            "categories": ["应用内", "官网", "合作渠道", "线下活动"],
            "series": [("占比", [42.0, 26.0, 22.0, 10.0])],
            "clutter": ["单位：%", "预估口径，可调整"],
            "clutter_xy": [(7.8, 1.9), (7.8, 2.55)],
            "body_size": 9,
        },
        "picture": {
            "title": "发布主视觉（待替换）",
            "title_size": 13,
            "image_kind": "grid",
            "picture_name": "发布主视觉-裁切旋转",
            "alt_text": "新产品发布主视觉占位图，裁剪并旋转 18 度",
            "x": 0.7,
            "y": 1.55,
            "w": 4.5,
            "h": 2.75,
            "crop": (0.05, 0.25, 0.1, 0.1),
            "rotation": 18.0,
            "overflow_text": (
                "发布会筹备需要同步确认主视觉、演示脚本、客户证言与媒体名单，"
                "目前视觉素材仅完成初稿，演示环境尚未冻结，媒体邀约名单覆盖 32 家，"
                "现场彩排计划安排两次但场地档期仍未锁定，"
                "需要在本周内明确各模块负责人、最终冻结时间与应急预案，"
                "并同步销售与客户成功团队准备FAQ、培训材料与上线通知，"
                "确保发布当天支持响应与问题升级路径清晰可用。"
            ),
            "overflow_xy": (5.7, 1.55),
            "overlap_text": "风险：场地未锁定",
            "overlap_xy": (6.0, 1.95),
            "caption": "图 3 发布主视觉占位图（裁切 18° 旋转）",
            "caption_xy": (5.7, 4.8),
            "body_size": 9,
        },
        "summary_title": "结论",
        "summary_line": "发布节奏可达成，但场地、彩排与媒体邀约需要本周内闭环。",
        "summary_size": 12,
        "notes": [
            "Golden A 丑稿 3：Calibri/Georgia/Comic Sans MS 混用。",
            "可被 RF-021 optimize 命中的混乱文本页。",
            "原生表格：首行跨列合并 + 自定义样式标志与低字号。",
            "原生饼图：单系列 4 分类。",
            "带裁切与 18° 旋转的图片；溢出文本与重叠标题。",
            "结论页稀疏，待 RF-022/RF-023 验证交付质量门。",
        ],
    },
]


THEME_DECK: dict = {
    "file": THEME_DECK_NAME,
    "cover": {
        "title": "合成样例：多栏卡片与主题样式",
        "subtitle": "通用占位文本 · 仅用于 Golden A 回归验证",
        "tag": "合成样例标签",
        "meta": "SYNTHETIC-ONLY / DEMO-01",
        "footer": "合成语料 · 通用占位 · 2026-01-01",
    },
    "cards": {
        "title": "多栏卡片布局（合成占位）",
        "hint": "REF-CARDS-01",
        "items": [
            {
                "name": "卡片-01-主题样式",
                "heading": "指标 A",
                "phase": "阶段 1",
                "body": "说明文本占位：指标 A / 阶段 1。",
                "note": "注释标签：说明文本占位（10pt）。",
                "small": "说明文本：占位注释（9pt）。",
                "ref": "TAG-A-09 / 说明文本",
            },
            {
                "name": "卡片-02-主题样式",
                "heading": "指标 B",
                "phase": "阶段 2",
                "body": "说明文本占位：指标 B / 阶段 2。",
                "note": "注释标签：说明文本占位（10pt）。",
                "small": "说明文本：占位注释（9pt）。",
                "ref": "TAG-B-09 / 说明文本",
            },
            {
                "name": "卡片-03-主题样式",
                "heading": "指标 C",
                "phase": "阶段 3",
                "body": "说明文本占位：指标 C / 阶段 3。",
                "note": "注释标签：说明文本占位（10pt）。",
                "small": "说明文本：占位注释（9pt）。",
                "ref": "TAG-C-09 / 说明文本",
            },
        ],
        "band_line1": "说明文本：本页为通用占位内容，仅用于验证多栏卡片、主题样式引用与密集注释标签。",
        "band_line2": "NOTE-10PT / 说明文本占位 / 无真实业务数据 / 标注 09pt",
        "footer": "SYNTHETIC / CARDS / 合成占位",
    },
    "table": {
        "title": "表格与图表占位（合成）",
        "rows": [
            ["项目", "阶段 1", "阶段 2", "说明"],
            ["指标 A", "10", "20", "说明文本"],
            ["指标 B", "20", "30", "占位文本"],
            ["指标 C", "30", "40", "待核实"],
        ],
        "chart": {
            "title": "占位指标趋势（合成）",
            "categories": ["阶段 1", "阶段 2", "阶段 3"],
            "series": [
                ("指标 A", [10.0, 20.0, 30.0]),
                ("指标 B", [15.0, 25.0, 35.0]),
            ],
        },
        "band_heading": "注释说明（13pt 标注）",
        "band_line1": "表格与图表均为原生对象；说明文本为合成占位。",
        "band_line2": "说明标签：指标 A / 阶段 1 / 占位值（10pt）。",
        "band_ref": "NOTE-TABLE-09 / REF-CHART-10 / 占位标签",
        "footer": "SYNTHETIC-ONLY / 表格与图表占位",
    },
    "summary": {
        "title": "结论与下一步（合成占位）",
        "cards": [
            {
                "name": "结论卡片-01-主题样式",
                "heading": "结论 A",
                "line1": "说明文本：通用占位结论。",
                "line2": "标注：指标 A / 阶段 1 / 阶段 2",
                "line3": "注释：仅用于回归验证。",
            },
            {
                "name": "结论卡片-02-主题样式",
                "heading": "结论 B",
                "line1": "说明文本：通用占位结论。",
                "line2": "标注：指标 B / 指标 C / 占位值",
                "line3": "注释：无真实业务数据。",
            },
        ],
        "band_heading": "结论带：合成占位文本（13pt 标签）",
        "band_line": "说明文本占位 / 指标 A / 指标 B / 阶段 1 / 阶段 2",
        "band_ref": "CLOSING-09 / SYNTHETIC-ONLY / 占位文本",
        "footer": "结束 · 合成占位文本 · 仅用于 Golden A 回归",
    },
    "notes": [
        "P1：合成封面页——含全宽背景带、强调色条、色块与标签形状（均为带 p:style 的 AUTO_SHAPE）。",
        "P2：多栏卡片内容页——3 个带文本卡片 + 纯装饰强调条/背景带；中文“微软雅黑”与 Consolas 标签；9–13pt 密集注释。",
        "P3：原生表格 + 原生柱状图内容页——纯装饰背景带与 9–13pt 注释标签。",
        "P4：结论页——2 个带文本结论卡片 + 背景带/强调条，保留 p:style 与低字号标签。",
    ],
}


def _theme_run(
    text: str,
    *,
    font: str = "微软雅黑",
    size: float = 10,
    color: str = "FFFFFF",
    bold: bool = False,
) -> tuple[str, str, float, str, bool]:
    return (text, font, size, color, bold)


def _add_theme_shape(
    slide,
    shape_type,
    left: float,
    top: float,
    width: float,
    height: float,
    *,
    name: str,
    lines: list[tuple[str, str, float, str, bool]] | None = None,
):
    shape = slide.shapes.add_shape(
        shape_type, Inches(left), Inches(top), Inches(width), Inches(height)
    )
    shape.name = name
    if lines:
        tf = shape.text_frame
        tf.clear()
        tf.word_wrap = True
        tf.vertical_anchor = MSO_ANCHOR.TOP
        for index, (text, font, size, color, bold) in enumerate(lines):
            para = tf.paragraphs[0] if index == 0 else tf.add_paragraph()
            para.alignment = PP_ALIGN.LEFT
            run = para.add_run()
            _set_run(run, text, font=font, size=size, color=color, bold=bold)
    return shape


def _add_theme_textbox(
    slide,
    left: float,
    top: float,
    width: float,
    height: float,
    lines: list[tuple[str, str, float, str, bool]],
):
    box = slide.shapes.add_textbox(
        Inches(left), Inches(top), Inches(width), Inches(height)
    )
    tf = box.text_frame
    tf.clear()
    tf.word_wrap = True
    tf.vertical_anchor = MSO_ANCHOR.TOP
    for index, (text, font, size, color, bold) in enumerate(lines):
        para = tf.paragraphs[0] if index == 0 else tf.add_paragraph()
        run = para.add_run()
        _set_run(run, text, font=font, size=size, color=color, bold=bold)
    return box


def _build_theme_card_audit_deck(path: Path) -> None:
    """脱敏真实案例等价合成丑稿：p:style AUTO_SHAPE、中文雅黑名、9–13pt 标签、表格/图表。"""
    prs = _new_deck()
    blank = prs.slide_layouts[6]

    cover = prs.slides.add_slide(blank)
    cov = THEME_DECK["cover"]
    _add_theme_shape(
        cover,
        MSO_SHAPE.RECTANGLE,
        0,
        5.9,
        13.333,
        1.6,
        name="封面背景带-装饰-无文本",
    )
    _add_theme_shape(
        cover,
        MSO_SHAPE.RECTANGLE,
        0.6,
        0.8,
        0.18,
        2.2,
        name="封面强调条-装饰-无文本",
    )
    _add_theme_shape(
        cover,
        MSO_SHAPE.ROUNDED_RECTANGLE,
        9.2,
        1.1,
        3.2,
        3.4,
        name="封面色块-装饰-无文本",
    )
    _add_theme_shape(
        cover,
        MSO_SHAPE.ROUNDED_RECTANGLE,
        0.95,
        2.6,
        2.6,
        0.55,
        name="封面标签-主题样式",
        lines=[_theme_run(cov["tag"], size=9, bold=True)],
    )
    _add_theme_textbox(
        cover,
        0.95,
        0.85,
        8.0,
        0.8,
        [_theme_run(cov["title"], size=18, color="1F2937", bold=True)],
    )
    _add_theme_textbox(
        cover,
        0.95,
        1.75,
        8.0,
        0.45,
        [_theme_run(cov["subtitle"], size=12, color="4B5563")],
    )
    _add_theme_textbox(
        cover,
        0.95,
        3.35,
        5.0,
        0.4,
        [_theme_run(cov["meta"], size=9, font="Consolas", color="6B7280")],
    )
    _add_theme_textbox(
        cover,
        0.8,
        6.45,
        9.0,
        0.4,
        [_theme_run(cov["footer"], size=10)],
    )

    cards = prs.slides.add_slide(blank)
    cs = THEME_DECK["cards"]
    _add_theme_shape(
        cards,
        MSO_SHAPE.RECTANGLE,
        0,
        0,
        13.333,
        0.12,
        name="顶部背景带-装饰-无文本",
    )
    _add_theme_textbox(
        cards,
        0.6,
        0.28,
        8.8,
        0.6,
        [_theme_run(cs["title"], size=16, color="1F2937", bold=True)],
    )
    _add_theme_textbox(
        cards,
        11.25,
        0.38,
        1.55,
        0.35,
        [_theme_run(cs["hint"], size=10, font="Consolas", color="6B7280")],
    )
    card_xs = (0.6, 4.744, 8.888)
    for index, (x, card) in enumerate(
        zip(card_xs, cs["items"], strict=True), start=1
    ):
        _add_theme_shape(
            cards,
            MSO_SHAPE.ROUNDED_RECTANGLE,
            x,
            1.25,
            3.844,
            3.95,
            name=card["name"],
            lines=[
                _theme_run(card["heading"], size=14, bold=True),
                _theme_run(card["phase"], size=13, bold=True),
                _theme_run(card["body"], size=11),
                _theme_run(card["note"], size=10),
                _theme_run(card["small"], size=9),
                _theme_run(card["ref"], size=9, font="Consolas"),
            ],
        )
        _add_theme_shape(
            cards,
            MSO_SHAPE.RECTANGLE,
            x + 0.25,
            4.92,
            1.2,
            0.07,
            name=f"卡片强调条-{index:02d}-装饰-无文本",
        )
    _add_theme_shape(
        cards,
        MSO_SHAPE.RECTANGLE,
        0.6,
        5.55,
        12.13,
        1.2,
        name="注释背景带-装饰-无文本",
    )
    _add_theme_textbox(
        cards,
        0.9,
        5.7,
        11.5,
        0.9,
        [
            _theme_run(cs["band_line1"], size=10),
            _theme_run(cs["band_line2"], size=9, font="Consolas"),
        ],
    )
    _add_theme_textbox(
        cards,
        0.9,
        6.9,
        8.0,
        0.32,
        [_theme_run(cs["footer"], size=9, font="Consolas", color="6B7280")],
    )

    table_slide = prs.slides.add_slide(blank)
    ts = THEME_DECK["table"]
    _add_theme_shape(
        table_slide,
        MSO_SHAPE.RECTANGLE,
        0,
        0,
        13.333,
        0.12,
        name="表格页顶部背景带-装饰-无文本",
    )
    _add_theme_shape(
        table_slide,
        MSO_SHAPE.RECTANGLE,
        0.35,
        1.1,
        0.12,
        3.0,
        name="表格页强调条-装饰-无文本",
    )
    _add_theme_textbox(
        table_slide,
        0.6,
        0.28,
        9.0,
        0.6,
        [_theme_run(ts["title"], size=16, color="1F2937", bold=True)],
    )
    rows = ts["rows"]
    table_shape = table_slide.shapes.add_table(
        len(rows),
        len(rows[0]),
        Inches(0.75),
        Inches(1.35),
        Inches(6.2),
        Inches(2.8),
    )
    table_shape.name = "原生表格-合成占位"
    table = table_shape.table
    for idx, width in enumerate((1.4, 1.5, 1.5, 1.8)):
        table.columns[idx].width = Inches(width)
    for idx, height in enumerate((0.55, 0.7, 0.75, 0.8)):
        table.rows[idx].height = Inches(height)
    for r_idx, row in enumerate(rows):
        for c_idx, text in enumerate(row):
            _set_cell(
                table.cell(r_idx, c_idx),
                text,
                font="微软雅黑",
                size=10 if r_idx == 0 else 9,
                color="1F2937",
                bold=r_idx == 0,
            )
    chart_spec = ts["chart"]
    chart_data = ChartData()
    chart_data.categories = chart_spec["categories"]
    for label, values in chart_spec["series"]:
        chart_data.add_series(label, values)
    chart_frame = table_slide.shapes.add_chart(
        XL_CHART_TYPE.COLUMN_CLUSTERED,
        Inches(7.25),
        Inches(1.35),
        Inches(5.3),
        Inches(2.8),
        chart_data,
    )
    chart_frame.name = "原生图表-合成占位"
    chart = chart_frame.chart
    chart.has_title = True
    chart.chart_title.text_frame.text = chart_spec["title"]
    chart.has_legend = True
    chart.legend.position = XL_LEGEND_POSITION.BOTTOM
    chart.legend.include_in_layout = False
    chart.font.name = "微软雅黑"
    chart.font.size = Pt(9)
    _add_theme_shape(
        table_slide,
        MSO_SHAPE.RECTANGLE,
        0.6,
        4.55,
        12.1,
        1.85,
        name="表格页注释背景带-装饰-无文本",
    )
    _add_theme_textbox(
        table_slide,
        0.9,
        4.7,
        11.5,
        1.55,
        [
            _theme_run(ts["band_heading"], size=13, bold=True),
            _theme_run(ts["band_line1"], size=11),
            _theme_run(ts["band_line2"], size=10),
            _theme_run(ts["band_ref"], size=9, font="Consolas"),
        ],
    )
    _add_theme_textbox(
        table_slide,
        0.9,
        6.75,
        8.0,
        0.32,
        [_theme_run(ts["footer"], size=9, font="Consolas", color="6B7280")],
    )

    summary = prs.slides.add_slide(blank)
    ss = THEME_DECK["summary"]
    _add_theme_shape(
        summary,
        MSO_SHAPE.RECTANGLE,
        0,
        0,
        13.333,
        0.12,
        name="结论页顶部背景带-装饰-无文本",
    )
    _add_theme_textbox(
        summary,
        0.6,
        0.28,
        9.0,
        0.6,
        [_theme_run(ss["title"], size=16, color="1F2937", bold=True)],
    )
    for index, (x, card) in enumerate(
        zip((0.7, 6.88), ss["cards"], strict=True), start=1
    ):
        _add_theme_shape(
            summary,
            MSO_SHAPE.ROUNDED_RECTANGLE,
            x,
            1.35,
            5.75,
            2.55,
            name=card["name"],
            lines=[
                _theme_run(card["heading"], size=14, bold=True),
                _theme_run(card["line1"], size=12),
                _theme_run(card["line2"], size=10),
                _theme_run(card["line3"], size=9),
            ],
        )
        _add_theme_shape(
            summary,
            MSO_SHAPE.RECTANGLE,
            x + 0.3,
            3.55,
            1.4,
            0.07,
            name=f"结论卡片强调条-{index:02d}-装饰-无文本",
        )
    _add_theme_shape(
        summary,
        MSO_SHAPE.RECTANGLE,
        0.7,
        4.3,
        11.93,
        1.45,
        name="结论带背景-装饰-无文本",
    )
    _add_theme_textbox(
        summary,
        1.0,
        4.45,
        11.3,
        1.15,
        [
            _theme_run(ss["band_heading"], size=13, bold=True),
            _theme_run(ss["band_line"], size=11),
            _theme_run(ss["band_ref"], size=9, font="Consolas"),
        ],
    )
    _add_theme_textbox(
        summary,
        0.8,
        6.5,
        9.0,
        0.35,
        [_theme_run(ss["footer"], size=10, color="4B5563")],
    )
    _add_theme_shape(
        summary,
        MSO_SHAPE.RECTANGLE,
        0,
        6.95,
        13.333,
        0.55,
        name="结论页底部背景带-装饰-无文本",
    )

    for slide, note in zip(prs.slides, THEME_DECK["notes"], strict=True):
        slide.notes_slide.notes_text_frame.text = note

    prs.save(str(path))
    _normalize_zip(path)


def _write_text(path: Path, text: str) -> None:
    path.write_text(text, encoding="utf-8")


def _docx_paragraph(text: str, style: str | None = None, bold: bool = False) -> str:
    props = f'<w:pPr><w:pStyle w:val="{style}"/></w:pPr>' if style else ""
    run_props = "<w:rPr><w:b/></w:rPr>" if bold else ""
    return (
        f"<w:p>{props}<w:r>{run_props}"
        f'<w:t xml:space="preserve">{escape(text)}</w:t></w:r></w:p>'
    )


def _docx_table(rows: list[list[str]]) -> str:
    grid = "".join('<w:gridCol w:w="2400"/>' for _ in rows[0])
    body = []
    for r_idx, row in enumerate(rows):
        cells = []
        for cell in row:
            shade = (
                '<w:shd w:val="clear" w:color="auto" w:fill="DCE6F5"/>'
                if r_idx == 0
                else ""
            )
            bold = "<w:b/>" if r_idx == 0 else ""
            cells.append(
                "<w:tc><w:tcPr>"
                f'<w:tcW w:w="2400" w:type="dxa"/>{shade}'
                "</w:tcPr><w:p><w:r><w:rPr>"
                f"{bold}"
                "</w:rPr>"
                f'<w:t xml:space="preserve">{escape(cell)}</w:t></w:r></w:p></w:tc>'
            )
        body.append("<w:tr>" + "".join(cells) + "</w:tr>")
    return (
        "<w:tbl><w:tblPr><w:tblStyle w:val=\"TableGrid\"/>"
        '<w:tblW w:w="0" w:type="auto"/></w:tblPr>'
        f"<w:tblGrid>{grid}</w:tblGrid>{''.join(body)}</w:tbl>"
    )


def _generate_docx(path: Path) -> None:
    paragraphs = [
        _docx_paragraph("2026 年第三季度经营复盘", "Heading1"),
        _docx_paragraph(
            "本季度公司实现营业收入 7,430 万元，同比增长 14.0%，"
            "毛利率提升至 31.2%，经营性现金流净额 1,280 万元。"
        ),
        _docx_paragraph("一、核心进展", "Heading2"),
        _docx_paragraph(
            "华东区域收入增长 18.2%，门店改造带来客流提升 17%；"
            "交付周期缩短 30%，客户满意度达到 96%。"
        ),
        _docx_paragraph(
            "供应链侧完成 3 家核心供应商年度议价，采购成本下降 8%，"
            "但部分门店高峰时段排队时间增加 2.4 分钟。"
        ),
        _docx_table(
            [
                ["区域", "收入（万元）", "同比", "负责人"],
                ["华东", "4,280", "+18.2%", "张敏"],
                ["华南", "3,150", "+9.4%", "李强"],
                ["合计", "7,430", "+14.0%", "运营部"],
            ]
        ),
        _docx_paragraph("二、风险与缺口", "Heading2"),
        _docx_paragraph(
            "华东口径含 6 月并表影响，数据仍待审计；门店改造后的运营跟进机制"
            "尚未固化，需按周复盘异常门店并明确整改责任人。"
        ),
        _docx_paragraph("三、下季度计划", "Heading2"),
        _docx_paragraph(
            "聚焦交付提效与门店体验，目标将交付周期再缩短 10%，"
            "并将客户满意度提升至 97%。"
        ),
    ]
    document_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        "<w:document xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\">"
        "<w:body>"
        f"{''.join(paragraphs)}"
        '<w:sectPr><w:pgSz w:w="11906" w:h="16838"/>'
        '<w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" '
        'w:header="720" w:footer="720" w:gutter="0"/></w:sectPr>'
        "</w:body></w:document>"
    )
    styles_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        "<w:styles xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\">"
        '<w:style w:type="paragraph" w:default="1" w:styleId="Normal">'
        '<w:name w:val="Normal"/></w:style>'
        '<w:style w:type="paragraph" w:styleId="Heading1">'
        '<w:name w:val="heading 1"/><w:basedOn w:val="Normal"/>'
        '<w:pPr><w:outlineLvl w:val="0"/></w:pPr>'
        '<w:rPr><w:b/><w:sz w:val="32"/></w:rPr></w:style>'
        '<w:style w:type="paragraph" w:styleId="Heading2">'
        '<w:name w:val="heading 2"/><w:basedOn w:val="Normal"/>'
        '<w:pPr><w:outlineLvl w:val="1"/></w:pPr>'
        '<w:rPr><w:b/><w:sz w:val="26"/></w:rPr></w:style>'
        '<w:style w:type="table" w:styleId="TableGrid">'
        '<w:name w:val="Table Grid"/><w:tblPr><w:tblBorders>'
        '<w:top w:val="single" w:sz="4" w:color="auto"/>'
        '<w:left w:val="single" w:sz="4" w:color="auto"/>'
        '<w:bottom w:val="single" w:sz="4" w:color="auto"/>'
        '<w:right w:val="single" w:sz="4" w:color="auto"/>'
        '<w:insideH w:val="single" w:sz="4" w:color="auto"/>'
        '<w:insideV w:val="single" w:sz="4" w:color="auto"/>'
        "</w:tblBorders></w:tblPr></w:style></w:styles>"
    )
    content_types = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        "<Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\">"
        '<Default Extension="rels" '
        'ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
        '<Default Extension="xml" ContentType="application/xml"/>'
        '<Override PartName="/word/document.xml" '
        'ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>'
        '<Override PartName="/word/styles.xml" '
        'ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>'
        '<Override PartName="/docProps/core.xml" '
        'ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>'
        '<Override PartName="/docProps/app.xml" '
        'ContentType="application/vnd.openxmlformats-officedocument.extended-properties+xml"/>'
        "</Types>"
    )
    rels = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">"
        '<Relationship Id="rId1" '
        'Type="http://schemas.openxmlformats.org/officeDocument/2006/'
        'relationships/officeDocument" '
        'Target="word/document.xml"/>'
        '<Relationship Id="rId2" '
        'Type="http://schemas.openxmlformats.org/package/2006/relationships/'
        'metadata/core-properties" '
        'Target="docProps/core.xml"/>'
        '<Relationship Id="rId3" '
        'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/'
        'extended-properties" '
        'Target="docProps/app.xml"/>'
        "</Relationships>"
    )
    document_rels = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">"
        '<Relationship Id="rId1" '
        'Type="http://schemas.openxmlformats.org/officeDocument/2006/'
        'relationships/styles" '
        'Target="styles.xml"/>'
        "</Relationships>"
    )
    core = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        "<cp:coreProperties "
        "xmlns:cp=\"http://schemas.openxmlformats.org/package/2006/"
        "metadata/core-properties\" "
        "xmlns:dc=\"http://purl.org/dc/elements/1.1/\" "
        "xmlns:dcterms=\"http://purl.org/dc/terms/\" "
        "xmlns:xsi=\"http://www.w3.org/2001/XMLSchema-instance\">"
        "<dc:title>2026 年第三季度经营复盘</dc:title>"
        "<dc:creator>PPTForge Golden Corpus</dc:creator>"
        '<dcterms:created xsi:type="dcterms:W3CDTF">'
        "2026-01-01T00:00:00Z</dcterms:created>"
        '<dcterms:modified xsi:type="dcterms:W3CDTF">'
        "2026-01-01T00:00:00Z</dcterms:modified>"
        "</cp:coreProperties>"
    )
    app = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        "<Properties xmlns=\"http://schemas.openxmlformats.org/officeDocument/2006/extended-properties\">"
        "<Application>PPTForge Golden Corpus</Application></Properties>"
    )
    members = {
        "[Content_Types].xml": content_types,
        "_rels/.rels": rels,
        "word/document.xml": document_xml,
        "word/styles.xml": styles_xml,
        "word/_rels/document.xml.rels": document_rels,
        "docProps/core.xml": core,
        "docProps/app.xml": app,
    }
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as zf:
        for name in sorted(members):
            info = zipfile.ZipInfo(name, date_time=FIXED_TIME)
            info.compress_type = zipfile.ZIP_DEFLATED
            info.external_attr = 0o644 << 16
            zf.writestr(info, members[name].encode("utf-8"))


def _generate_pdf(path: Path) -> None:
    lines = [
        "Data Governance Policy Note",
        "Version 1.0 - Internal Discussion Draft",
        "",
        "1. Purpose",
        "This note defines baseline data governance rules for analytics",
        "and AI assistant projects. It covers classification, retention,",
        "access review, and incident escalation.",
        "",
        "2. Key Targets",
        "- Data classification coverage: 100% of production tables",
        "- Access review completion: 98% per quarter",
        "- Sensitive data incidents: reduce by 40% year over year",
        "- Mean time to report an incident: under 30 minutes",
        "",
        "3. Operating Model",
        "Each business domain owns a data steward. The platform team",
        "provides catalog, lineage, and masking services. Audits run",
        "monthly and findings must close within 14 days.",
        "",
        "4. Open Gaps",
        "Legacy warehouse labels are incomplete; vendor contracts for",
        "cross-border transfer still need legal review; training for",
        "new hires is not yet mandatory.",
    ]

    def esc(text: str) -> str:
        return text.replace("\\", "\\\\").replace("(", "\\(").replace(")", "\\)")

    content_lines = ["BT", "/F1 11 Tf", "15 TL", "64 740 Td"]
    for index, line in enumerate(lines):
        if index:
            content_lines.append("T*")
        content_lines.append(f"({esc(line)}) Tj")
    content_lines.append("ET")
    stream = ("\n".join(content_lines) + "\n\n").encode("ascii")
    objects = [
        b"<< /Type /Catalog /Pages 2 0 R >>",
        b"<< /Type /Pages /Kids [3 0 R] /Count 1 >>",
        (
            b"<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] "
            b"/Resources << /Font << /F1 4 0 R >> >> /Contents 5 0 R >>"
        ),
        b"<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>",
        b"<< /Length "
        + str(len(stream)).encode("ascii")
        + b" >>\nstream\n"
        + stream
        + b"endstream",
    ]
    out = bytearray(b"%PDF-1.4\n%ASCII-only Golden fixture\n")
    offsets: list[int] = []
    for number, obj in enumerate(objects, start=1):
        offsets.append(len(out))
        out += f"{number} 0 obj\n".encode("ascii") + obj + b"\nendobj\n"
    xref_pos = len(out)
    out += f"xref\n0 {len(objects) + 1}\n".encode("ascii")
    out += b"0000000000 65535 f \n"
    for offset in offsets:
        out += f"{offset:010d} 00000 n \n".encode("ascii")
    out += (
        f"trailer\n<< /Size {len(objects) + 1} /Root 1 0 R >>\n"
        f"startxref\n{xref_pos}\n%%EOF\n"
    ).encode("ascii")
    path.write_bytes(bytes(out))


MARKDOWN_REPORT = """# 企业级 AIOps 市场洞察报告

> 来源：PPTForge Golden 语料（合成但结构真实）；
> 用于 GEN-001 摄取与 GEN-002/003 大纲/证据规划验收。

## 一、市场概况

2026 年国内企业级 AIOps 市场规模预计达到 128 亿元，同比增长 32.5%。
其中智能客服、运维自动化与数据分析助手是增长最快的三个细分方向。
头部客户的年度预算集中在 300 万至 1,200 万元区间，采购决策周期平均 4.5 个月。

## 二、客户痛点

- 告警噪音高：平均每个值班人员每天处理 180 条告警，其中 62% 为重复或低价值告警。
- 故障定位慢：跨系统排障平均耗时 47 分钟，MTTR 仍高于行业标杆 18 分钟。
- 知识沉淀难：只有 27% 的故障复盘形成可检索知识条目，人员流动导致经验流失。
- 工具割裂：监控、日志、工单与知识库之间缺少统一上下文，自动化脚本复用率不足 35%。

## 三、竞争格局与关键数据

| 维度 | 2024 | 2025 | 2026E |
| --- | --- | --- | --- |
| 市场规模（亿元） | 62 | 96.6 | 128 |
| 同比增速 | 22.0% | 55.8% | 32.5% |
| 云原生客户占比 | 41% | 56% | 68% |
| 平均客单价（万元） | 86 | 102 | 118 |

头部厂商在数据接入覆盖面上差距缩小，差异化转向根因定位准确率、
自动化闭环比例与知识资产沉淀能力。调研显示，根因定位准确率超过 85% 的
产品续约率高出 22 个百分点。

## 四、机会与建议

1. 以“告警降噪 + 根因定位”为切入口，先在金融与零售行业落地，
   目标将告警量降低 50%、MTTR 缩短 40%。
2. 用知识库与故障复盘形成数据飞轮，推动复盘沉淀率从 27% 提升到 80% 以上。
3. 建立按效果付费的试点方案，6 周内验证 3 个可量化指标，再扩展到全量环境。

## 参考

[1] 企业级 AIOps 市场追踪（2026 年度中期版），内部研究口径。
[2] 客户访谈纪要，覆盖 36 家企业与 214 位一线运维人员。
"""

TXT_BRIEF = """制造业务数字化升级说明（内部讨论稿）
====================================

一、背景
当前 3 个生产基地仍以人工巡检和事后维修为主，设备综合效率（OEE）为 72%，
平均故障响应时间 38 分钟，质量缺陷率 1.8%。随着订单小批量多品种化，
现有排产与质量追溯方式难以支撑交付要求。

二、目标（2027 年上半年）
1. OEE 从 72% 提升至 81% 以上。
2. 平均故障响应时间从 38 分钟缩短至 20 分钟以内。
3. 质量缺陷率从 1.8% 降低至 0.9%。
4. 交付周期缩短 18%，设备非计划停机时长下降 25%。

三、关键举措
- 设备联网：优先接入 42 台关键设备，采集振动、温度与运行状态数据。
- 预测性维护：基于历史维修记录与实时传感器数据建立预警模型，
  目标提前 48 小时识别高风险设备。
- 质量追溯：打通 MES 与质检系统，按批次记录原料、工艺参数与检测结果。
- 班组看板：将 OEE、停机原因与质量指标按班次展示，异常需在 2 小时内响应。

四、投入与收益
预计项目一次性投入 860 万元，年度运维投入 120 万元。
按当前产能测算，OEE 每提升 1 个百分点对应年化收益约 180 万元，
项目回收期预计 14 个月。

五、风险与依赖
数据采集接口标准不统一，部分老旧设备需要增加网关；一线班组培训需要覆盖 6 个车间、
约 240 人；项目进度依赖 IT 与生产部门联合排期，需避免与年度检修窗口冲突。
"""


def generate_all(out_dir: Path) -> list[Path]:
    out_dir.mkdir(parents=True, exist_ok=True)
    decks_dir = out_dir / "ugly_decks"
    docs_dir = out_dir / "source_docs"
    decks_dir.mkdir(parents=True, exist_ok=True)
    docs_dir.mkdir(parents=True, exist_ok=True)
    written: list[Path] = []
    for deck in DECKS:
        path = decks_dir / deck["file"]
        _build_deck(deck, path)
        written.append(path)
    md_path = docs_dir / "ai_ops_market_report.md"
    _write_text(md_path, MARKDOWN_REPORT)
    written.append(md_path)
    txt_path = docs_dir / "manufacturing_upgrade_brief.txt"
    _write_text(txt_path, TXT_BRIEF)
    written.append(txt_path)
    docx_path = docs_dir / "quarterly_review_2026Q3.docx"
    _generate_docx(docx_path)
    written.append(docx_path)
    pdf_path = docs_dir / "data_governance_policy_note.pdf"
    _generate_pdf(pdf_path)
    written.append(pdf_path)
    return written


def generate_theme_card_fixture(out_dir: Path) -> Path:
    decks_dir = out_dir / "ugly_decks"
    decks_dir.mkdir(parents=True, exist_ok=True)
    path = decks_dir / THEME_DECK_NAME
    _build_theme_card_audit_deck(path)
    return path


def generate_corpus(out_dir: Path) -> list[Path]:
    written = generate_all(out_dir)
    written.append(generate_theme_card_fixture(out_dir))
    return written


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument(
        "--out-dir",
        type=Path,
        default=Path(__file__).resolve().parent,
        help="输出根目录（默认 examples/product）",
    )
    args = parser.parse_args(argv)
    written = generate_corpus(args.out_dir)
    for path in written:
        print(f"wrote {path}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
