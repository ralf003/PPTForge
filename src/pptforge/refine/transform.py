"""Refine 受控重建（RF-006，verbatim 核心）。

按 RefinePlan 以模板/源稿为基底重建新 PPTX：
- 只读：源文件永不修改；输出必须是独立路径（不得等于源路径）；
- 基底：``load_template_base`` + ``strip_slides`` → 继承 template/source 的 theme/master/layout；
- 每页按计划版式新建 slide，清除克隆占位符后按源元素几何等比映射放置内容：
  text（段落/run 基本属性）、table（原生）、chart（原生数据）、picture（媒体复用）、
  autoshape（原生几何/纯色填充/线条/旋转/调整值；主题样式引用/特效/渐变等显式
  unsupported）、notes 迁移；
- 不支持/缺失项显式进入 report（status=unsupported/needs_user/degraded），不静默丢失/降级；
  degraded=内容/主体保留但装饰或几何近似（计入 coverage.degraded，不冒充 preserved）；
- 计划含页级 needs_user（如单元素超容量拆页）时拒绝自动 transform，避免静默产出不可信结果；
- 支持 verbatim 与 normalize：normalize 必须显式传入已确认的 NormalizeReport
  （sha256 匹配、before 逐项校验、受保护项校验，见 RF-012 ``apply_normalize_report``）；
  rewrite 仍不自动应用；
- ``verify_quality=True`` 为 opt-in 交付级质量验证（RF-022）：在 staging 中对输出跑
  静态门 / OOXML 包校验 / 真实渲染视觉门，结果写入 report ``quality`` 段；硬门失败
  抛 ``ValueError`` 且不产出目标文件，渲染工具缺失显式 ``render=unavailable`` 不阻断。
"""

from __future__ import annotations

import hashlib
import io
import json
import math
import os
import re
import shutil
import stat
import tempfile
import zipfile
from collections.abc import Sequence
from copy import deepcopy
from dataclasses import dataclass, field, replace
from pathlib import Path
from typing import Any

from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.dml.color import RGBColor
from pptx.enum.chart import XL_CHART_TYPE, XL_LEGEND_POSITION
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.oxml import parse_xml
from pptx.oxml.ns import qn
from pptx.util import Inches, Pt

from pptforge.engine.fonts import set_chart_font, set_run_font
from pptforge.engine.ooxml_fix import fix_chart_axis_ids
from pptforge.engine.shapes import strip_theme_style
from pptforge.refine.diagnose import diagnose_ir
from pptforge.refine.extract import extract_deck
from pptforge.refine.ir import (
    ContentIR,
    SourceElement,
    TextParagraph,
    TextRun,
    _theme_style_problem,
)
from pptforge.refine.native import chart_font_pt, fit_table_font_size
from pptforge.refine.normalize import NormalizeReport, apply_normalize_report
from pptforge.refine.ooxml import (
    LayoutInfo,
    add_slide_with_layout,
    find_layout,
    get_layout,
    list_layouts,
    load_template_base,
    save_presentation,
    strip_slides,
)
from pptforge.refine.optimize import (
    LAYOUT_OPTIMIZE_SKELETON,
    NATIVE_OPTIMIZE_MODE,
    OPTIMIZE_STRATEGIES,
    _contrast_safe_color,
    build_layout_optimized_placements,
    build_native_optimized_placements,
    build_optimized_page,
    layout_placements_fit,
    map_layout_placements,
    optimized_page_model,
    theme_from_profile,
)
from pptforge.refine.plan import PLAN_SCHEMA_VERSION, PlanElement, PlanPage, RefinePlan, build_plan
from pptforge.refine.quality import verify_delivery_quality
from pptforge.refine.template import load_template_profile
from pptforge.theme import FONT_FAMILY, Theme

TRANSFORM_SCHEMA_VERSION = 2
_DEFAULT_SOURCE_W = 13.333
_DEFAULT_SOURCE_H = 7.5
_EMU_PER_INCH = 914400
_AUTO_SHAPES: dict[str, Any] = {member.name: member for member in MSO_SHAPE}


def _parse_rgb(value: str | None) -> RGBColor | None:
    if value is None or len(value) != 6:
        return None
    try:
        return RGBColor.from_string(value)
    except Exception:
        return None


@dataclass
class ElementMapping:
    """一个源元素的覆盖结果：preserved / unsupported / needs_user。"""

    source_id: str
    kind: str
    status: str
    source_page: int
    target_page: int | None
    note: str = ""
    fragment_index: int | None = None

    def to_dict(self) -> dict[str, Any]:
        data: dict[str, Any] = {
            "source_id": self.source_id,
            "kind": self.kind,
            "status": self.status,
            "source_page": self.source_page,
            "target_page": self.target_page,
            "note": self.note,
        }
        if self.fragment_index is not None:
            data["fragment_index"] = self.fragment_index
        return data


@dataclass
class TransformReport:
    schema_version: int = TRANSFORM_SCHEMA_VERSION
    source_path: str = ""
    source_sha256: str = ""
    output_path: str = ""
    template_origin: str = "source"
    template_path: str | None = None
    content_mode: str = "verbatim"
    slides_written: int = 0
    mappings: list[ElementMapping] = field(default_factory=list)
    coverage: dict[str, int] = field(default_factory=dict)
    unsupported: list[str] = field(default_factory=list)
    fallbacks: list[dict[str, str]] = field(default_factory=list)
    notes_migrated: int = 0
    media_reused: int = 0
    quality: dict[str, Any] | None = None

    def to_dict(self) -> dict[str, Any]:
        data: dict[str, Any] = {
            "schema_version": self.schema_version,
            "source_path": self.source_path,
            "source_sha256": self.source_sha256,
            "output_path": self.output_path,
            "template_origin": self.template_origin,
            "template_path": self.template_path,
            "content_mode": self.content_mode,
            "slides_written": self.slides_written,
            "coverage": dict(self.coverage),
            "unsupported": list(self.unsupported),
            "fallbacks": [dict(note) for note in self.fallbacks],
            "notes_migrated": self.notes_migrated,
            "media_reused": self.media_reused,
            "mappings": [mapping.to_dict() for mapping in self.mappings],
        }
        if self.quality is not None:
            data["quality"] = deepcopy(self.quality)
        return data

    def to_json(self, indent: int = 2) -> str:
        return json.dumps(self.to_dict(), ensure_ascii=False, indent=indent)


def _load_media(source: Path, wanted: set[str]) -> dict[str, bytes]:
    media: dict[str, bytes] = {}
    if not wanted:
        return media
    with zipfile.ZipFile(source) as zf:
        available = set(zf.namelist())
        for name in sorted(wanted & available):
            media[name] = zf.read(name)
    return media


def _fallback_layout(prs) -> LayoutInfo:
    layouts = list_layouts(prs)
    if not layouts:
        raise ValueError("模板基底无可用版式")
    for layout in layouts:
        name = layout.name.casefold()
        if "blank" in name or "空白" in name:
            return layout
    return layouts[0]


def _remove_placeholders(slide) -> None:
    for shape in list(slide.shapes):
        if getattr(shape, "is_placeholder", False):
            element = shape._element
            element.getparent().remove(element)


def _map_box_values(
    box: tuple[float, float, float, float],
    source_w: float,
    source_h: float,
    target_w: float,
    target_h: float,
) -> tuple[float, float, float, float]:
    left_in, top_in, width_in, height_in = box
    if source_w <= 0 or source_h <= 0:
        scale = 1.0
    else:
        scale = min(target_w / source_w, target_h / source_h)
    offset_x = (target_w - source_w * scale) / 2
    offset_y = (target_h - source_h * scale) / 2
    left = min(max(0.0, offset_x + left_in * scale), max(0.0, target_w - 0.2))
    top = min(max(0.0, offset_y + top_in * scale), max(0.0, target_h - 0.2))
    width = max(0.2, min(width_in * scale, target_w - left))
    height = max(0.2, min(height_in * scale, target_h - top))
    return left, top, width, height


def _scaled_box(
    element: SourceElement,
    source_w: float,
    source_h: float,
    target_w: float,
    target_h: float,
) -> tuple[float, float, float, float]:
    if (
        element.left_in is None
        or element.top_in is None
        or element.width_in is None
        or element.height_in is None
    ):
        return (
            0.85,
            1.75,
            max(1.0, target_w - 1.7),
            min(2.0, max(0.5, target_h - 2.0)),
        )
    return _map_box_values(
        (
            float(element.left_in),
            float(element.top_in),
            float(element.width_in),
            float(element.height_in),
        ),
        source_w,
        source_h,
        target_w,
        target_h,
    )


_CHART_TYPE_NAMES = (
    "AREA",
    "AREA_STACKED",
    "AREA_STACKED_100",
    "BAR_CLUSTERED",
    "BAR_STACKED",
    "BAR_STACKED_100",
    "BAR_OF_PIE",
    "COLUMN_CLUSTERED",
    "COLUMN_STACKED",
    "COLUMN_STACKED_100",
    "DOUGHNUT",
    "DOUGHNUT_EXPLODED",
    "LINE",
    "LINE_MARKERS",
    "LINE_MARKERS_STACKED",
    "LINE_MARKERS_STACKED_100",
    "LINE_STACKED",
    "LINE_STACKED_100",
    "PIE",
    "PIE_EXPLODED",
    "PIE_OF_PIE",
    "RADAR",
    "RADAR_FILLED",
    "RADAR_MARKERS",
)
_CHART_TYPES: dict[str, Any] = {
    name: getattr(XL_CHART_TYPE, name)
    for name in _CHART_TYPE_NAMES
    if hasattr(XL_CHART_TYPE, name)
}


def _xl_chart_type(chart_type: str | None) -> Any | None:
    if not chart_type:
        return None
    name = chart_type.split(" ")[0].split("(")[0].strip().upper()
    return _CHART_TYPES.get(name)


_ALIGNMENTS_MAP = {
    "l": PP_ALIGN.LEFT,
    "ctr": PP_ALIGN.CENTER,
    "r": PP_ALIGN.RIGHT,
    "just": PP_ALIGN.JUSTIFY,
    "dist": PP_ALIGN.DISTRIBUTE,
    "thaiDist": PP_ALIGN.THAI_DISTRIBUTE,
    "justLow": PP_ALIGN.JUSTIFY_LOW,
}
def _apply_text_frame_props(frame, element: SourceElement) -> None:
    if element.text_anchor:
        frame._txBody.bodyPr.set("anchor", element.text_anchor)
    for attr_name, value in (
        ("margin_left", element.text_margin_left_in),
        ("margin_right", element.text_margin_right_in),
        ("margin_top", element.text_margin_top_in),
        ("margin_bottom", element.text_margin_bottom_in),
    ):
        if value is not None:
            setattr(frame, attr_name, Inches(value))


_PPR_BULLET_TAGS = (
    "a:buClr",
    "a:buClrTx",
    "a:buSzPct",
    "a:buSzPts",
    "a:buSzTx",
    "a:buFont",
    "a:buFontTx",
    "a:buNone",
    "a:buAutoNum",
    "a:buChar",
)
_PPR_BULLET_SUCCESSORS = tuple(
    qn(tag) for tag in ("a:tabLst", "a:defRPr", "a:extLst")
)


def _insert_ppr_child(pPr, node) -> None:
    for successor in _PPR_BULLET_SUCCESSORS:
        found = pPr.find(successor)
        if found is not None:
            found.addprevious(node)
            return
    pPr.append(node)


_PPR_AFTER_SPACING = tuple(
    qn(tag)
    for tag in (
        "a:buClrTx",
        "a:buClr",
        "a:buSzTx",
        "a:buSzPct",
        "a:buSzPts",
        "a:buFontTx",
        "a:buFont",
        "a:buNone",
        "a:buAutoNum",
        "a:buChar",
        "a:tabLst",
        "a:defRPr",
        "a:extLst",
    )
)


def _insert_before_spacing_successors(
    pPr, node, successors: tuple[str, ...]
) -> None:
    for child in list(pPr):
        if child.tag in successors:
            child.addprevious(node)
            return
    pPr.append(node)


def _apply_paragraph_spacing_pct(out_para, para) -> None:
    pPr = out_para._p.get_or_add_pPr()
    specs = (
        (
            "space_before_pct",
            "a:spcBef",
            (qn("a:spcAft"),) + _PPR_AFTER_SPACING,
        ),
        ("space_after_pct", "a:spcAft", _PPR_AFTER_SPACING),
    )
    for field_name, tag, successors in specs:
        pct = getattr(para, field_name)
        if pct is None:
            continue
        for existing in pPr.findall(qn(tag)):
            pPr.remove(existing)
        node = pPr.makeelement(qn(tag), {})
        child = pPr.makeelement(
            qn("a:spcPct"), {"val": str(round(pct * 1000))}
        )
        node.append(child)
        _insert_before_spacing_successors(pPr, node, successors)


def _apply_paragraph_bullet(out_para, para) -> None:
    pPr = out_para._p.get_or_add_pPr()
    if para.left_indent_in is not None:
        pPr.set("marL", str(round(para.left_indent_in * _EMU_PER_INCH)))
    if para.hanging_indent_in is not None:
        pPr.set("indent", str(round(para.hanging_indent_in * _EMU_PER_INCH)))
    for tag in _PPR_BULLET_TAGS:
        for existing in pPr.findall(qn(tag)):
            pPr.remove(existing)
    if para.bullet_none:
        _insert_ppr_child(pPr, pPr.makeelement(qn("a:buNone"), {}))
        return
    if para.bullet_char is None and para.bullet_auto_num_type is None:
        return
    if para.bullet_color_hex:
        bu_clr = pPr.makeelement(qn("a:buClr"), {})
        srgb = pPr.makeelement(
            qn("a:srgbClr"), {"val": para.bullet_color_hex.upper()}
        )
        bu_clr.append(srgb)
        _insert_ppr_child(pPr, bu_clr)
    if para.bullet_size_pct is not None:
        bu_size = pPr.makeelement(
            qn("a:buSzPct"),
            {"val": str(round(para.bullet_size_pct * 1000))},
        )
        _insert_ppr_child(pPr, bu_size)
    if para.bullet_font:
        bu_font = pPr.makeelement(
            qn("a:buFont"), {"typeface": para.bullet_font}
        )
        _insert_ppr_child(pPr, bu_font)
    if para.bullet_auto_num_type is not None:
        attrs = {"type": para.bullet_auto_num_type}
        if para.bullet_auto_num_start is not None:
            attrs["start"] = str(para.bullet_auto_num_start)
        _insert_ppr_child(
            pPr, pPr.makeelement(qn("a:buAutoNum"), attrs)
        )
        return
    assert para.bullet_char is not None
    bu_char = pPr.makeelement(qn("a:buChar"), {"char": para.bullet_char})
    _insert_ppr_child(pPr, bu_char)


def _fill_text_frame(
    frame, element: SourceElement, *, rich_text: bool = False
) -> None:
    frame.word_wrap = True
    if rich_text:
        _apply_text_frame_props(frame, element)
    first = True
    for para in element.paragraphs:
        out_para = frame.paragraphs[0] if first else frame.add_paragraph()
        first = False
        out_para.level = max(0, min(8, para.level))
        if rich_text:
            if para.alignment in _ALIGNMENTS_MAP:
                out_para.alignment = _ALIGNMENTS_MAP[para.alignment]
            if para.line_spacing_pct is not None:
                out_para.line_spacing = para.line_spacing_pct / 100.0
            elif para.line_spacing_pt is not None:
                out_para.line_spacing = Pt(para.line_spacing_pt)
            if para.space_before_pt is not None:
                out_para.space_before = Pt(para.space_before_pt)
            if para.space_after_pt is not None:
                out_para.space_after = Pt(para.space_after_pt)
            _apply_paragraph_spacing_pct(out_para, para)
            _apply_paragraph_bullet(out_para, para)
        for run in para.runs:
            out_run = out_para.add_run()
            out_run.text = run.text
            if run.bold is not None:
                out_run.font.bold = run.bold
            if run.italic is not None:
                out_run.font.italic = run.italic
            if run.size_pt is not None:
                out_run.font.size = Pt(run.size_pt)
            if run.font_name:
                if rich_text:
                    set_run_font(out_run, run.font_name)
                else:
                    out_run.font.name = run.font_name
            if run.color_hex:
                out_run.font.color.rgb = RGBColor.from_string(run.color_hex)


def _add_text(
    slide,
    element: SourceElement,
    box: tuple[float, float, float, float],
    *,
    rich_text: bool = False,
) -> None:
    left, top, width, height = box
    shape = slide.shapes.add_textbox(
        Inches(left), Inches(top), Inches(width), Inches(height)
    )
    if element.name:
        shape.name = element.name
    _fill_text_frame(shape.text_frame, element, rich_text=rich_text)


def _add_autoshape(
    slide,
    element: SourceElement,
    box: tuple[float, float, float, float],
    *,
    include_text: bool = True,
    rich_text: bool = False,
) -> tuple[str, str]:
    if not element.auto_shape_type:
        return "needs_user", "AUTO_SHAPE 缺少形状类型"
    if (element.fill_in_style or element.line_in_style) and not element.theme_style_xml:
        return (
            "needs_user",
            "AUTO_SHAPE fill_in_style/line_in_style 需要 p:style 主题样式引用",
        )
    shape_type = _AUTO_SHAPES.get(element.auto_shape_type)
    if shape_type is None:
        return "needs_user", f"不支持的 AUTO_SHAPE 类型：{element.auto_shape_type!r}"
    fill_rgb: RGBColor | None = None
    if element.fill_color is not None:
        fill_rgb = _parse_rgb(element.fill_color)
        if fill_rgb is None:
            return "needs_user", f"AUTO_SHAPE 填充色非法：{element.fill_color!r}"
    line_rgb: RGBColor | None = None
    if element.line_color is not None:
        line_rgb = _parse_rgb(element.line_color)
        if line_rgb is None:
            return "needs_user", f"AUTO_SHAPE 线条颜色非法：{element.line_color!r}"
    if element.line_width_pt is not None and (
        not math.isfinite(element.line_width_pt) or element.line_width_pt <= 0
    ):
        return "needs_user", f"AUTO_SHAPE 线宽非法：{element.line_width_pt!r}"
    if not math.isfinite(element.rotation_deg):
        return "needs_user", f"AUTO_SHAPE 旋转角度非法：{element.rotation_deg!r}"
    if any(not math.isfinite(value) for value in element.adjustments):
        return "needs_user", "AUTO_SHAPE 调整值非法"
    style_node = None
    if element.theme_style_xml:
        style_problem = _theme_style_problem(element.theme_style_xml)
        if style_problem:
            return (
                "needs_user",
                f"AUTO_SHAPE 主题样式引用校验失败：{style_problem}",
            )
        try:
            style_node = parse_xml(element.theme_style_xml.encode("utf-8"))
        except Exception as exc:
            return "needs_user", f"AUTO_SHAPE 主题样式引用解析失败：{exc}"
    left, top, width, height = box
    shape = slide.shapes.add_shape(
        shape_type, Inches(left), Inches(top), Inches(width), Inches(height)
    )
    if style_node is not None:
        sp = shape._element
        for existing_style in sp.findall(qn("p:style")):
            sp.remove(existing_style)
    else:
        strip_theme_style(shape)
    if element.fill_in_style:
        pass
    elif fill_rgb is not None:
        shape.fill.solid()
        shape.fill.fore_color.rgb = fill_rgb
    else:
        shape.fill.background()
    if element.line_in_style:
        pass
    elif line_rgb is not None:
        shape.line.color.rgb = line_rgb
        width_pt = element.line_width_pt if element.line_width_pt is not None else 0.75
        shape.line.width = Pt(width_pt)
    else:
        shape.line.fill.background()
    if element.effect_none:
        shape.shadow.inherit = False
    if style_node is not None:
        shape._element.spPr.addnext(style_node)
    if element.rotation_deg:
        shape.rotation = element.rotation_deg
    if element.name:
        shape.name = element.name
    adjustment_note = ""
    if element.adjustments:
        try:
            if len(shape.adjustments) == len(element.adjustments):
                for idx, value in enumerate(element.adjustments):
                    shape.adjustments[idx] = value
            else:
                adjustment_note = "AUTO_SHAPE 调整值数量不匹配未应用（几何近似）"
        except Exception as exc:
            adjustment_note = f"AUTO_SHAPE 调整值应用失败：{exc}"
    note_parts: list[str] = []
    if style_node is not None:
        note_parts.append("保留主题样式引用（p:style）")
    if include_text and element.paragraphs:
        _fill_text_frame(shape.text_frame, element, rich_text=rich_text)
        note_parts.append("AUTO_SHAPE 文本版式为近似重建")
    elif include_text and rich_text and (
        element.text_anchor is not None
        or element.text_margin_left_in is not None
        or element.text_margin_right_in is not None
        or element.text_margin_top_in is not None
        or element.text_margin_bottom_in is not None
    ):
        _apply_text_frame_props(shape.text_frame, element)
    if adjustment_note:
        note_parts.append(adjustment_note)
        return "degraded", "；".join(note_parts)
    return "preserved", "；".join(note_parts)


def _fit_lengths(values: list[float], total: float, count: int) -> list[float]:
    if count <= 0:
        return []
    if not values or len(values) != count or sum(values) <= 0:
        return [total / count] * count
    scale = total / sum(values)
    scaled = [max(0.0, value * scale) for value in values]
    minimum = 0.05
    if total >= minimum * count:
        scaled = [max(minimum, value) for value in scaled]
    current = sum(scaled)
    if current <= 0:
        return [total / count] * count
    factor = total / current
    return [value * factor for value in scaled]


def _add_table(
    slide,
    element: SourceElement,
    box: tuple[float, float, float, float],
    *,
    optimize: bool = False,
    theme: Theme | None = None,
) -> None:
    rows = element.table_rows
    left, top, width, height = box
    nrows = len(rows)
    ncols = max((len(row) for row in rows), default=0)
    allowed_flags = (
        "firstRow",
        "bandRow",
        "firstCol",
        "lastCol",
        "bandCol",
        "lastRow",
        "rtl",
    )
    for attr in element.table_style_flags:
        if attr not in allowed_flags:
            raise ValueError(f"不支持的表格样式标志：{attr}")
    merges: list[tuple[int, int, int, int]] = []
    occupied: set[tuple[int, int]] = set()
    for merge in element.table_merged_cells:
        if len(merge) != 4:
            raise ValueError(f"表格合并单元格格式非法：{merge}")
        row_idx, col_idx, span_rows, span_cols = merge
        if span_rows == 1 and span_cols == 1:
            raise ValueError(f"表格合并单元格退化：{merge}")
        if (
            row_idx < 0
            or col_idx < 0
            or span_rows < 1
            or span_cols < 1
            or row_idx + span_rows > nrows
            or col_idx + span_cols > ncols
        ):
            raise ValueError(f"表格合并单元格越界：{merge}")
        region = {
            (r, c)
            for r in range(row_idx, row_idx + span_rows)
            for c in range(col_idx, col_idx + span_cols)
        }
        if region & occupied:
            raise ValueError(f"表格合并单元格重叠：{merge}")
        occupied |= region
        merges.append((row_idx, col_idx, span_rows, span_cols))
    spanned: set[tuple[int, int]] = set()
    for row_idx, col_idx, span_rows, span_cols in merges:
        for r in range(row_idx, row_idx + span_rows):
            for c in range(col_idx, col_idx + span_cols):
                if (r, c) != (row_idx, col_idx):
                    spanned.add((r, c))

    shape = slide.shapes.add_table(
        nrows, ncols, Inches(left), Inches(top), Inches(width), Inches(height)
    )
    if optimize and element.name:
        shape.name = element.name
    try:
        table = shape.table
        widths = _fit_lengths(element.table_col_widths_in, width, ncols)
        heights = _fit_lengths(element.table_row_heights_in, height, nrows)
        for ci, value in enumerate(widths):
            table.columns[ci].width = Inches(value)
        for ri, value in enumerate(heights):
            table.rows[ri].height = Inches(value)
        shape.width = sum(column.width for column in table.columns)
        shape.height = sum(row.height for row in table.rows)
        for ri, row in enumerate(rows):
            for ci in range(ncols):
                if (ri, ci) in spanned:
                    continue
                text = row[ci] if ci < len(row) else ""
                cell = table.cell(ri, ci)
                cell.text = str(text)
                cell.text_frame.word_wrap = True
        for row_idx, col_idx, span_rows, span_cols in merges:
            table.cell(row_idx, col_idx).merge(
                table.cell(row_idx + span_rows - 1, col_idx + span_cols - 1)
            )
        tbl_pr = table._tbl.tblPr
        for attr in allowed_flags:
            tbl_pr.set(attr, "1" if element.table_style_flags.get(attr, False) else "0")
        style_el = tbl_pr.find(qn("a:tableStyleId"))
        if element.table_style_id:
            if style_el is None:
                style_el = tbl_pr.makeelement(qn("a:tableStyleId"), {})
                ext = tbl_pr.find(qn("a:extLst"))
                if ext is not None:
                    tbl_pr.insert(list(tbl_pr).index(ext), style_el)
                else:
                    tbl_pr.append(style_el)
            style_el.text = element.table_style_id
        elif style_el is not None:
            tbl_pr.remove(style_el)
        if optimize:
            _style_optimized_table(
                table,
                element,
                box,
                nrows=nrows,
                ncols=ncols,
                spanned=spanned,
                theme=theme or Theme(),
            )
    except Exception:
        slide.shapes._spTree.remove(shape._element)
        raise


def _style_optimized_table(
    table,
    element: SourceElement,
    box: tuple[float, float, float, float],
    *,
    nrows: int,
    ncols: int,
    spanned: set[tuple[int, int]],
    theme: Theme,
) -> None:
    min_pt = max(13, int(theme.layout.min_font_pt))
    fitted = fit_table_font_size(
        element,
        box,
        min_pt=min_pt,
        base_pt=float(theme.scale.body),
    )
    font_pt = fitted if fitted is not None else min_pt
    palette = theme.palette
    styles = element.table_cell_styles
    style_grid_ok = (
        isinstance(styles, list)
        and len(styles) == nrows
        and all(isinstance(row, list) and len(row) == ncols for row in styles)
    )
    for row_idx in range(nrows):
        for col_idx in range(ncols):
            if (row_idx, col_idx) in spanned:
                continue
            cell = table.cell(row_idx, col_idx)
            style = (
                styles[row_idx][col_idx]
                if style_grid_ok
                else None
            )
            fill_hex = (
                style.fill_hex
                if style is not None and style.fill_hex
                else (
                    palette.dark
                    if row_idx == 0
                    else (palette.white if row_idx % 2 == 1 else palette.tint)
                )
            )
            try:
                cell.fill.solid()
                cell.fill.fore_color.rgb = RGBColor.from_string(fill_hex)
            except Exception:
                pass
            cell.margin_left = Inches(0.08)
            cell.margin_right = Inches(0.08)
            cell.margin_top = Inches(0.04)
            cell.margin_bottom = Inches(0.04)
            cell.vertical_anchor = MSO_ANCHOR.MIDDLE
            base_color = (
                style.color_hex
                if style is not None and style.color_hex
                else (palette.white if row_idx == 0 else palette.dark)
            )
            bold = (
                bool(style.bold)
                if style is not None and style.bold is not None
                else row_idx == 0
            )
            safe_color, _changed = _contrast_safe_color(
                base_color.upper(),
                fill_hex.upper(),
                size_pt=float(font_pt),
                bold=bold,
            )
            italic = bool(style.italic) if style is not None and style.italic else False
            alignment = (
                _ALIGNMENTS_MAP.get(style.alignment)
                if style is not None and style.alignment
                else None
            )
            for para in cell.text_frame.paragraphs:
                para.alignment = alignment or PP_ALIGN.LEFT
                for run in para.runs:
                    set_run_font(run, FONT_FAMILY)
                    run.font.size = Pt(font_pt)
                    run.font.bold = bold
                    run.font.italic = italic
                    run.font.color.rgb = RGBColor.from_string(safe_color)


def _ensure_chart_script_fonts(rpr, family: str) -> None:
    order = (
        "a:latin",
        "a:ea",
        "a:cs",
        "a:sym",
        "a:hlinkClick",
        "a:hlinkMouseOver",
        "a:rtl",
        "a:extLst",
    )
    for index, tag in enumerate(("a:latin", "a:ea", "a:cs")):
        node = rpr.find(qn(tag))
        if node is None:
            node = rpr.makeelement(qn(tag), {})
            inserted = False
            for successor in order[index + 1 :]:
                following = rpr.find(qn(successor))
                if following is not None:
                    following.addprevious(node)
                    inserted = True
                    break
            if not inserted:
                rpr.append(node)
        node.set("typeface", family)


def _normalize_chart_text_xml(
    chart, *, family: str, font_pt: float, color_hex: str
) -> None:
    chart_space = getattr(chart, "_chartSpace", None)
    if chart_space is None:
        return
    for tag in ("a:defRPr", "a:rPr"):
        for rpr in list(chart_space.iter(qn(tag))):
            raw = rpr.get("sz")
            try:
                existing = int(raw) if raw is not None else 0
            except ValueError:
                existing = 0
            if existing < int(round(font_pt * 100)):
                rpr.set("sz", str(int(round(font_pt * 100))))
            has_fill = any(
                rpr.find(qn(fill_tag)) is not None
                for fill_tag in (
                    "a:noFill",
                    "a:solidFill",
                    "a:gradFill",
                    "a:pattFill",
                    "a:blipFill",
                    "a:grpFill",
                )
            )
            if not has_fill:
                fill = rpr.makeelement(qn("a:solidFill"), {})
                clr = rpr.makeelement(qn("a:srgbClr"), {"val": color_hex})
                fill.append(clr)
                ln = rpr.find(qn("a:ln"))
                if ln is not None:
                    ln.addnext(fill)
                else:
                    rpr.insert(0, fill)
            _ensure_chart_script_fonts(rpr, family)


def _style_optimized_chart(chart, theme: Theme, *, font_pt: float) -> None:
    palette = theme.palette
    family = theme.font_family
    dark = palette.dark
    try:
        set_chart_font(chart, family)
        chart.font.size = Pt(font_pt)
        chart.font.color.rgb = RGBColor.from_string(dark)
    except Exception:
        pass
    try:
        if chart.has_title and chart.chart_title is not None:
            title_pt = max(font_pt + 2, 15.0)
            for para in chart.chart_title.text_frame.paragraphs:
                para.alignment = PP_ALIGN.CENTER
                for run in para.runs:
                    set_run_font(run, family)
                    run.font.size = Pt(title_pt)
                    run.font.bold = True
                    run.font.color.rgb = RGBColor.from_string(dark)
    except Exception:
        pass
    try:
        chart.has_legend = len(chart.series) > 1 or chart.chart_type in (
            XL_CHART_TYPE.PIE,
            XL_CHART_TYPE.PIE_EXPLODED,
            XL_CHART_TYPE.DOUGHNUT,
        )
        if chart.has_legend and chart.legend is not None:
            chart.legend.position = XL_LEGEND_POSITION.BOTTOM
            chart.legend.include_in_layout = False
    except Exception:
        pass
    for axis_name in ("category_axis", "value_axis"):
        try:
            axis = getattr(chart, axis_name)
            axis.tick_labels.font.size = Pt(font_pt)
            axis.tick_labels.font.name = family
            axis.tick_labels.font.color.rgb = RGBColor.from_string(dark)
        except Exception:
            continue
    chart_type = chart.chart_type
    series_colors = [palette.blue, palette.cyan, palette.amber, palette.red, palette.tint_alt]
    try:
        if chart_type in (XL_CHART_TYPE.PIE, XL_CHART_TYPE.PIE_EXPLODED) and chart.series:
            for idx, point in enumerate(chart.series[0].points):
                point.format.fill.solid()
                point.format.fill.fore_color.rgb = RGBColor.from_string(
                    series_colors[idx % len(series_colors)]
                )
        else:
            for idx, series in enumerate(chart.series):
                color = RGBColor.from_string(series_colors[idx % len(series_colors)])
                if chart_type in (
                    XL_CHART_TYPE.LINE,
                    XL_CHART_TYPE.LINE_MARKERS,
                    XL_CHART_TYPE.LINE_STACKED,
                    XL_CHART_TYPE.LINE_MARKERS_STACKED,
                    XL_CHART_TYPE.LINE_STACKED_100,
                    XL_CHART_TYPE.LINE_MARKERS_STACKED_100,
                ):
                    series.format.line.color.rgb = color
                    series.format.line.width = Pt(2.25)
                else:
                    series.format.fill.solid()
                    series.format.fill.fore_color.rgb = color
    except Exception:
        pass
    _normalize_chart_text_xml(
        chart,
        family=family,
        font_pt=font_pt,
        color_hex=dark,
    )


def _add_chart(
    slide,
    element: SourceElement,
    box: tuple[float, float, float, float],
    chart_kind: Any,
    *,
    optimize: bool = False,
    theme: Theme | None = None,
) -> None:
    left, top, width, height = box
    data = CategoryChartData()
    data.categories = list(element.chart_categories)
    for series in element.chart_series:
        data.add_series(series.label, list(series.values))
    frame = slide.shapes.add_chart(
        chart_kind,
        Inches(left),
        Inches(top),
        Inches(width),
        Inches(height),
        data,
    )
    if optimize and element.name:
        frame.name = element.name
    title = (element.chart_title or "").strip()
    if optimize:
        frame.chart.has_title = bool(title)
        if title:
            frame.chart.chart_title.text_frame.text = title
        resolved_theme = theme or Theme()
        font_pt = float(chart_font_pt(resolved_theme, box))
        _style_optimized_chart(frame.chart, resolved_theme, font_pt=font_pt)
    elif title:
        chart = frame.chart
        chart.has_title = True
        chart.chart_title.text_frame.text = title


def _add_picture(
    slide,
    element: SourceElement,
    box: tuple[float, float, float, float],
    media: dict[str, bytes],
    media_by_sha: dict[str, str],
) -> Any | None:
    data = media.get(element.media_part) if element.media_part else None
    if data is None and element.media_sha256:
        part = media_by_sha.get(element.media_sha256)
        if part:
            data = media.get(part)
    if data is None:
        return None
    left, top, width, height = box
    try:
        picture = slide.shapes.add_picture(
            io.BytesIO(data), Inches(left), Inches(top), Inches(width), Inches(height)
        )
    except Exception:
        return None
    return picture


def _restore_picture_appearance(picture, element: SourceElement) -> None:
    if element.name:
        if not isinstance(element.name, str):
            raise ValueError("图片名称非法")
        picture.name = element.name
    if element.alt_text is not None:
        if not isinstance(element.alt_text, str):
            raise ValueError("图片替代文本非法")
        picture._element.nvPicPr.cNvPr.set("descr", element.alt_text)
    for label, value in (
        ("crop_left", element.crop_left),
        ("crop_right", element.crop_right),
        ("crop_top", element.crop_top),
        ("crop_bottom", element.crop_bottom),
    ):
        if (
            not isinstance(value, (int, float))
            or isinstance(value, bool)
            or not math.isfinite(float(value))
            or not (-1.0 <= float(value) <= 1.0)
        ):
            raise ValueError(f"图片裁切值非法：{label}={value!r}")
    if (
        not isinstance(element.rotation_deg, (int, float))
        or isinstance(element.rotation_deg, bool)
        or not math.isfinite(float(element.rotation_deg))
    ):
        raise ValueError(f"图片旋转角非法：{element.rotation_deg!r}")
    if element.crop_left:
        picture.crop_left = element.crop_left
    if element.crop_right:
        picture.crop_right = element.crop_right
    if element.crop_top:
        picture.crop_top = element.crop_top
    if element.crop_bottom:
        picture.crop_bottom = element.crop_bottom
    if element.rotation_deg:
        picture.rotation = element.rotation_deg


def _place_element(
    slide,
    element: SourceElement,
    box: tuple[float, float, float, float],
    media: dict[str, bytes],
    media_by_sha: dict[str, str],
    *,
    rich_text: bool = False,
) -> tuple[str, str]:
    if element.kind == "autoshape":
        status, note = _add_autoshape(slide, element, box, rich_text=rich_text)
        if status == "needs_user" and element.paragraphs and rich_text:
            text_fallback = deepcopy(element)
            text_fallback.name = (
                f"{element.name} 文本" if element.name else "形状文本"
            )
            _add_text(slide, text_fallback, box, rich_text=rich_text)
            note = f"{note}；形状未重建，文本已以文本框保留"
        return status, note
    if element.kind == "text":
        _add_text(slide, element, box, rich_text=rich_text)
        return "preserved", "文本版式（对齐/行距/边距等）为近似重建"
    if element.kind == "table":
        if (
            not element.table_rows
            or max((len(row) for row in element.table_rows), default=0) == 0
        ):
            return "needs_user", "表格无数据"
        try:
            _add_table(slide, element, box)
        except Exception as exc:
            return "needs_user", f"表格重建失败：{exc}"
        row_count = len(element.table_rows)
        col_count = max((len(row) for row in element.table_rows), default=0)
        preserved_parts: list[str] = []
        if (
            element.table_col_widths_in
            and len(element.table_col_widths_in) == col_count
        ):
            preserved_parts.append("列宽比例")
        if (
            element.table_row_heights_in
            and len(element.table_row_heights_in) == row_count
        ):
            preserved_parts.append("行高比例")
        if element.table_merged_cells:
            preserved_parts.append("合并单元格")
        if element.table_style_id:
            preserved_parts.append("样式引用")
        if preserved_parts:
            note = "表格样式为近似重建；已保留：" + "、".join(preserved_parts)
        else:
            note = "表格样式/列宽为近似重建"
        return "preserved", note
    if element.kind == "chart":
        if not element.chart_series:
            return "needs_user", "图表缺少系列数据"
        if not element.chart_categories:
            return "needs_user", "图表缺少分类数据"
        chart_kind = _xl_chart_type(element.chart_type)
        if chart_kind is None:
            return "needs_user", f"不支持的图表类型：{element.chart_type!r}"
        expected = len(element.chart_categories)
        if any(len(series.values) != expected for series in element.chart_series):
            return "needs_user", "图表系列数值数量与分类数量不一致"
        _add_chart(slide, element, box, chart_kind)
        return "preserved", "图表数据/类型/标题保留；图表样式为近似重建"
    if element.kind == "picture":
        picture = _add_picture(slide, element, box, media, media_by_sha)
        if picture is None:
            return "needs_user", "图片媒体缺失或无法解码"
        try:
            _restore_picture_appearance(picture, element)
        except Exception as exc:
            slide.shapes._spTree.remove(picture._element)
            return "needs_user", f"图片外观恢复失败：{exc}"
        return "preserved", ""
    if element.kind == "group":
        return "needs_user", "group 容器待按子元素结果判定"
    return "needs_user", f"未支持的 kind={element.kind}"


def _copy_slide_background(source_slide, target_slide) -> bool:
    """Copy source slide-level p:bg (including grad/blip/pattern fill art)."""
    try:
        source_csld = source_slide._element.find(qn("p:cSld"))
        if source_csld is None:
            return False
        source_bg = source_csld.find(qn("p:bg"))
        if source_bg is None:
            return False
        new_bg = deepcopy(source_bg)
        for blip in list(new_bg.iter(qn("a:blip"))):
            old_rid = blip.get(qn("r:embed"))
            if old_rid is None:
                if blip.get(qn("r:link")) is not None:
                    return False
                continue
            rel = source_slide.part.rels[old_rid]
            if rel.is_external:
                return False
            image_blob = rel.target_part.blob
            _image_part, new_rid = target_slide.part.get_or_add_image_part(
                io.BytesIO(image_blob)
            )
            blip.set(qn("r:embed"), new_rid)
        target_csld = target_slide._element.find(qn("p:cSld"))
        if target_csld is None:
            return False
        existing = target_csld.find(qn("p:bg"))
        if existing is not None:
            target_csld.remove(existing)
        target_csld.insert(0, new_bg)
        return True
    except Exception:
        return False


def _render_redesign_page(
    prs, target_w: float, target_h: float, layout_info, profile, page_model
):
    from pptforge.engine.renderer import Renderer

    theme = theme_from_profile(profile, target_w, target_h)
    renderer = Renderer(theme)
    layout_obj = get_layout(prs, layout_info)
    slide = renderer.append_page(prs, layout_obj, page_model)
    _remove_placeholders(slide)
    return slide


def _render_preserve_fallback_page(
    slide,
    source_slide,
    source_w: float,
    source_h: float,
    target_w: float,
    target_h: float,
    media: dict[str, bytes],
    media_by_sha: dict[str, str],
) -> dict[str, tuple[str, str]]:
    statuses: dict[str, tuple[str, str]] = {}
    for element in source_slide.flat_elements():
        if element.unsupported_reason or element.kind == "other":
            continue
        box = _scaled_box(element, source_w, source_h, target_w, target_h)
        try:
            status, note = _place_element(
                slide,
                element,
                box,
                media,
                media_by_sha,
                rich_text=True,
            )
        except Exception as exc:
            status, note = "needs_user", f"重建失败：{exc}"
        if element.degradation_note:
            note = (
                f"{note}；{element.degradation_note}"
                if note
                else element.degradation_note
            )
            if status == "preserved":
                status = "degraded"
        statuses[element.id] = (status, note)
    return statuses


def _render_optimized_native(
    slide,
    placement,
    media: dict[str, bytes],
    media_by_sha: dict[str, str],
    theme: Theme,
) -> tuple[str, str]:
    element = placement.shape
    if element is None:
        return "needs_user", "原生对象缺失"
    if element.kind == "table":
        if (
            not element.table_rows
            or max((len(row) for row in element.table_rows), default=0) == 0
        ):
            return "needs_user", "表格无数据"
        try:
            _add_table(slide, element, placement.box, optimize=True, theme=theme)
        except Exception as exc:
            return "needs_user", f"表格重建失败：{exc}"
        return (
            "preserved",
            "原生表格保留（列宽/行高比例、合并单元格、样式引用与单元格数据）；"
            "字体统一 Microsoft YaHei 与投影级字号",
        )
    if element.kind == "chart":
        if not element.chart_series:
            return "needs_user", "图表缺少系列数据"
        if not element.chart_categories:
            return "needs_user", "图表缺少分类数据"
        chart_kind = _xl_chart_type(element.chart_type)
        if chart_kind is None:
            return "needs_user", f"不支持的图表类型：{element.chart_type!r}"
        expected = len(element.chart_categories)
        if any(len(series.values) != expected for series in element.chart_series):
            return "needs_user", "图表系列数值数量与分类数量不一致"
        try:
            _add_chart(
                slide,
                element,
                placement.box,
                chart_kind,
                optimize=True,
                theme=theme,
            )
        except Exception as exc:
            return "needs_user", f"图表重建失败：{exc}"
        return (
            "preserved",
            "原生图表保留（类型/系列/分类/数据/标题）；"
            "字体统一 Microsoft YaHei 与投影级字号",
        )
    if element.kind == "picture":
        try:
            status, note = _place_element(
                slide,
                element,
                placement.box,
                media,
                media_by_sha,
                rich_text=True,
            )
        except Exception as exc:
            return "needs_user", f"图片重建失败：{exc}"
        if status == "preserved":
            extra = "原生图片保留（媒体字节/裁切/旋转/alt/名称）"
            note = f"{note}；{extra}" if note else extra
        return status, note
    return "needs_user", f"未支持的原生对象：{element.kind}"


def _render_layout_optimized_page(
    slide,
    placements,
    *,
    media: dict[str, bytes] | None = None,
    media_by_sha: dict[str, str] | None = None,
    theme: Theme | None = None,
) -> dict[str, tuple[str, str]]:
    """Place optimized card/multi-column elements preserving original z-order."""
    statuses: dict[str, tuple[str, str]] = {}
    resolved_media = media if media is not None else {}
    resolved_media_sha = media_by_sha if media_by_sha is not None else {}
    resolved_theme = theme if theme is not None else Theme()
    for placement in placements:
        status = "preserved"
        notes: list[str] = []
        if placement.kind in ("table", "chart", "picture"):
            place_status, place_note = _render_optimized_native(
                slide,
                placement,
                resolved_media,
                resolved_media_sha,
                resolved_theme,
            )
            if place_note:
                notes.append(place_note)
            statuses[placement.source_id] = (place_status, "；".join(notes))
            continue
        if placement.shape is not None:
            try:
                place_status, place_note = _add_autoshape(
                    slide,
                    placement.shape,
                    placement.box,
                    include_text=not placement.detach_text,
                    rich_text=True,
                )
            except Exception as exc:
                place_status, place_note = (
                    "needs_user",
                    f"重建失败：{exc}",
                )
            if place_status != "preserved":
                status = place_status
            if place_status == "needs_user" and placement.shape.paragraphs:
                try:
                    text_fallback = deepcopy(placement.shape)
                    text_fallback.name = (
                        f"{placement.shape.name} 文本"
                        if placement.shape.name
                        else "形状文本"
                    )
                    _add_text(
                        slide, text_fallback, placement.box, rich_text=True
                    )
                    place_note = (
                        f"{place_note}；形状未重建，文本已以文本框保留"
                        if place_note
                        else "形状未重建，文本已以文本框保留"
                    )
                except Exception as exc:
                    place_note = f"{place_note}；文本兜底失败：{exc}"
            if place_note:
                notes.append(place_note)
        if placement.text is not None:
            text_box = (
                placement.text_box
                if placement.detach_text and placement.text_box is not None
                else placement.box
            )
            try:
                _add_text(slide, placement.text, text_box, rich_text=True)
            except Exception as exc:
                status = "needs_user"
                notes.append(f"文本重建失败：{exc}")
        statuses[placement.source_id] = (status, "；".join(notes))
    return statuses


def _inherit_table_styles(source_path: Path, output_path: Path) -> None:
    with zipfile.ZipFile(source_path) as source_zip:
        if "ppt/tableStyles.xml" not in source_zip.namelist():
            return
        table_styles = source_zip.read("ppt/tableStyles.xml")
    with zipfile.ZipFile(output_path) as in_zip:
        infos = in_zip.infolist()
        payloads = {info.filename: in_zip.read(info.filename) for info in infos}
    changed = False
    if "ppt/tableStyles.xml" in payloads:
        if payloads["ppt/tableStyles.xml"] != table_styles:
            payloads["ppt/tableStyles.xml"] = table_styles
            changed = True
    else:
        changed = True
        if "[Content_Types].xml" in payloads:
            content_types = payloads["[Content_Types].xml"].decode("utf-8")
            if "/ppt/tableStyles.xml" not in content_types:
                override = (
                    '<Override PartName="/ppt/tableStyles.xml" '
                    'ContentType="application/vnd.openxmlformats-officedocument.'
                    'presentationml.tableStyles+xml"/>'
                )
                content_types = content_types.replace(
                    "</Types>", override + "</Types>"
                )
                payloads["[Content_Types].xml"] = content_types.encode("utf-8")
        rels_name = "ppt/_rels/presentation.xml.rels"
        if rels_name in payloads:
            rels = payloads[rels_name].decode("utf-8")
            if "relationships/tableStyles" not in rels:
                ids = [int(match) for match in re.findall(r'Id="rId(\d+)"', rels)]
                new_id = f"rId{max(ids, default=0) + 1}"
                relation = (
                    f'<Relationship Id="{new_id}" '
                    'Type="http://schemas.openxmlformats.org/officeDocument/2006/'
                    'relationships/tableStyles" Target="tableStyles.xml"/>'
                )
                rels = rels.replace("</Relationships>", relation + "</Relationships>")
                payloads[rels_name] = rels.encode("utf-8")
    if not changed:
        return
    fd, tmp_name = tempfile.mkstemp(
        prefix=f".{output_path.name}.", suffix=".tmp", dir=str(output_path.parent)
    )
    os.close(fd)
    try:
        with zipfile.ZipFile(tmp_name, "w", zipfile.ZIP_DEFLATED) as out_zip:
            for info in infos:
                out_zip.writestr(info, payloads[info.filename])
            if "ppt/tableStyles.xml" not in payloads:
                out_zip.writestr("ppt/tableStyles.xml", table_styles)
        try:
            os.chmod(tmp_name, stat.S_IMODE(output_path.stat().st_mode))
        except OSError:
            pass
        os.replace(tmp_name, output_path)
    finally:
        if os.path.exists(tmp_name):
            try:
                os.remove(tmp_name)
            except OSError:
                pass


def _same_file(first: Path, second: Path) -> bool:
    if first.resolve() == second.resolve():
        return True
    try:
        return first.samefile(second)
    except OSError:
        return False


def _run_style(run: TextRun) -> tuple[object, ...]:
    return (run.bold, run.italic, run.font_name, run.size_pt, run.color_hex)


def _fragment_paragraphs(
    element: SourceElement, item: PlanElement
) -> list[TextParagraph]:
    if element.kind != "text":
        raise ValueError(f"文本片段引用了非文本元素：{item.source_id}")
    if not item.fragment_parts:
        raise ValueError(f"文本片段缺少内容：{item.source_id}")
    coalesced: list[tuple[int, str]] = []
    for part in item.fragment_parts:
        idx = part.get("paragraph")
        text = part.get("text")
        if not isinstance(idx, int) or not isinstance(text, str):
            raise ValueError(f"文本片段格式非法：{item.source_id}")
        if idx < 0 or idx >= len(element.paragraphs):
            raise ValueError(f"文本片段段落越界：{item.source_id}")
        if coalesced and coalesced[-1][0] == idx:
            coalesced[-1] = (idx, coalesced[-1][1] + text)
        else:
            coalesced.append((idx, text))
    paragraphs: list[TextParagraph] = []
    for idx, text in coalesced:
        original = element.paragraphs[idx]
        if text == original.text:
            paragraphs.append(deepcopy(original))
            continue
        if original.runs and len({_run_style(run) for run in original.runs}) > 1:
            raise ValueError(
                f"文本片段拆分含多种 run 格式，无法无损重建：{item.source_id}"
            )
        replacement = (
            replace(original.runs[0], text=text)
            if original.runs
            else TextRun(text=text)
        )
        paragraphs.append(replace(original, text=text, runs=[replacement]))
    return paragraphs


def _fragment_element(element: SourceElement, item: PlanElement) -> SourceElement:
    fragment = deepcopy(element)
    fragment.paragraphs = _fragment_paragraphs(element, item)
    return fragment


def _validate_fragment_plan(
    plan: RefinePlan, element_by_id: dict[str, SourceElement]
) -> None:
    placement_keys: set[tuple[str, int | None]] = set()
    groups: dict[str, list[PlanElement]] = {}
    whole_ids: set[str] = set()
    for page in plan.pages:
        for item in page.elements:
            key = (item.source_id, item.fragment_index)
            if key in placement_keys:
                suffix = (
                    f"#fragment[{item.fragment_index}]"
                    if item.fragment_index is not None
                    else ""
                )
                raise ValueError(f"计划含重复元素放置：{item.source_id}{suffix}")
            placement_keys.add(key)
            if item.fragment_index is None:
                if item.fragment_parts is not None:
                    raise ValueError(f"计划元素缺少 fragment_index：{item.source_id}")
                whole_ids.add(item.source_id)
                continue
            if item.fragment_count is None or item.fragment_count < 2:
                raise ValueError(f"文本片段 fragment_count 非法：{item.source_id}")
            if item.target_page is None:
                raise ValueError(f"文本片段缺少目标页：{item.source_id}")
            groups.setdefault(item.source_id, []).append(item)
    for source_id, items in groups.items():
        if source_id in whole_ids:
            raise ValueError(f"计划同时包含完整元素与文本片段：{source_id}")
        element = element_by_id.get(source_id)
        if element is None:
            raise ValueError(f"计划引用了不存在的源元素：{source_id}")
        if element.kind != "text":
            raise ValueError(f"文本片段引用了非文本元素：{source_id}")
        expected_count = items[0].fragment_count
        if any(item.fragment_count != expected_count for item in items):
            raise ValueError(f"文本片段 fragment_count 不一致：{source_id}")
        ordered = sorted(items, key=lambda item: item.fragment_index or 0)
        if [item.fragment_index for item in ordered] != list(range(expected_count or 0)):
            raise ValueError(f"文本片段序号不连续：{source_id}")
        target_pages = [item.target_page for item in ordered]
        if any(page is None for page in target_pages):
            raise ValueError(f"文本片段缺少目标页：{source_id}")
        sorted_pages = sorted(int(page) for page in target_pages if page is not None)
        if sorted_pages != list(range(sorted_pages[0], sorted_pages[0] + len(ordered))):
            raise ValueError(f"文本片段目标页不连续或重复：{source_id}")
        pieces_by_paragraph: dict[int, list[str]] = {}
        seen_paragraphs: set[int] = set()
        for item in ordered:
            for part in item.fragment_parts or []:
                idx = part.get("paragraph")
                text = part.get("text")
                if not isinstance(idx, int) or not isinstance(text, str):
                    raise ValueError(f"文本片段格式非法：{source_id}")
                if idx < 0 or idx >= len(element.paragraphs):
                    raise ValueError(f"文本片段段落越界：{source_id}")
                paragraph = element.paragraphs[idx]
                if (
                    text != paragraph.text
                    and paragraph.runs
                    and len({_run_style(run) for run in paragraph.runs}) > 1
                ):
                    raise ValueError(
                        f"文本片段拆分含多种 run 格式，无法无损重建：{source_id}"
                    )
                seen_paragraphs.add(idx)
                pieces_by_paragraph.setdefault(idx, []).append(text)
        for idx, paragraph in enumerate(element.paragraphs):
            if idx not in seen_paragraphs:
                raise ValueError(f"文本片段缺少段落：{source_id}/paragraph[{idx}]")
            if "".join(pieces_by_paragraph[idx]) != paragraph.text:
                raise ValueError(f"文本片段与源文本不一致：{source_id}/paragraph[{idx}]")


def _source_element_maps(
    ir: ContentIR,
) -> tuple[dict[str, SourceElement], dict[str, int]]:
    elements: dict[str, SourceElement] = {}
    pages: dict[str, int] = {}
    for slide in ir.slides:
        for element in slide.flat_elements():
            elements[element.id] = element
            pages[element.id] = slide.index
    return elements, pages


def transform_deck(
    source: str | Path,
    output: str | Path,
    *,
    template: str | Path | None = None,
    plan: RefinePlan | None = None,
    content_mode: str = "verbatim",
    normalize_report: NormalizeReport | None = None,
    required_protected_terms: Sequence[str] = (),
    split_text: bool = False,
    strategy: str = "preserve",
    verify_quality: bool = False,
    preserve_theme_shapes: bool = False,
) -> TransformReport:
    """按计划把源稿重建为新的原生可编辑 PPTX；源文件只读。"""
    if strategy not in OPTIMIZE_STRATEGIES:
        raise ValueError(
            f"不支持的优化策略：{strategy!r}（可选 {', '.join(OPTIMIZE_STRATEGIES)}）"
        )
    if strategy == "optimize" and content_mode != "verbatim":
        raise ValueError("optimize 策略目前仅支持 verbatim 内容模式")
    if content_mode == "normalize":
        if normalize_report is None:
            raise ValueError(
                "transform v1 仅支持 verbatim 模式（normalize 需显式传入已确认的"
                " normalize 报告）"
            )
    elif content_mode == "verbatim":
        if normalize_report is not None:
            raise ValueError("verbatim 模式不接受 normalize 报告")
        if required_protected_terms:
            raise ValueError("仅 normalize 模式接受受保护术语校验")
    else:
        raise ValueError(
            "transform v1 仅支持 verbatim 模式（rewrite 由后续卡片实现）"
        )
    source_path = Path(source)
    if not source_path.is_file():
        raise FileNotFoundError(f"源 PPTX 不存在：{source_path}")
    out_path = Path(output)
    if _same_file(out_path, source_path):
        raise ValueError("输出路径不能与源文件相同（源文件只读）")
    if template is not None and _same_file(out_path, Path(template)):
        raise ValueError("输出路径不能与模板文件相同（模板文件只读）")
    source_sha = hashlib.sha256(source_path.read_bytes()).hexdigest()
    ir = extract_deck(source_path, preserve_theme_shapes=preserve_theme_shapes)
    if ir.source_sha256 != source_sha:
        raise ValueError("源文件在计划后发生变化，请重新生成计划")
    if normalize_report is not None:
        ir = apply_normalize_report(
            ir,
            normalize_report,
            required_protected_terms=required_protected_terms,
        )

    profile = load_template_profile(source_path, template)
    page_limit: int | None = None
    if plan is not None:
        if plan.schema_version != PLAN_SCHEMA_VERSION:
            raise ValueError(f"不支持的 plan schema_version：{plan.schema_version}")
        if plan.content_mode != content_mode:
            raise ValueError(
                f"plan.content_mode={plan.content_mode!r} 与 transform 模式 {content_mode!r} 不一致"
            )
        if plan.strategy != strategy:
            raise ValueError(
                f"plan.strategy={plan.strategy!r} 与 transform 策略 {strategy!r} 不一致"
            )
        if plan.preserve_theme_shapes != preserve_theme_shapes:
            raise ValueError(
                "plan.preserve_theme_shapes="
                f"{plan.preserve_theme_shapes!r} 与 transform 主题形状保真开关 "
                f"{preserve_theme_shapes!r} 不一致"
            )
        if plan.source_sha256 != source_sha:
            raise ValueError("计划与源文件不一致（sha256 不匹配），请重新生成计划")
        page_limit = plan.page_limit
        if normalize_report is not None:
            plan = None
    if plan is None:
        plan = build_plan(
            ir,
            diagnose_ir(ir, page_limit=page_limit),
            profile,
            content_mode=content_mode,
            strategy=strategy,
            preserve_theme_shapes=preserve_theme_shapes,
            page_limit=page_limit,
            split_text=split_text,
        )
    if strategy != "optimize" and any(
        page.action == "redesign" or page.optimized_page is not None
        for page in plan.pages
    ):
        raise ValueError("redesign/optimized_page 仅允许 strategy=optimize")
    blocking = [item for page in plan.pages for item in page.needs_user]
    if blocking:
        raise ValueError("计划含需人工确认项，不能自动 transform：" + "；".join(blocking))
    if len(plan.pages) != len(ir.slides):
        raise ValueError("计划页数与源页数不一致")

    base = load_template_base(source_path, template)
    prs = base.presentation
    strip_slides(prs)
    slide_width = prs.slide_width
    slide_height = prs.slide_height
    if slide_width is None or slide_height is None:
        raise ValueError("模板基底缺少画布尺寸")
    target_w = float(slide_width) / _EMU_PER_INCH
    target_h = float(slide_height) / _EMU_PER_INCH
    source_w = ir.slide_width_in or _DEFAULT_SOURCE_W
    source_h = ir.slide_height_in or _DEFAULT_SOURCE_H

    media_by_sha = {asset.sha256: asset.part_name for asset in ir.media}
    element_by_id, source_page_by_id = _source_element_maps(ir)
    _validate_fragment_plan(plan, element_by_id)
    needed_media: set[str] = set()
    for picture_element in element_by_id.values():
        if picture_element.kind != "picture":
            continue
        if picture_element.media_part:
            needed_media.add(picture_element.media_part)
        if picture_element.media_sha256:
            part = media_by_sha.get(picture_element.media_sha256)
            if part:
                needed_media.add(part)
    media = _load_media(source_path, needed_media)
    slides_by_index = {slide.index: slide for slide in ir.slides}
    source_bg_slides: list[Any] | None = None

    def _copy_source_background(target_slide, source_page: int) -> None:
        nonlocal source_bg_slides
        if source_bg_slides is None:
            source_bg_slides = list(Presentation(str(source_path)).slides)
        if 1 <= source_page <= len(source_bg_slides):
            _copy_slide_background(
                source_bg_slides[source_page - 1], target_slide
            )

    fallbacks: list[dict[str, str]] = [dict(note) for note in plan.fallbacks]
    mappings_by_key: dict[tuple[str, int | None], ElementMapping] = {}
    notes_migrated = 0
    media_reused = 0
    slides_written = 0

    for page in plan.pages:
        source_slide = slides_by_index.get(page.source_page)
        if source_slide is None:
            raise ValueError(f"计划引用了不存在的源页：P{page.source_page}")
        layout: LayoutInfo | None = None
        if page.layout_name:
            try:
                layout = find_layout(prs, name=page.layout_name)
            except KeyError:
                layout = None
        if layout is None:
            layout = _fallback_layout(prs)
            fallbacks.append(
                {
                    "code": "RD006",
                    "message": (
                        f"P{page.source_page} 版式 {page.layout_name!r} 不可用，"
                        f"回退基础版式 {layout.name!r}"
                    ),
                    "detail": page.layout_reason,
                }
            )
        for target_page in page.target_pages:
            if page.action == "redesign":
                if page.optimized_page is None:
                    raise ValueError(f"P{page.source_page} redesign 缺少优化规格")
                if len(page.target_pages) != 1:
                    raise ValueError(f"P{page.source_page} redesign 只能对应一个目标页")
                profile_w = profile.slide_width_in or ir.slide_width_in
                profile_h = profile.slide_height_in or ir.slide_height_in
                expected_spec, _ = build_optimized_page(
                    source_slide,
                    profile_w,
                    profile_h,
                    preserve_theme_shapes=preserve_theme_shapes,
                    source_width_in=source_w,
                    source_height_in=source_h,
                    theme=theme_from_profile(
                        profile,
                        profile_w if profile_w and profile_w > 0 else _DEFAULT_SOURCE_W,
                        profile_h if profile_h and profile_h > 0 else _DEFAULT_SOURCE_H,
                    ),
                )
                if expected_spec is None or expected_spec != page.optimized_page:
                    raise ValueError(
                        f"P{page.source_page} 优化规格与源内容不一致，请重新生成计划"
                    )
                target_spec, target_reason = build_optimized_page(
                    source_slide,
                    target_w,
                    target_h,
                    preserve_theme_shapes=preserve_theme_shapes,
                    source_width_in=source_w,
                    source_height_in=source_h,
                    theme=theme_from_profile(profile, target_w, target_h),
                )
                if target_spec is None or target_spec != page.optimized_page:
                    raise ValueError(
                        f"P{page.source_page} 优化规格在目标画布 "
                        f"{target_w:.3f}x{target_h:.3f} 下不可用："
                        f"{target_reason or '布局容量不一致'}"
                    )
                placement_statuses: dict[str, tuple[str, str]] = {}
                layout_fallback_error: str | None = None
                slide = None
                layout_theme = theme_from_profile(profile, target_w, target_h)
                if page.optimized_page.get("skeleton") == LAYOUT_OPTIMIZE_SKELETON:
                    if page.optimized_page.get("mode") == NATIVE_OPTIMIZE_MODE:
                        placements, layout_error = build_native_optimized_placements(
                            source_slide,
                            target_w,
                            target_h,
                            source_width_in=source_w,
                            source_height_in=source_h,
                            theme=layout_theme,
                        )
                        mapped_placements = placements
                    else:
                        def _mapper(box: tuple[float, float, float, float]):
                            return _map_box_values(
                                box, source_w, source_h, target_w, target_h
                            )

                        placements, layout_error = build_layout_optimized_placements(
                            source_slide,
                            allow_native=preserve_theme_shapes,
                        )
                        if layout_error:
                            mapped_placements = []
                        else:
                            mapped_placements = map_layout_placements(
                                placements, _mapper
                            )
                    if layout_error:
                        layout_fallback_error = layout_error
                    else:
                        fits, fit_error = layout_placements_fit(mapped_placements)
                        if not fits:
                            layout_fallback_error = fit_error
                    slide = add_slide_with_layout(prs, layout)
                    _remove_placeholders(slide)
                    _copy_source_background(slide, page.source_page)
                    if layout_fallback_error is None:
                        placement_statuses = _render_layout_optimized_page(
                            slide,
                            mapped_placements,
                            media=media,
                            media_by_sha=media_by_sha,
                            theme=layout_theme,
                        )
                    else:
                        placement_statuses = _render_preserve_fallback_page(
                            slide,
                            source_slide,
                            source_w,
                            source_h,
                            target_w,
                            target_h,
                            media,
                            media_by_sha,
                        )
                        fallbacks.append(
                            {
                                "code": "OPT-001",
                                "message": (
                                    f"P{page.source_page} 目标画布 "
                                    f"{target_w:.3f}x{target_h:.3f} 布局优化不可用，"
                                    f"回退保留原版式：{layout_fallback_error}"
                                ),
                                "detail": "preserve-layout fallback",
                            }
                        )
                else:
                    page_model = optimized_page_model(
                        page.optimized_page,
                        note=source_slide.notes if source_slide.notes.strip() else None,
                    )
                    slide = _render_redesign_page(
                        prs, target_w, target_h, layout, profile, page_model
                    )
                slides_written += 1
                if source_slide.notes.strip():
                    notes_frame = (
                        slide.notes_slide.notes_text_frame
                        if slide is not None
                        else None
                    )
                    if notes_frame is not None:
                        notes_frame.text = source_slide.notes
                        notes_migrated += 1
                for item in page.elements:
                    element = element_by_id.get(item.source_id)
                    if element is None:
                        raise ValueError(f"计划引用了不存在的源元素：{item.source_id}")
                    if item.action == "unsupported":
                        continue
                    roles = page.optimized_page.get("roles")
                    role = (
                        roles.get(item.source_id) if isinstance(roles, dict) else None
                    )
                    mapping_status = "preserved"
                    placement_note = ""
                    if page.optimized_page.get("skeleton") == LAYOUT_OPTIMIZE_SKELETON:
                        mapping_status, placement_note = placement_statuses.get(
                            item.source_id, ("preserved", "")
                        )
                    if layout_fallback_error is not None:
                        base_reason = item.reason or "保留原版式"
                        suffix = "" if "内容保留" in base_reason else "；内容保留"
                        mapping_note = (
                            "目标画布优化不可用，回退保留原版式："
                            f"{base_reason}{suffix}"
                        )
                    elif role == "empty":
                        mapping_note = "骨架重排：空文本框（无文本）移除，无内容损失"
                    elif item.reason:
                        mapping_note = (
                            item.reason
                            if "内容保留" in item.reason
                            else f"{item.reason}；内容保留"
                        )
                    else:
                        mapping_note = (
                            f"骨架重排→{page.optimized_page['skeleton']}"
                            "（optimize：版式/主题统一；内容保留）"
                        )
                    if element.degradation_note:
                        placement_note = (
                            f"{placement_note}；{element.degradation_note}"
                            if placement_note
                            else element.degradation_note
                        )
                        if mapping_status == "preserved":
                            mapping_status = "degraded"
                    if placement_note:
                        mapping_note = f"{mapping_note}；{placement_note}"
                    mappings_by_key[(item.source_id, item.fragment_index)] = ElementMapping(
                        source_id=item.source_id,
                        kind=element.kind,
                        status=mapping_status,
                        source_page=page.source_page,
                        target_page=target_page,
                        note=mapping_note,
                        fragment_index=item.fragment_index,
                    )
                    if mapping_status == "preserved" and element.kind == "picture":
                        media_reused += 1
                continue
            assigned = [
                item
                for item in page.elements
                if item.target_page == target_page and item.action != "unsupported"
            ]
            slide = add_slide_with_layout(prs, layout)
            _remove_placeholders(slide)
            _copy_source_background(slide, page.source_page)
            slides_written += 1
            for item in assigned:
                element = element_by_id.get(item.source_id)
                if element is None:
                    raise ValueError(f"计划引用了不存在的源元素：{item.source_id}")
                box = _scaled_box(element, source_w, source_h, target_w, target_h)
                if item.fragment_index is not None:
                    place_element = _fragment_element(element, item)
                else:
                    place_element = element
                try:
                    if preserve_theme_shapes:
                        status, note = _place_element(
                            slide,
                            place_element,
                            box,
                            media,
                            media_by_sha,
                            rich_text=True,
                        )
                    else:
                        status, note = _place_element(
                            slide, place_element, box, media, media_by_sha
                        )
                except Exception as exc:
                    status, note = "needs_user", f"重建失败：{exc}"
                if element.degradation_note:
                    note = (
                        f"{note}；{element.degradation_note}"
                        if note
                        else element.degradation_note
                    )
                    if status == "preserved":
                        status = "degraded"
                if item.fragment_index is not None and status == "preserved":
                    prefix = (
                        f"文本拆页片段 {item.fragment_index + 1}/{item.fragment_count}"
                    )
                    note = f"{prefix}；{note}" if note else prefix
                mappings_by_key[(item.source_id, item.fragment_index)] = ElementMapping(
                    source_id=item.source_id,
                    kind=element.kind,
                    status=status,
                    source_page=page.source_page,
                    target_page=target_page,
                    note=note,
                    fragment_index=item.fragment_index,
                )
                if status == "preserved" and element.kind == "picture":
                    media_reused += 1
            if target_page == page.target_pages[0] and source_slide.notes.strip():
                notes_frame = slide.notes_slide.notes_text_frame
                if notes_frame is not None:
                    notes_frame.text = source_slide.notes
                    notes_migrated += 1
        for item in page.elements:
            key = (item.source_id, item.fragment_index)
            if key in mappings_by_key:
                continue
            element = element_by_id.get(item.source_id)
            if element is None:
                raise ValueError(f"计划引用了不存在的源元素：{item.source_id}")
            if item.action == "unsupported":
                mappings_by_key[key] = ElementMapping(
                    source_id=item.source_id,
                    kind=element.kind,
                    status="unsupported",
                    source_page=page.source_page,
                    target_page=None,
                    note=item.reason,
                    fragment_index=item.fragment_index,
                )
            else:
                mappings_by_key[key] = ElementMapping(
                    source_id=item.source_id,
                    kind=element.kind,
                    status="needs_user",
                    source_page=page.source_page,
                    target_page=None,
                    note="未放置",
                    fragment_index=item.fragment_index,
                )

    group_items: dict[str, tuple[PlanPage, PlanElement]] = {}
    for page in plan.pages:
        for item in page.elements:
            if item.fragment_index is not None:
                continue
            element = element_by_id.get(item.source_id)
            if element is not None and element.kind == "group":
                group_items[item.source_id] = (page, item)
    for group_id in sorted(
        group_items, key=lambda value: (value.count("."), len(value)), reverse=True
    ):
        page, item = group_items[group_id]
        child_ids = [
            source_id
            for source_id, fragment_index in mappings_by_key
            if fragment_index is None and source_id.startswith(group_id + ".")
        ]
        statuses = [mappings_by_key[(child_id, None)].status for child_id in child_ids]
        if statuses and all(status == "preserved" for status in statuses):
            status = "preserved"
            note = "group 容器展开；子元素全部保留"
        elif statuses and all(status == "unsupported" for status in statuses):
            status = "unsupported"
            note = "group 容器展开；子元素均不支持"
        elif statuses:
            status = "needs_user"
            note = f"group 子元素部分未保留：{statuses}"
        else:
            status = "needs_user"
            note = "group 容器无可追踪子元素，未重建"
        mappings_by_key[(group_id, None)] = ElementMapping(
            source_id=group_id,
            kind="group",
            status=status,
            source_page=source_page_by_id.get(group_id, page.source_page),
            target_page=item.target_page,
            note=note,
        )

    ordered_keys = [
        (item.source_id, item.fragment_index)
        for page in plan.pages
        for item in page.elements
    ]
    mappings = [mappings_by_key[key] for key in ordered_keys]
    coverage = {
        "total": len(mappings),
        "preserved": 0,
        "unsupported": 0,
        "needs_user": 0,
    }
    degraded_count = 0
    for mapping in mappings:
        if mapping.status == "degraded":
            degraded_count += 1
            continue
        coverage[mapping.status] = coverage.get(mapping.status, 0) + 1
    if degraded_count:
        coverage["degraded"] = degraded_count
    unsupported = [m.source_id for m in mappings if m.status == "unsupported"]
    roles_by_target_page: dict[int, str] = {}
    for page in plan.pages:
        for target_page in page.target_pages:
            roles_by_target_page[target_page] = page.role_hint
    quality_roles = [
        roles_by_target_page.get(index, "content")
        for index in range(1, slides_written + 1)
    ]
    quality: dict[str, Any] | None = None
    if strategy == "optimize":
        fix_chart_axis_ids(prs)
    if verify_quality:
        out_path.parent.mkdir(parents=True, exist_ok=True)
        staging_dir = Path(
            tempfile.mkdtemp(prefix=".refine-quality-", dir=str(out_path.parent))
        )
        staged_path = staging_dir / "optimized.pptx"
        try:
            saved = save_presentation(prs, staged_path)
            _inherit_table_styles(source_path, Path(saved))
            quality = verify_delivery_quality(Path(saved), roles=quality_roles)
            if not quality["ok"]:
                reasons = "；".join(str(item) for item in quality.get("blocking", []))
                raise ValueError(
                    f"交付质量门未通过：{reasons or '质量门返回失败'}"
                )
            try:
                mode = (
                    stat.S_IMODE(out_path.stat().st_mode)
                    if out_path.exists()
                    else 0o644
                )
                os.chmod(staged_path, mode)
            except OSError:
                pass
            os.replace(staged_path, out_path)
            saved = out_path
        finally:
            shutil.rmtree(staging_dir, ignore_errors=True)
    else:
        saved = save_presentation(prs, out_path)
        _inherit_table_styles(source_path, Path(saved))
    return TransformReport(
        source_path=str(source_path.resolve()),
        source_sha256=source_sha,
        output_path=str(saved.resolve()),
        template_origin=base.origin,
        template_path=str(base.path) if base.origin == "template" else None,
        content_mode=content_mode,
        slides_written=slides_written,
        mappings=mappings,
        coverage=coverage,
        unsupported=unsupported,
        fallbacks=fallbacks,
        notes_migrated=notes_migrated,
        media_reused=media_reused,
        quality=quality,
    )


def _atomic_write_text(path: Path, content: str) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    fd, tmp_name = tempfile.mkstemp(
        prefix=f".{path.name}.", suffix=".tmp", dir=str(path.parent)
    )
    try:
        with os.fdopen(fd, "w", encoding="utf-8") as handle:
            handle.write(content)
            handle.flush()
            os.fsync(handle.fileno())
        if path.exists():
            os.chmod(tmp_name, stat.S_IMODE(path.stat().st_mode))
        else:
            os.chmod(tmp_name, 0o644)
        os.replace(tmp_name, path)
    except BaseException:
        try:
            os.unlink(tmp_name)
        except OSError:
            pass
        raise


def write_transform_report(report: TransformReport, path: str | Path) -> Path:
    """原子写入 transform 覆盖报告 JSON；拒绝覆盖源/模板/输出 PPTX 或非 .json 路径。"""
    target = Path(path)
    protected = [
        value
        for value in (report.source_path, report.output_path, report.template_path)
        if value
    ]
    for value in protected:
        if _same_file(target, Path(value)):
            raise ValueError("transform 报告路径不能与源/模板/输出文件相同")
    if target.suffix.lower() != ".json":
        raise ValueError("transform 报告路径必须以 .json 结尾")
    _atomic_write_text(target, report.to_json() + "\n")
    return target
