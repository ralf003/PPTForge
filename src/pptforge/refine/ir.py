"""Content IR for Refine v1: auditable, JSON-serializable extraction model."""

from __future__ import annotations

import json
import math
import re
import xml.etree.ElementTree as ET
from dataclasses import asdict, dataclass, field
from typing import Any

_HEX_COLOR_RE = re.compile(r"^[0-9A-Fa-f]{6}$")
_P_NS = "http://schemas.openxmlformats.org/presentationml/2006/main"
_A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"
_STYLE_REFS = {"lnRef", "fillRef", "effectRef", "fontRef"}
_COLOR_TAGS = {
    "schemeClr",
    "srgbClr",
    "prstClr",
    "sysClr",
    "hslClr",
    "scrgbClr",
}
_COLOR_TRANSFORM_TAGS = {
    "alpha",
    "alphaMod",
    "alphaOff",
    "blue",
    "blueMod",
    "blueOff",
    "comp",
    "gamma",
    "gray",
    "green",
    "greenMod",
    "greenOff",
    "hue",
    "hueMod",
    "hueOff",
    "inv",
    "invGamma",
    "lum",
    "lumMod",
    "lumOff",
    "red",
    "redMod",
    "redOff",
    "sat",
    "satMod",
    "satOff",
    "shade",
    "tint",
}
_COLOR_ATTRS = {
    "schemeClr": {"val"},
    "srgbClr": {"val"},
    "prstClr": {"val"},
    "sysClr": {"val", "lastClr"},
    "hslClr": {"hue", "sat", "lum"},
    "scrgbClr": {"r", "g", "b"},
}
_TEXT_ANCHORS = {"t", "ctr", "b", "just", "dist"}
_ALIGNMENTS = {"l", "ctr", "r", "just", "dist", "thaiDist", "justLow"}


def _is_number(value: object) -> bool:
    return isinstance(value, (int, float)) and not isinstance(value, bool)


@dataclass
class TextRun:
    text: str
    bold: bool | None = None
    italic: bool | None = None
    font_name: str | None = None
    size_pt: float | None = None
    color_hex: str | None = None


@dataclass
class TextParagraph:
    text: str
    runs: list[TextRun] = field(default_factory=list)
    level: int = 0
    alignment: str | None = None
    line_spacing_pct: float | None = None
    line_spacing_pt: float | None = None
    space_before_pt: float | None = None
    space_after_pt: float | None = None
    space_before_pct: float | None = None
    space_after_pct: float | None = None
    bullet_char: str | None = None
    bullet_font: str | None = None
    bullet_color_hex: str | None = None
    bullet_size_pct: float | None = None
    bullet_none: bool = False
    bullet_auto_num_type: str | None = None
    bullet_auto_num_start: int | None = None
    left_indent_in: float | None = None
    hanging_indent_in: float | None = None


@dataclass
class ChartSeriesData:
    label: str
    values: list[float] = field(default_factory=list)


@dataclass
class TableCellStyle:
    """Per-cell visual attributes extracted for fidelity-preserving rebuilds."""

    fill_hex: str | None = None
    color_hex: str | None = None
    font_name: str | None = None
    font_size_pt: float | None = None
    bold: bool | None = None
    italic: bool | None = None
    alignment: str | None = None


@dataclass
class SourceElement:
    """One source object with a stable source-scoped ID (`p{page}:s{path}`)."""

    id: str
    kind: str  # text|table|chart|picture|group|autoshape|other
    name: str
    left_in: float | None = None
    top_in: float | None = None
    width_in: float | None = None
    height_in: float | None = None
    paragraphs: list[TextParagraph] = field(default_factory=list)
    table_rows: list[list[str]] = field(default_factory=list)
    table_col_widths_in: list[float] = field(default_factory=list)
    table_row_heights_in: list[float] = field(default_factory=list)
    table_merged_cells: list[list[int]] = field(default_factory=list)
    table_style_id: str | None = None
    table_style_flags: dict[str, bool] = field(default_factory=dict)
    chart_type: str | None = None
    chart_title: str | None = None
    chart_categories: list[str] = field(default_factory=list)
    chart_series: list[ChartSeriesData] = field(default_factory=list)
    media_part: str | None = None
    media_sha256: str | None = None
    alt_text: str | None = None
    crop_left: float = 0.0
    crop_right: float = 0.0
    crop_top: float = 0.0
    crop_bottom: float = 0.0
    auto_shape_type: str | None = None
    fill_color: str | None = None
    line_color: str | None = None
    line_width_pt: float | None = None
    rotation_deg: float = 0.0
    adjustments: list[float] = field(default_factory=list)
    children: list[SourceElement] = field(default_factory=list)
    unsupported_reason: str | None = None
    degradation_note: str | None = None
    theme_style_xml: str | None = None
    fill_in_style: bool = False
    line_in_style: bool = False
    effect_none: bool = False
    text_anchor: str | None = None
    text_margin_left_in: float | None = None
    text_margin_right_in: float | None = None
    text_margin_top_in: float | None = None
    text_margin_bottom_in: float | None = None
    table_cell_styles: list[list[TableCellStyle]] = field(default_factory=list)
    chart_font_name: str | None = None
    chart_font_size_pt: float | None = None

    def all_text(self) -> str:
        """Return plain text of this element (including group children)."""
        if self.kind in ("text", "autoshape"):
            return "\n".join(paragraph.text for paragraph in self.paragraphs)
        if self.kind == "table":
            return "\n".join("\t".join(row) for row in self.table_rows)
        if self.kind == "chart":
            parts = []
            if self.chart_title:
                parts.append(self.chart_title)
            parts.extend(self.chart_categories)
            parts.extend(series.label for series in self.chart_series)
            return "\n".join(part for part in parts if part)
        if self.kind == "group":
            return "\n".join(child.all_text() for child in self.children).strip("\n")
        return ""


@dataclass
class SourceSlide:
    index: int  # 1-based
    layout_name: str
    role_hint: str  # cover|section|content|summary
    notes: str = ""
    elements: list[SourceElement] = field(default_factory=list)
    background_hex: str | None = None
    background_state: str = "absent"  # absent|solid|unsupported (sparse safety)

    def flat_elements(self) -> list[SourceElement]:
        result: list[SourceElement] = []
        for element in self.elements:
            result.extend(_flatten_element(element))
        return result


def _flatten_element(element: SourceElement) -> list[SourceElement]:
    result = [element]
    for child in element.children:
        result.extend(_flatten_element(child))
    return result


def _local_name(tag: str) -> str:
    return tag.rsplit("}", 1)[-1]


def _theme_style_problem(xml: str) -> str | None:
    """Validate a cloned ``<p:style>`` XML payload without resolving entities."""
    if "<!DOCTYPE" in xml.upper() or "<!ENTITY" in xml.upper():
        return "theme_style_xml 禁止 DTD/实体"
    try:
        root = ET.fromstring(xml)
    except ET.ParseError as exc:
        return f"theme_style_xml 非法 XML：{exc}"
    if root.tag != f"{{{_P_NS}}}style":
        return "theme_style_xml 根节点必须是 p:style"
    expected_refs = ["lnRef", "fillRef", "effectRef", "fontRef"]
    actual_refs = [_local_name(ref.tag) for ref in root]
    if actual_refs != expected_refs:
        missing_refs = [name for name in expected_refs if name not in actual_refs]
        if missing_refs:
            return (
                "theme_style_xml 缺少必需引用节点："
                + "/".join(missing_refs)
            )
        return "theme_style_xml 引用节点顺序非法：应为 lnRef/fillRef/effectRef/fontRef"
    seen_refs: set[str] = set()
    for ref in root:
        name = _local_name(ref.tag)
        if ref.tag != f"{{{_A_NS}}}{name}" or name not in _STYLE_REFS:
            return f"theme_style_xml 含非法引用节点：{name!r}"
        if name in seen_refs:
            return f"theme_style_xml 引用重复：{name}"
        seen_refs.add(name)
        ref_attrs = set(ref.attrib)
        if ref_attrs != {"idx"}:
            return f"theme_style_xml {name} 属性非法：{sorted(ref_attrs)!r}"
        if not (ref.get("idx") or "").strip():
            return f"theme_style_xml {name} 缺少 idx"
        ref_children = list(ref)
        if len(ref_children) > 1:
            return f"theme_style_xml {name} 只能含一个颜色节点"
        for color in ref_children:
            color_name = _local_name(color.tag)
            if color.tag != f"{{{_A_NS}}}{color_name}" or color_name not in _COLOR_TAGS:
                return f"theme_style_xml {name} 颜色节点非法：{color_name!r}"
            allowed_attrs = _COLOR_ATTRS[color_name]
            if not set(color.attrib) <= allowed_attrs or not color.attrib:
                return (
                    f"theme_style_xml 颜色节点属性非法："
                    f"{color_name!r} {sorted(color.attrib)!r}"
                )
            for transform in color:
                transform_name = _local_name(transform.tag)
                if (
                    transform.tag != f"{{{_A_NS}}}{transform_name}"
                    or transform_name not in _COLOR_TRANSFORM_TAGS
                ):
                    return (
                        f"theme_style_xml 含不支持的颜色变换：{transform_name!r}"
                    )
                if set(transform.attrib) != {"val"} or len(transform):
                    return (
                        f"theme_style_xml 颜色变换结构非法：{transform_name!r}"
                    )
                if not (transform.get("val") or "").strip():
                    return (
                        f"theme_style_xml 颜色变换缺少 val：{transform_name!r}"
                    )
    return None


def _paragraph_problem(paragraph: TextParagraph) -> str | None:
    if paragraph.alignment is not None and paragraph.alignment not in _ALIGNMENTS:
        return f"段落 alignment 非法：{paragraph.alignment!r}"
    if paragraph.line_spacing_pct is not None and (
        not _is_number(paragraph.line_spacing_pct)
        or not math.isfinite(float(paragraph.line_spacing_pct))
        or float(paragraph.line_spacing_pct) <= 0
    ):
        return f"段落 line_spacing_pct 非法：{paragraph.line_spacing_pct!r}"
    if paragraph.line_spacing_pct is not None and paragraph.line_spacing_pt is not None:
        return "段落行距同时设置百分比与固定磅值"
    for label, value in (
        ("space_before_pt", paragraph.space_before_pt),
        ("space_after_pt", paragraph.space_after_pt),
    ):
        if value is not None and (
            not _is_number(value)
            or not math.isfinite(float(value))
            or float(value) < 0
        ):
            return f"段落 {label} 非法：{value!r}"
    if paragraph.line_spacing_pt is not None and (
        not _is_number(paragraph.line_spacing_pt)
        or not math.isfinite(float(paragraph.line_spacing_pt))
        or float(paragraph.line_spacing_pt) <= 0
    ):
        return f"段落 line_spacing_pt 非法：{paragraph.line_spacing_pt!r}"
    if paragraph.space_before_pt is not None and paragraph.space_before_pct is not None:
        return "段落段前间距同时设置磅值与百分比"
    if paragraph.space_after_pt is not None and paragraph.space_after_pct is not None:
        return "段落段后间距同时设置磅值与百分比"
    for label, value in (
        ("space_before_pct", paragraph.space_before_pct),
        ("space_after_pct", paragraph.space_after_pct),
    ):
        if value is not None and (
            not _is_number(value)
            or not math.isfinite(float(value))
            or float(value) < 0
        ):
            return f"段落 {label} 非法：{value!r}"
    for label, value in (
        ("left_indent_in", paragraph.left_indent_in),
        ("hanging_indent_in", paragraph.hanging_indent_in),
    ):
        if value is not None and (
            not _is_number(value) or not math.isfinite(float(value))
        ):
            return f"段落 {label} 非法：{value!r}"
    if paragraph.bullet_size_pct is not None and (
        not _is_number(paragraph.bullet_size_pct)
        or not math.isfinite(float(paragraph.bullet_size_pct))
        or float(paragraph.bullet_size_pct) <= 0
    ):
        return f"段落 bullet_size_pct 非法：{paragraph.bullet_size_pct!r}"
    for label, bullet_value in (
        ("bullet_char", paragraph.bullet_char),
        ("bullet_font", paragraph.bullet_font),
    ):
        if bullet_value is not None and (
            not isinstance(bullet_value, str) or not bullet_value
        ):
            return f"段落 {label} 非法：{bullet_value!r}"
    if paragraph.bullet_color_hex is not None and (
        not isinstance(paragraph.bullet_color_hex, str)
        or not _HEX_COLOR_RE.fullmatch(paragraph.bullet_color_hex)
    ):
        return f"段落 bullet_color_hex 非法：{paragraph.bullet_color_hex!r}"
    if not isinstance(paragraph.bullet_none, bool):
        return f"段落 bullet_none 非法：{paragraph.bullet_none!r}"
    if paragraph.bullet_auto_num_type is not None and (
        not isinstance(paragraph.bullet_auto_num_type, str)
        or not paragraph.bullet_auto_num_type
    ):
        return f"段落 bullet_auto_num_type 非法：{paragraph.bullet_auto_num_type!r}"
    if paragraph.bullet_auto_num_start is not None and (
        not isinstance(paragraph.bullet_auto_num_start, int)
        or isinstance(paragraph.bullet_auto_num_start, bool)
        or paragraph.bullet_auto_num_start < 1
    ):
        return (
            "段落 bullet_auto_num_start 非法："
            f"{paragraph.bullet_auto_num_start!r}"
        )
    if (
        paragraph.bullet_auto_num_start is not None
        and paragraph.bullet_auto_num_type is None
    ):
        return "段落 bullet_auto_num_start 需要 bullet_auto_num_type"
    bullet_modes = sum(
        1
        for enabled in (
            paragraph.bullet_char is not None,
            paragraph.bullet_none,
            paragraph.bullet_auto_num_type is not None,
        )
        if enabled
    )
    if bullet_modes > 1:
        return "段落 bullet 模式冲突（char/none/autoNum 只能选一）"
    return None


@dataclass
class MediaAsset:
    part_name: str
    sha256: str
    size_bytes: int


@dataclass
class ContentIR:
    schema_version: int = 1
    source_path: str = ""
    source_sha256: str = ""
    slide_width_in: float | None = None
    slide_height_in: float | None = None
    slides: list[SourceSlide] = field(default_factory=list)
    media: list[MediaAsset] = field(default_factory=list)

    def all_elements(self) -> list[SourceElement]:
        result: list[SourceElement] = []
        for slide in self.slides:
            result.extend(slide.flat_elements())
        return result

    def validate(self) -> list[str]:
        problems: list[str] = []
        if self.schema_version != 1:
            problems.append(f"不支持的 schema_version：{self.schema_version}")
        if not self.source_path:
            problems.append("source_path 不能为空")
        if not self.source_sha256:
            problems.append("source_sha256 不能为空")
        if not self.slides:
            problems.append("提取结果不含任何幻灯片")
        seen: set[str] = set()
        for slide in self.slides:
            if slide.index < 1:
                problems.append(f"slide index 非法：{slide.index}")
            if slide.role_hint not in ("cover", "section", "content", "summary"):
                problems.append(f"P{slide.index} role_hint 非法：{slide.role_hint!r}")
            if slide.background_hex is not None and (
                not isinstance(slide.background_hex, str)
                or not _HEX_COLOR_RE.fullmatch(slide.background_hex)
            ):
                problems.append(
                    f"P{slide.index} background_hex 非法：{slide.background_hex!r}"
                )
            if slide.background_state not in ("absent", "solid", "unsupported"):
                problems.append(
                    f"P{slide.index} background_state 非法：{slide.background_state!r}"
                )
            for element in slide.flat_elements():
                if not element.id:
                    problems.append(f"P{slide.index} 存在空 element id")
                elif element.id in seen:
                    problems.append(f"element id 重复：{element.id}")
                seen.add(element.id)
                if element.kind not in (
                    "text",
                    "table",
                    "chart",
                    "picture",
                    "group",
                    "autoshape",
                    "other",
                ):
                    problems.append(f"element {element.id} kind 非法：{element.kind!r}")
                for paragraph in element.paragraphs:
                    paragraph_problem = _paragraph_problem(paragraph)
                    if paragraph_problem:
                        problems.append(
                            f"element {element.id} {paragraph_problem}"
                        )
                if element.theme_style_xml is not None:
                    if (
                        not isinstance(element.theme_style_xml, str)
                        or not element.theme_style_xml.strip()
                    ):
                        problems.append(
                            f"element {element.id} theme_style_xml 非法"
                        )
                    else:
                        style_problem = _theme_style_problem(
                            element.theme_style_xml
                        )
                        if style_problem:
                            problems.append(
                                f"element {element.id} {style_problem}"
                            )
                for flag_label in ("fill_in_style", "line_in_style", "effect_none"):
                    if not isinstance(getattr(element, flag_label), bool):
                        problems.append(
                            f"element {element.id} {flag_label} 必须是布尔值"
                        )
                if (
                    element.fill_in_style or element.line_in_style
                ) and not element.theme_style_xml:
                    problems.append(
                        f"element {element.id} fill_in_style/line_in_style "
                        "需要非空 theme_style_xml"
                    )
                if element.text_anchor is not None and (
                    not isinstance(element.text_anchor, str)
                    or element.text_anchor not in _TEXT_ANCHORS
                ):
                    problems.append(
                        f"element {element.id} text_anchor 非法：{element.text_anchor!r}"
                    )
                for margin_label in (
                    "text_margin_left_in",
                    "text_margin_right_in",
                    "text_margin_top_in",
                    "text_margin_bottom_in",
                ):
                    margin_value = getattr(element, margin_label)
                    if margin_value is not None and (
                        not _is_number(margin_value)
                        or not math.isfinite(float(margin_value))
                    ):
                        problems.append(
                            f"element {element.id} {margin_label} 非法：{margin_value!r}"
                        )
                if element.kind == "table":
                    if not element.table_rows:
                        problems.append(f"element {element.id} table 无数据")
                    widths = {len(row) for row in element.table_rows}
                    if len(widths) > 1:
                        problems.append(f"element {element.id} table 行宽不一致")
                    nrows = len(element.table_rows)
                    ncols = max(widths, default=0)
                    col_widths = element.table_col_widths_in
                    if not isinstance(col_widths, list) or any(
                        not _is_number(value)
                        or not math.isfinite(float(value))
                        or float(value) < 0
                        for value in col_widths
                    ):
                        problems.append(
                            f"element {element.id} table_col_widths_in 含非法值"
                        )
                    elif col_widths and len(col_widths) != ncols:
                        problems.append(
                            f"element {element.id} table_col_widths_in 数量与列数不一致"
                        )
                    row_heights = element.table_row_heights_in
                    if not isinstance(row_heights, list) or any(
                        not _is_number(value)
                        or not math.isfinite(float(value))
                        or float(value) < 0
                        for value in row_heights
                    ):
                        problems.append(
                            f"element {element.id} table_row_heights_in 含非法值"
                        )
                    elif row_heights and len(row_heights) != nrows:
                        problems.append(
                            f"element {element.id} table_row_heights_in 数量与行数不一致"
                        )
                    merges = element.table_merged_cells
                    occupied: set[tuple[int, int]] = set()
                    if not isinstance(merges, list):
                        problems.append(f"element {element.id} table_merged_cells 非法")
                    else:
                        for merge in merges:
                            if (
                                not isinstance(merge, list)
                                or len(merge) != 4
                                or any(
                                    not isinstance(part, int) or isinstance(part, bool)
                                    for part in merge
                                )
                            ):
                                problems.append(
                                    f"element {element.id} table_merged_cells 条目非法"
                                )
                                continue
                            row_idx, col_idx, span_rows, span_cols = merge
                            if (
                                row_idx < 0
                                or col_idx < 0
                                or span_rows < 1
                                or span_cols < 1
                                or row_idx + span_rows > nrows
                                or col_idx + span_cols > ncols
                            ):
                                problems.append(
                                    f"element {element.id} table 合并区域越界：{merge}"
                                )
                                continue
                            if span_rows == 1 and span_cols == 1:
                                problems.append(
                                    f"element {element.id} table 合并区域退化：{merge}"
                                )
                                continue
                            region = {
                                (r, c)
                                for r in range(row_idx, row_idx + span_rows)
                                for c in range(col_idx, col_idx + span_cols)
                            }
                            if region & occupied:
                                problems.append(
                                    f"element {element.id} table 合并区域重叠：{merge}"
                                )
                            occupied |= region
                    style_id = element.table_style_id
                    if style_id is not None and (
                        not isinstance(style_id, str) or not style_id.strip()
                    ):
                        problems.append(f"element {element.id} table_style_id 非法")
                    flags = element.table_style_flags
                    allowed_flag_keys = {
                        "firstRow",
                        "bandRow",
                        "firstCol",
                        "lastCol",
                        "bandCol",
                        "lastRow",
                        "rtl",
                    }
                    if not isinstance(flags, dict) or any(
                        key not in allowed_flag_keys or not isinstance(value, bool)
                        for key, value in flags.items()
                    ):
                        problems.append(f"element {element.id} table_style_flags 非法")
                    cell_styles = element.table_cell_styles
                    if not isinstance(cell_styles, list):
                        problems.append(
                            f"element {element.id} table_cell_styles 非法"
                        )
                    elif cell_styles:
                        if len(cell_styles) != nrows or any(
                            not isinstance(row, list) or len(row) != ncols
                            for row in cell_styles
                        ):
                            problems.append(
                                f"element {element.id} table_cell_styles 数量与行列数不一致"
                            )
                        else:
                            for row_styles in cell_styles:
                                for cell_style in row_styles:
                                    if not isinstance(cell_style, TableCellStyle):
                                        problems.append(
                                            f"element {element.id} table_cell_styles 条目非法"
                                        )
                                        continue
                                    for color_label, color_value in (
                                        ("fill_hex", cell_style.fill_hex),
                                        ("color_hex", cell_style.color_hex),
                                    ):
                                        if color_value is not None and (
                                            not isinstance(color_value, str)
                                            or not _HEX_COLOR_RE.fullmatch(color_value)
                                        ):
                                            problems.append(
                                                f"element {element.id} table_cell_styles "
                                                f"{color_label} 非法：{color_value!r}"
                                            )
                                    if cell_style.font_name is not None and (
                                        not isinstance(cell_style.font_name, str)
                                        or not cell_style.font_name.strip()
                                    ):
                                        problems.append(
                                            f"element {element.id} table_cell_styles font_name 非法"
                                        )
                                    if cell_style.font_size_pt is not None and (
                                        not _is_number(cell_style.font_size_pt)
                                        or not math.isfinite(
                                            float(cell_style.font_size_pt)
                                        )
                                        or float(cell_style.font_size_pt) <= 0
                                    ):
                                        problems.append(
                                            f"element {element.id} table_cell_styles "
                                            f"font_size_pt 非法：{cell_style.font_size_pt!r}"
                                        )
                                    for flag_label in ("bold", "italic"):
                                        flag_value = getattr(cell_style, flag_label)
                                        if flag_value is not None and not isinstance(
                                            flag_value, bool
                                        ):
                                            problems.append(
                                                f"element {element.id} table_cell_styles "
                                                f"{flag_label} 必须是布尔值"
                                            )
                                    if (
                                        cell_style.alignment is not None
                                        and cell_style.alignment not in _ALIGNMENTS
                                    ):
                                        problems.append(
                                            f"element {element.id} table_cell_styles "
                                            f"alignment 非法：{cell_style.alignment!r}"
                                        )
                if element.kind == "picture":
                    for label, value in (
                        ("crop_left", element.crop_left),
                        ("crop_right", element.crop_right),
                        ("crop_top", element.crop_top),
                        ("crop_bottom", element.crop_bottom),
                    ):
                        if (
                            not _is_number(value)
                            or not math.isfinite(float(value))
                            or float(value) < -1.0
                            or float(value) > 1.0
                        ):
                            problems.append(
                                f"element {element.id} {label} 非法：{value!r}"
                            )
                    rotation = element.rotation_deg
                    if not _is_number(rotation) or not math.isfinite(float(rotation)):
                        problems.append(
                            f"element {element.id} rotation_deg 非法：{rotation!r}"
                        )
                if element.kind == "chart":
                    for series in element.chart_series:
                        if len(series.values) != len(element.chart_categories):
                            problems.append(
                                f"element {element.id} chart 系列 {series.label!r} 数值数"
                                f"与 categories 数不一致"
                            )
                    if element.chart_font_name is not None and (
                        not isinstance(element.chart_font_name, str)
                        or not element.chart_font_name.strip()
                    ):
                        problems.append(f"element {element.id} chart_font_name 非法")
                    if element.chart_font_size_pt is not None and (
                        not _is_number(element.chart_font_size_pt)
                        or not math.isfinite(float(element.chart_font_size_pt))
                        or float(element.chart_font_size_pt) <= 0
                    ):
                        problems.append(
                            f"element {element.id} chart_font_size_pt 非法"
                        )
                if element.kind == "autoshape":
                    shape_type = element.auto_shape_type
                    if (
                        not isinstance(shape_type, str)
                        or not shape_type.isidentifier()
                        or not shape_type.isupper()
                    ):
                        problems.append(
                            f"element {element.id} autoshape 类型非法：{shape_type!r}"
                        )
                    for color_label, color_value in (
                        ("fill_color", element.fill_color),
                        ("line_color", element.line_color),
                    ):
                        if color_value is not None and (
                            not isinstance(color_value, str)
                            or not _HEX_COLOR_RE.fullmatch(color_value)
                        ):
                            problems.append(
                                f"element {element.id} {color_label} 非法：{color_value!r}"
                            )
                    width = element.line_width_pt
                    if width is not None and (
                        not _is_number(width)
                        or not math.isfinite(float(width))
                        or float(width) <= 0
                    ):
                        problems.append(
                            f"element {element.id} line_width_pt 非法：{width!r}"
                        )
                    rotation = element.rotation_deg
                    if not _is_number(rotation) or not math.isfinite(float(rotation)):
                        problems.append(
                            f"element {element.id} rotation_deg 非法：{rotation!r}"
                        )
                    adjustments = element.adjustments
                    if not isinstance(adjustments, list) or any(
                        not _is_number(value) or not math.isfinite(float(value))
                        for value in adjustments
                    ):
                        problems.append(
                            f"element {element.id} adjustments 含非法/非有限数"
                        )
        return problems

    def to_dict(self) -> dict[str, Any]:
        return asdict(self)

    def to_json(self, indent: int = 2) -> str:
        return json.dumps(self.to_dict(), ensure_ascii=False, indent=indent)
