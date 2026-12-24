"""Content IR for Refine v1: auditable, JSON-serializable extraction model."""

from __future__ import annotations

import json
import math
import re
from dataclasses import asdict, dataclass, field
from typing import Any

_HEX_COLOR_RE = re.compile(r"^[0-9A-Fa-f]{6}$")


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


@dataclass
class ChartSeriesData:
    label: str
    values: list[float] = field(default_factory=list)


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
    chart_type: str | None = None
    chart_title: str | None = None
    chart_categories: list[str] = field(default_factory=list)
    chart_series: list[ChartSeriesData] = field(default_factory=list)
    media_part: str | None = None
    media_sha256: str | None = None
    alt_text: str | None = None
    auto_shape_type: str | None = None
    fill_color: str | None = None
    line_color: str | None = None
    line_width_pt: float | None = None
    rotation_deg: float = 0.0
    adjustments: list[float] = field(default_factory=list)
    children: list[SourceElement] = field(default_factory=list)
    unsupported_reason: str | None = None
    degradation_note: str | None = None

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
                if element.kind == "table":
                    if not element.table_rows:
                        problems.append(f"element {element.id} table 无数据")
                    widths = {len(row) for row in element.table_rows}
                    if len(widths) > 1:
                        problems.append(f"element {element.id} table 行宽不一致")
                if element.kind == "chart":
                    for series in element.chart_series:
                        if len(series.values) != len(element.chart_categories):
                            problems.append(
                                f"element {element.id} chart 系列 {series.label!r} 数值数"
                                f"与 categories 数不一致"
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
                    for label, value in (
                        ("fill_color", element.fill_color),
                        ("line_color", element.line_color),
                    ):
                        if value is not None and (
                            not isinstance(value, str)
                            or not _HEX_COLOR_RE.fullmatch(value)
                        ):
                            problems.append(
                                f"element {element.id} {label} 非法：{value!r}"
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
