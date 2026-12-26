"""STYLE-002 通用 HTML 风格模板引擎（确定性、离线、无外部资源）。

输入严格校验的语义大纲 ``DeckOutline``（封面/目录/章节/正文/要点/卡片/数据/
图表/表格/时间线/路线/对比/引语/结论 + notes），由 AESTH-004 stylepacks 的
色板/字阶/栅格/间距/规则与 ``html_templates`` 的字体栈/版式常量驱动，输出
1920×1080 的 standalone HTML deck，供 AESTH-005 html_native 桥接提取/转换：

- 每页是 ``<section class="slide" data-role="..." data-notes="...">``；
  语义 role 另存 ``data-pptf-role``（桥接只接受 cover/section/content/summary）；
- 文本/形状/线条/图片占位使用 ``data-pptf-node`` / ``data-pptf-role`` 标注，
  几何为绝对像素，便于浏览器提取为 DOM snapshot；
- 备注只写 ``data-notes`` 属性（不生成可见 ``.notes`` 容器）；
- 同时提供 ``outline_to_snapshot(...)``：同一套布局直接产出 html_native
  ``dom_snapshot`` JSON，可离线确定性验证 HTML→原生桥接契约。

不写时间戳/随机量，不引用外链/脚本/字体二进制，不写绝对路径。
"""

from __future__ import annotations

import hashlib
import html as _html
import math
import os
import re
import tempfile
import unicodedata
from collections.abc import Mapping, Sequence
from dataclasses import dataclass
from pathlib import Path
from typing import Any, Self

from pptforge.design.errors import DesignValidationError
from pptforge.design.html_templates import (
    HtmlTemplate,
    load_html_template,
)
from pptforge.design.models import DesignModel
from pptforge.design.stylepacks import StylePack, get_stylepack
from pptforge.design.tokens import (
    PALETTE_KEYS,
    TYPE_SCALE_KEYS,
)
from pptforge.design.validation import (
    ensure_float,
    ensure_int,
    ensure_keys,
    ensure_mapping,
    ensure_sequence,
    ensure_str,
)

HTML_TEMPLATE_ENGINE_VERSION = "1.0.0"
HTML_DECK_SCHEMA_VERSION = 1
HTML_DECK_WIDTH_PX = 1920
HTML_DECK_HEIGHT_PX = 1080
DEFAULT_DENSITY = "standard"
CANVAS_WIDTH_PX = HTML_DECK_WIDTH_PX
CANVAS_HEIGHT_PX = HTML_DECK_HEIGHT_PX

SLIDE_ROLES: tuple[str, ...] = (
    "cover",
    "agenda",
    "section",
    "content",
    "key-points",
    "cards",
    "data",
    "chart",
    "table",
    "timeline",
    "roadmap",
    "comparison",
    "quote",
    "summary",
)
ELEMENT_KINDS: tuple[str, ...] = (
    "text",
    "bullets",
    "cards",
    "kv",
    "stat",
    "table",
    "chart",
    "image",
    "timeline",
    "comparison",
    "quote",
    "callout",
)
DENSITIES: tuple[str, ...] = ("compact", "standard", "airy")
SNAPSHOT_PAGE_ROLES: tuple[str, ...] = ("cover", "section", "content", "summary")

_ROLE_LABELS: dict[str, str] = {
    "cover": "COVER STORY",
    "agenda": "CONTENTS",
    "section": "SECTION",
    "content": "FEATURE",
    "key-points": "KEY POINTS",
    "cards": "CARDS",
    "data": "DATA",
    "chart": "CHART",
    "table": "TABLE",
    "timeline": "TIMELINE",
    "roadmap": "ROADMAP",
    "comparison": "COMPARISON",
    "quote": "QUOTE",
    "summary": "CONCLUSION",
}

_SCHEME_RE = re.compile(r"^[A-Za-z][A-Za-z0-9+.-]*:")
_DRIVE_RE = re.compile(r"^[A-Za-z]:")
_HEX6_RE = re.compile(r"^[0-9A-F]{6}$")


# ---------------------------------------------------------------------------
# Outline schema (strict dataclasses)
# ---------------------------------------------------------------------------


def _normalize_relative_path(raw: object, field: str) -> str:
    text = ensure_str(raw, field).strip()
    if (
        text.startswith("/")
        or text.startswith("\\")
        or text.startswith("~")
        or _DRIVE_RE.match(text)
        or _SCHEME_RE.match(text)
        or "\x00" in text
        or "\\" in text
    ):
        raise DesignValidationError(
            "图片路径必须是相对路径（禁止绝对路径/盘符/URL/反斜杠）", field=field
        )
    parts = [part for part in text.split("/") if part not in ("", ".")]
    if not parts or any(part == ".." for part in parts):
        raise DesignValidationError("图片路径不得包含 .. 或为空", field=field)
    return "/".join(parts)


@dataclass
class LabelValue(DesignModel):
    """标签-值对（用于 kv / stat / cards / timeline 条目）。"""

    label: str
    value: str
    note: str = ""

    def validate(self) -> None:
        ensure_str(self.label, "label")
        ensure_str(self.value, "value")
        ensure_str(self.note, "note", allow_empty=True)

    def to_dict(self) -> dict[str, Any]:
        payload: dict[str, Any] = {"label": self.label, "value": self.value}
        if self.note:
            payload["note"] = self.note
        return payload

    @classmethod
    def from_dict(cls, data: Mapping[str, Any]) -> Self:
        mapping = ensure_mapping(data, "label_value")
        ensure_keys(
            mapping,
            "label_value",
            required=("label", "value"),
            allowed=("label", "value", "note"),
        )
        return cls(
            label=ensure_str(mapping["label"], "label_value.label"),
            value=ensure_str(mapping["value"], "label_value.value"),
            note=ensure_str(mapping.get("note", ""), "label_value.note", allow_empty=True),
        )


@dataclass
class ChartSeries(DesignModel):
    """图表系列：名称 + 非负有限数值列表（与 categories 等长）。"""

    name: str
    values: tuple[float, ...]

    def validate(self) -> None:
        ensure_str(self.name, "name")
        raw_values = ensure_sequence(self.values, "values")
        if len(raw_values) == 0:
            raise DesignValidationError("图表 series 数值不得为空", field="values")
        normalized: list[float] = []
        for idx, value in enumerate(raw_values):
            normalized.append(ensure_float(value, f"values[{idx}]", minimum=0.0, maximum=1e12))
        object.__setattr__(self, "values", tuple(normalized))

    def to_dict(self) -> dict[str, Any]:
        return {"name": self.name, "values": list(self.values)}

    @classmethod
    def from_dict(cls, data: Mapping[str, Any]) -> Self:
        mapping = ensure_mapping(data, "chart_series")
        ensure_keys(
            mapping, "chart_series", required=("name", "values"), allowed=("name", "values")
        )
        raw_values = ensure_sequence(mapping["values"], "chart_series.values")
        if len(raw_values) == 0:
            raise DesignValidationError("图表 series 数值不得为空", field="chart_series.values")
        return cls(
            name=ensure_str(mapping["name"], "chart_series.name"),
            values=tuple(
                ensure_float(item, f"chart_series.values[{idx}]", minimum=0.0)
                for idx, item in enumerate(raw_values)
            ),
        )


_ELEMENT_FIELDS: tuple[str, ...] = (
    "kind",
    "title",
    "text",
    "caption",
    "items",
    "pairs",
    "headers",
    "rows",
    "categories",
    "series",
    "image_path",
    "alt",
)


@dataclass
class SlideElement(DesignModel):
    """页面语义元素；按 ``kind`` 严格校验必填/禁用字段。"""

    kind: str
    title: str = ""
    text: str = ""
    caption: str = ""
    items: tuple[str, ...] = ()
    pairs: tuple[LabelValue, ...] = ()
    headers: tuple[str, ...] = ()
    rows: tuple[tuple[str, ...], ...] = ()
    categories: tuple[str, ...] = ()
    series: tuple[ChartSeries, ...] = ()
    image_path: str = ""
    alt: str = ""

    def validate(self) -> None:
        kind = ensure_str(self.kind, "kind")
        if kind not in ELEMENT_KINDS:
            raise DesignValidationError(
                f"未知元素 kind={kind!r}，可选 {ELEMENT_KINDS}", field="kind"
            )
        object.__setattr__(self, "kind", kind)
        ensure_str(self.title, "title", allow_empty=True)
        ensure_str(self.text, "text", allow_empty=True)
        ensure_str(self.caption, "caption", allow_empty=True)
        ensure_str(self.alt, "alt", allow_empty=True)
        raw_items = ensure_sequence(self.items, "items")
        object.__setattr__(
            self,
            "items",
            tuple(ensure_str(item, f"items[{idx}]") for idx, item in enumerate(raw_items)),
        )
        raw_pairs = ensure_sequence(self.pairs, "pairs")
        pairs: list[LabelValue] = []
        for idx, item in enumerate(raw_pairs):
            if isinstance(item, LabelValue):
                pairs.append(item)
            elif isinstance(item, Mapping):
                pairs.append(LabelValue.from_dict(item))
            else:
                raise DesignValidationError("必须是 LabelValue 或对象", field=f"pairs[{idx}]")
        object.__setattr__(self, "pairs", tuple(pairs))
        raw_headers = ensure_sequence(self.headers, "headers")
        object.__setattr__(
            self,
            "headers",
            tuple(ensure_str(item, f"headers[{idx}]") for idx, item in enumerate(raw_headers)),
        )
        raw_rows = ensure_sequence(self.rows, "rows")
        rows: list[tuple[str, ...]] = []
        for i, row in enumerate(raw_rows):
            cells = ensure_sequence(row, f"rows[{i}]")
            normalized_cells = [
                ensure_str(cell, f"rows[{i}][{j}]", allow_empty=True)
                for j, cell in enumerate(cells)
            ]
            if normalized_cells and all(not cell.strip() for cell in normalized_cells):
                raise DesignValidationError("表格行不得全为空", field=f"rows[{i}]")
            rows.append(tuple(normalized_cells))
        object.__setattr__(self, "rows", tuple(rows))
        raw_categories = ensure_sequence(self.categories, "categories")
        object.__setattr__(
            self,
            "categories",
            tuple(
                ensure_str(item, f"categories[{idx}]") for idx, item in enumerate(raw_categories)
            ),
        )
        raw_series = ensure_sequence(self.series, "series")
        series: list[ChartSeries] = []
        for idx, item in enumerate(raw_series):
            if isinstance(item, ChartSeries):
                series.append(item)
            elif isinstance(item, Mapping):
                series.append(ChartSeries.from_dict(item))
            else:
                raise DesignValidationError("必须是 ChartSeries 或对象", field=f"series[{idx}]")
        object.__setattr__(self, "series", tuple(series))
        if self.image_path:
            object.__setattr__(
                self, "image_path", _normalize_relative_path(self.image_path, "image_path")
            )

        allowed_extra: tuple[str, ...]
        if kind == "text":
            self._require("text", self.text)
            allowed_extra = ("text", "title", "caption")
        elif kind == "bullets":
            self._require_items()
            allowed_extra = ("items", "title", "text", "caption")
        elif kind == "cards":
            self._require_pairs()
            allowed_extra = ("pairs", "title", "text", "caption")
        elif kind == "kv":
            self._require_pairs()
            allowed_extra = ("pairs", "title", "caption")
        elif kind == "stat":
            self._require_pairs()
            allowed_extra = ("pairs", "title", "text", "caption")
        elif kind == "table":
            self._require_table(require_two_headers=False)
            allowed_extra = ("headers", "rows", "title", "caption")
        elif kind == "comparison":
            self._require_table(require_two_headers=True)
            allowed_extra = ("headers", "rows", "title", "text", "caption")
        elif kind == "chart":
            if self.categories or self.series:
                if not self.categories or not self.series:
                    raise DesignValidationError(
                        "chart 必须同时提供 categories 与 series（或使用 text 占位）",
                        field="chart",
                    )
                if len(self.categories) != len(self.series[0].values) or any(
                    len(item.values) != len(self.categories) for item in self.series
                ):
                    raise DesignValidationError(
                        "chart 的 categories 与各 series.values 长度必须一致", field="chart"
                    )
            else:
                self._require("text", self.text)
            allowed_extra = ("categories", "series", "title", "text", "caption")
        elif kind == "image":
            self._require("image_path", self.image_path)
            allowed_extra = ("image_path", "alt", "title", "caption")
        elif kind == "timeline":
            self._require_pairs()
            allowed_extra = ("pairs", "title", "text", "caption")
        elif kind == "quote":
            self._require("text", self.text)
            allowed_extra = ("text", "title", "caption")
        elif kind == "callout":
            self._require("text", self.text)
            allowed_extra = ("text", "title", "caption")
        else:  # pragma: no cover
            allowed_extra = ()
        self._reject_extra(allowed_extra)

    def _require(self, field_name: str, value: object) -> None:
        if isinstance(value, str):
            if not value.strip():
                raise DesignValidationError(
                    f"{self.kind} 元素 {field_name} 不能为空或纯空白", field=field_name
                )
            return
        if not value:
            raise DesignValidationError(f"{self.kind} 元素缺少 {field_name}", field=field_name)

    def _require_items(self) -> None:
        if len(self.items) == 0:
            raise DesignValidationError("bullets 元素缺少 items", field="items")

    def _require_pairs(self) -> None:
        if len(self.pairs) == 0:
            raise DesignValidationError(f"{self.kind} 元素缺少 pairs", field="pairs")

    def _require_table(self, *, require_two_headers: bool) -> None:
        if len(self.headers) == 0:
            raise DesignValidationError(f"{self.kind} 元素缺少 headers", field="headers")
        if require_two_headers and len(self.headers) < 2:
            raise DesignValidationError("comparison 至少需要 2 列 headers", field="headers")
        if len(self.rows) == 0:
            raise DesignValidationError(f"{self.kind} 元素缺少 rows", field="rows")
        for i, row in enumerate(self.rows):
            if len(row) != len(self.headers):
                raise DesignValidationError(
                    f"表格第 {i} 行列数 {len(row)} 与 headers 数 {len(self.headers)} 不一致",
                    field=f"rows[{i}]",
                )

    def _reject_extra(self, allowed_extra: tuple[str, ...]) -> None:
        allowed = {"kind", *allowed_extra}
        for name in _ELEMENT_FIELDS:
            if name in allowed:
                continue
            if getattr(self, name):
                raise DesignValidationError(f"{self.kind} 元素不支持字段 {name}", field=name)

    def to_dict(self) -> dict[str, Any]:
        payload: dict[str, Any] = {"kind": self.kind}
        for name in ("title", "text", "caption", "alt", "image_path"):
            value = getattr(self, name)
            if value:
                payload[name] = value
        if self.items:
            payload["items"] = list(self.items)
        if self.pairs:
            payload["pairs"] = [pair.to_dict() for pair in self.pairs]
        if self.headers:
            payload["headers"] = list(self.headers)
        if self.rows:
            payload["rows"] = [list(row) for row in self.rows]
        if self.categories:
            payload["categories"] = list(self.categories)
        if self.series:
            payload["series"] = [item.to_dict() for item in self.series]
        return payload

    @classmethod
    def from_dict(cls, data: Mapping[str, Any]) -> Self:
        mapping = ensure_mapping(data, "element")
        ensure_keys(mapping, "element", required=("kind",), allowed=_ELEMENT_FIELDS)
        return cls(
            kind=mapping["kind"],
            title=mapping.get("title", ""),
            text=mapping.get("text", ""),
            caption=mapping.get("caption", ""),
            items=mapping.get("items", ()),
            pairs=mapping.get("pairs", ()),
            headers=mapping.get("headers", ()),
            rows=mapping.get("rows", ()),
            categories=mapping.get("categories", ()),
            series=mapping.get("series", ()),
            image_path=mapping.get("image_path", ""),
            alt=mapping.get("alt", ""),
        )


_SLIDE_FIELDS: tuple[str, ...] = (
    "role",
    "title",
    "subtitle",
    "action_title",
    "kicker",
    "elements",
    "notes",
)


@dataclass
class SlideSpec(DesignModel):
    """一页语义大纲：role + 标题/副标题/action title/kicker + 元素 + 备注。"""

    role: str
    title: str
    subtitle: str = ""
    action_title: str = ""
    kicker: str = ""
    elements: tuple[SlideElement, ...] = ()
    notes: str = ""

    def validate(self) -> None:
        role = ensure_str(self.role, "role")
        if role not in SLIDE_ROLES:
            raise DesignValidationError(f"未知页面 role={role!r}，可选 {SLIDE_ROLES}", field="role")
        object.__setattr__(self, "role", role)
        ensure_str(self.title, "title")
        for name in ("subtitle", "action_title", "kicker", "notes"):
            ensure_str(getattr(self, name), name, allow_empty=True)
        raw_elements = ensure_sequence(self.elements, "elements")
        elements: list[SlideElement] = []
        for idx, item in enumerate(raw_elements):
            if not isinstance(item, SlideElement):
                raise DesignValidationError(
                    "元素必须是 SlideElement 实例", field=f"elements[{idx}]"
                )
            elements.append(item)
        object.__setattr__(self, "elements", tuple(elements))
        if role not in ("cover", "section") and len(elements) == 0:
            raise DesignValidationError(
                f"{role} 页面内容不得为空（至少一个元素）", field="elements"
            )

    def to_dict(self) -> dict[str, Any]:
        payload: dict[str, Any] = {"role": self.role, "title": self.title}
        for name in ("subtitle", "action_title", "kicker", "notes"):
            value = getattr(self, name)
            if value:
                payload[name] = value
        if self.elements:
            payload["elements"] = [element.to_dict() for element in self.elements]
        return payload

    @classmethod
    def from_dict(cls, data: Mapping[str, Any]) -> Self:
        mapping = ensure_mapping(data, "slide")
        ensure_keys(mapping, "slide", required=("role", "title"), allowed=_SLIDE_FIELDS)
        raw_elements = ensure_sequence(mapping.get("elements", ()), "slide.elements")
        elements: list[SlideElement] = []
        for idx, item in enumerate(raw_elements):
            if isinstance(item, SlideElement):
                elements.append(item)
            elif isinstance(item, Mapping):
                elements.append(SlideElement.from_dict(item))
            else:
                raise DesignValidationError(
                    "必须是 SlideElement 或对象", field=f"slide.elements[{idx}]"
                )
        return cls(
            role=mapping["role"],
            title=mapping["title"],
            subtitle=mapping.get("subtitle", ""),
            action_title=mapping.get("action_title", ""),
            kicker=mapping.get("kicker", ""),
            elements=tuple(elements),
            notes=mapping.get("notes", ""),
        )


_OUTLINE_FIELDS: tuple[str, ...] = ("schema_version", "title", "subtitle", "author", "slides")


@dataclass
class DeckOutline(DesignModel):
    """整套 deck 的严格语义大纲。"""

    title: str
    slides: tuple[SlideSpec, ...]
    subtitle: str = ""
    author: str = ""
    schema_version: int = HTML_DECK_SCHEMA_VERSION

    def validate(self) -> None:
        ensure_int(self.schema_version, "schema_version")
        if self.schema_version != HTML_DECK_SCHEMA_VERSION:
            raise DesignValidationError(
                f"不支持的 outline schema_version={self.schema_version}，"
                f"仅支持 {HTML_DECK_SCHEMA_VERSION}",
                field="schema_version",
            )
        ensure_str(self.title, "title")
        ensure_str(self.subtitle, "subtitle", allow_empty=True)
        ensure_str(self.author, "author", allow_empty=True)
        raw_slides = ensure_sequence(self.slides, "slides")
        if len(raw_slides) == 0:
            raise DesignValidationError("slides 不得为空", field="slides")
        slides: list[SlideSpec] = []
        for idx, item in enumerate(raw_slides):
            if not isinstance(item, SlideSpec):
                raise DesignValidationError(
                    "slides 元素必须是 SlideSpec 实例", field=f"slides[{idx}]"
                )
            slides.append(item)
        object.__setattr__(self, "slides", tuple(slides))

    def to_dict(self) -> dict[str, Any]:
        payload: dict[str, Any] = {
            "schema_version": self.schema_version,
            "title": self.title,
        }
        if self.subtitle:
            payload["subtitle"] = self.subtitle
        if self.author:
            payload["author"] = self.author
        payload["slides"] = [slide.to_dict() for slide in self.slides]
        return payload

    @classmethod
    def from_dict(cls, data: Mapping[str, Any]) -> Self:
        mapping = ensure_mapping(data, "outline")
        ensure_keys(mapping, "outline", required=("title", "slides"), allowed=_OUTLINE_FIELDS)
        raw_slides = ensure_sequence(mapping["slides"], "outline.slides")
        slides: list[SlideSpec] = []
        for idx, item in enumerate(raw_slides):
            if isinstance(item, SlideSpec):
                slides.append(item)
            elif isinstance(item, Mapping):
                slides.append(SlideSpec.from_dict(item))
            else:
                raise DesignValidationError(
                    "必须是 SlideSpec 或对象", field=f"outline.slides[{idx}]"
                )
        return cls(
            schema_version=ensure_int(
                mapping.get("schema_version", HTML_DECK_SCHEMA_VERSION),
                "outline.schema_version",
            ),
            title=mapping["title"],
            subtitle=mapping.get("subtitle", ""),
            author=mapping.get("author", ""),
            slides=tuple(slides),
        )


# ---------------------------------------------------------------------------
# Text measurement / fit helpers (deterministic, no browser dependency)
# ---------------------------------------------------------------------------


def _round2(value: float) -> float:
    return round(float(value), 2)


def _round_int(value: float) -> int:
    return int(round(float(value)))


def _char_em(ch: str) -> float:
    if ch.isspace():
        return 0.32
    if unicodedata.east_asian_width(ch) in ("W", "F"):
        return 1.0
    if ch in "%MW@#&":
        return 0.92
    if ch.isupper() or ch.isdigit():
        return 0.7
    if ch in "ilI.,:;'|!()[]":
        return 0.32
    return 0.56


def _line_width_px(text: str, size_px: float, letter_spacing: float = 0.0) -> float:
    width = sum(_char_em(ch) * size_px for ch in text)
    if len(text) > 1 and letter_spacing:
        width += (len(text) - 1) * letter_spacing
    return width


def _wrapped_line_count(
    text: str, width_px: float, size_px: float, letter_spacing: float = 0.0
) -> int:
    if not text:
        return 1
    limit = max(1.0, width_px * 0.96)
    total_lines = 0
    for paragraph in text.split("\n"):
        if not paragraph:
            total_lines += 1
            continue
        lines = 1
        used = 0.0
        for ch in paragraph:
            ch_width = _char_em(ch) * size_px + letter_spacing
            if used > 0.0 and used + ch_width > limit:
                lines += 1
                used = ch_width
            else:
                used += ch_width
        total_lines += lines
    return max(1, total_lines)


def _fit_size(
    text: str,
    width_px: float,
    height_px: float,
    max_px: int,
    min_px: int,
    line_height: float = 1.3,
    *,
    letter_spacing: float = 0.0,
    single_line: bool = False,
) -> int:
    if max_px <= min_px:
        return max_px
    for size in range(max_px, min_px - 1, -1):
        if single_line:
            widest = max(
                (_line_width_px(line, float(size), letter_spacing) for line in text.split("\n")),
                default=0.0,
            )
            if widest <= width_px * 0.94 and size * line_height <= height_px * 0.98:
                return size
        else:
            lines = _wrapped_line_count(text, width_px, float(size), letter_spacing)
            if lines * size * line_height <= height_px:
                return size
    return min_px


def _est_height(
    text: str,
    width_px: float,
    size_px: int,
    line_height: float,
    letter_spacing: float = 0.0,
) -> float:
    lines = _wrapped_line_count(text, width_px, float(size_px), letter_spacing)
    return lines * size_px * line_height


def _format_number(value: float) -> str:
    if abs(value - round(value)) < 1e-9:
        return str(int(round(value)))
    return f"{value:.2f}".rstrip("0").rstrip(".")


def _rgba(hex_color: str, alpha: float) -> str:
    raw = hex_color.lstrip("#")
    red = int(raw[0:2], 16)
    green = int(raw[2:4], 16)
    blue = int(raw[4:6], 16)
    return f"rgba({red}, {green}, {blue}, {alpha:.3f})"


# ---------------------------------------------------------------------------
# Internal layout model
# ---------------------------------------------------------------------------


@dataclass(frozen=True)
class _Shape:
    x: float
    y: float
    w: float
    h: float
    fill: str | None
    stroke: str | None
    stroke_px: float
    dashed: bool
    radius_px: float
    role: str
    kind_hint: str = ""
    image_path: str = ""


@dataclass(frozen=True)
class _Line:
    x1: float
    y1: float
    x2: float
    y2: float
    color: str
    width_px: float
    dashed: bool
    role: str


@dataclass(frozen=True)
class _Text:
    x: float
    y: float
    w: float
    h: float
    text: str
    font: str
    size_px: int
    color: str
    weight: int
    align: str
    valign: str
    line_height: float
    italic: bool
    letter_spacing: float
    pre: bool
    role: str


@dataclass
class _SlideCanvas:
    semantic_role: str
    bridge_role: str
    notes: str
    shapes: list[_Shape]
    lines: list[_Line]
    texts: list[_Text]

    def __init__(self, semantic_role: str, bridge_role: str, notes: str) -> None:
        self.semantic_role = semantic_role
        self.bridge_role = bridge_role
        self.notes = notes
        self.shapes = []
        self.lines = []
        self.texts = []

    def shape(
        self,
        x: float,
        y: float,
        w: float,
        h: float,
        *,
        fill: str | None = None,
        stroke: str | None = None,
        stroke_px: float = 0.0,
        dashed: bool = False,
        radius_px: float = 0.0,
        role: str = "shape",
        kind_hint: str = "",
        image_path: str = "",
    ) -> None:
        left = max(0.0, min(float(x), float(HTML_DECK_WIDTH_PX)))
        top = max(0.0, min(float(y), float(HTML_DECK_HEIGHT_PX)))
        width = max(0.0, min(float(w), HTML_DECK_WIDTH_PX - left))
        height = max(0.0, min(float(h), HTML_DECK_HEIGHT_PX - top))
        if width <= 0.01 or height <= 0.01:
            return
        self.shapes.append(
            _Shape(
                x=_round2(left),
                y=_round2(top),
                w=_round2(width),
                h=_round2(height),
                fill=fill,
                stroke=stroke,
                stroke_px=_round2(stroke_px),
                dashed=dashed,
                radius_px=_round2(radius_px),
                role=role,
                kind_hint=kind_hint,
                image_path=image_path,
            )
        )

    def line(
        self,
        x1: float,
        y1: float,
        x2: float,
        y2: float,
        color: str,
        width_px: float = 1.0,
        *,
        dashed: bool = False,
        role: str = "rule",
    ) -> None:
        ax = max(0.0, min(float(x1), float(HTML_DECK_WIDTH_PX)))
        ay = max(0.0, min(float(y1), float(HTML_DECK_HEIGHT_PX)))
        bx = max(0.0, min(float(x2), float(HTML_DECK_WIDTH_PX)))
        by = max(0.0, min(float(y2), float(HTML_DECK_HEIGHT_PX)))
        if abs(ax - bx) < 0.01 and abs(ay - by) < 0.01:
            return
        self.lines.append(
            _Line(
                x1=_round2(ax),
                y1=_round2(ay),
                x2=_round2(bx),
                y2=_round2(by),
                color=color,
                width_px=_round2(max(0.5, float(width_px))),
                dashed=dashed,
                role=role,
            )
        )

    def hline(
        self,
        x: float,
        y: float,
        w: float,
        color: str,
        width_px: float = 1.0,
        *,
        dashed: bool = False,
        role: str = "rule",
    ) -> None:
        self.line(
            x,
            y + width_px / 2.0,
            x + w,
            y + width_px / 2.0,
            color,
            width_px,
            dashed=dashed,
            role=role,
        )

    def vline(
        self,
        x: float,
        y: float,
        h: float,
        color: str,
        width_px: float = 1.0,
        *,
        dashed: bool = False,
        role: str = "rule",
    ) -> None:
        self.line(
            x + width_px / 2.0,
            y,
            x + width_px / 2.0,
            y + h,
            color,
            width_px,
            dashed=dashed,
            role=role,
        )

    def text(
        self,
        x: float,
        y: float,
        w: float,
        h: float,
        text: str,
        *,
        font: str = "body",
        size: int,
        color: str = "ink",
        weight: int = 400,
        align: str = "left",
        valign: str = "top",
        line_height: float = 1.3,
        italic: bool = False,
        letter_spacing: float = 0.0,
        pre: bool = False,
        role: str = "body",
    ) -> None:
        if not text.strip():
            return
        left = max(0.0, min(float(x), float(HTML_DECK_WIDTH_PX)))
        top = max(0.0, min(float(y), float(HTML_DECK_HEIGHT_PX)))
        width = max(1.0, min(float(w), HTML_DECK_WIDTH_PX - left))
        height = max(1.0, min(float(h), HTML_DECK_HEIGHT_PX - top))
        self.texts.append(
            _Text(
                x=_round2(left),
                y=_round2(top),
                w=_round2(width),
                h=_round2(height),
                text=text,
                font=font,
                size_px=int(size),
                color=color,
                weight=int(weight),
                align=align,
                valign=valign,
                line_height=_round2(line_height),
                italic=italic,
                letter_spacing=_round2(letter_spacing),
                pre=pre,
                role=role,
            )
        )


@dataclass(frozen=True)
class _Context:
    style_id: str
    stylepack: StylePack
    template: HtmlTemplate
    palette: dict[str, str]
    fonts: dict[str, tuple[str, ...]]
    font_first: dict[str, str]
    type_px: dict[str, int]
    weights: dict[str, int]
    grid_cols: int
    mx: int
    my: int
    gutter: int
    col_w: float
    content_w: int
    content_h: int
    sp: dict[str, int]
    hairline_px: int
    radius_px: dict[str, int]
    layout: dict[str, Any]
    density: str
    cover_density: str
    density_factor: float
    cover_density_factor: float
    px_per_in: float
    px_per_pt: float

    def color(self, token: str) -> str:
        return self.palette[token]

    def col(self, cols: int) -> int:
        return _round_int(cols * self.col_w + (cols - 1) * self.gutter)

    def spx(self, key: str, *, cover: bool = False) -> int:
        factor = self.cover_density_factor if cover else self.density_factor
        return max(1, _round_int(self.sp[key] * factor))

    def layout_gap(self, key: str, *, cover: bool = False) -> int:
        factor = self.cover_density_factor if cover else self.density_factor
        return max(1, _round_int(float(self.layout[key]) * factor))


def _build_context(
    style_id: str,
    template: HtmlTemplate,
    *,
    density: str,
    cover_density: str,
) -> _Context:
    stylepack = get_stylepack(style_id)
    tokens = stylepack.tokens
    px_per_in = HTML_DECK_WIDTH_PX / tokens.canvas_width_in
    px_per_pt = px_per_in / 72.0
    palette: dict[str, str] = {}
    for key, raw_color in tokens.palette.items():
        hex_value = "#" + (raw_color if raw_color.startswith("#") else raw_color)
        if not _HEX6_RE.match(hex_value.lstrip("#").upper()):
            raise DesignValidationError("stylepack palette 颜色非法", field=f"palette.{key}")
        palette[key] = hex_value
    type_px: dict[str, int] = {}
    for key in TYPE_SCALE_KEYS:
        scaled = tokens.type_scale[key] * px_per_pt * template.type_multipliers[key]
        type_px[key] = max(26, int(round(scaled)))
    mx = int(round(tokens.grid["margin_x_in"] * px_per_in))
    my = int(round(tokens.grid["margin_y_in"] * px_per_in))
    gutter = int(round(tokens.grid["gutter_in"] * px_per_in))
    cols = int(tokens.grid["columns"])
    content_w = HTML_DECK_WIDTH_PX - 2 * mx
    content_h = HTML_DECK_HEIGHT_PX - 2 * my
    if cols < 1 or content_w <= 0 or content_h <= 0:
        raise DesignValidationError("stylepack 栅格无法适配 1920×1080", field="grid")
    col_w = (content_w - (cols - 1) * gutter) / cols
    sp = {key: int(round(float(value) * px_per_in)) for key, value in tokens.spacing.items()}
    hairline_px = max(1, int(round(tokens.hairline_pt * 2.0)))
    radius_px = {key: int(round(float(value) * px_per_in)) for key, value in tokens.radius.items()}
    fonts = {role: tuple(template.fonts[role]) for role in ("display", "body", "mono")}
    font_first = {role: stack[0] for role, stack in fonts.items()}
    return _Context(
        style_id=style_id,
        stylepack=stylepack,
        template=template,
        palette=palette,
        fonts=fonts,
        font_first=font_first,
        type_px=type_px,
        weights=dict(template.font_weights),
        grid_cols=cols,
        mx=mx,
        my=my,
        gutter=gutter,
        col_w=col_w,
        content_w=content_w,
        content_h=content_h,
        sp=sp,
        hairline_px=hairline_px,
        radius_px=radius_px,
        layout=dict(template.layout),
        density=density,
        cover_density=cover_density,
        density_factor=template.density[density],
        cover_density_factor=template.density[cover_density],
        px_per_in=px_per_in,
        px_per_pt=px_per_pt,
    )


def _bridge_role(role: str) -> str:
    if role in ("cover", "section", "summary"):
        return role
    return "content"


def _summarize_slide(slide: SlideSpec) -> str:
    if slide.notes.strip():
        return slide.notes.strip()
    parts: list[str] = [f"页面角色：{slide.role}", f"标题：{slide.title}"]
    if slide.action_title.strip():
        parts.append(f"主张：{slide.action_title.strip()}")
    chunks: list[str] = []
    for element in slide.elements:
        if element.kind == "bullets":
            chunks.append("要点：" + "；".join(element.items[:4]))
        elif element.kind in ("cards", "kv", "stat", "timeline"):
            chunks.append("；".join(f"{pair.label}：{pair.value}" for pair in element.pairs[:4]))
        elif element.kind == "text":
            chunks.append(element.text[:120])
        elif element.kind in ("table", "comparison"):
            chunks.append(
                f"表格 {len(element.rows)} 行 × {len(element.headers)} 列："
                + " / ".join(element.headers)
            )
        elif element.kind == "chart":
            if element.categories and element.series:
                chunks.append(
                    f"图表：{len(element.series)} 系列 × {len(element.categories)} 类目（"
                    + "、".join(item.name for item in element.series)
                    + "）"
                )
            else:
                chunks.append(f"图表占位：{element.text[:100]}")
        elif element.kind == "image":
            chunks.append(
                f"图片占位：{element.image_path}" + (f"（{element.alt}）" if element.alt else "")
            )
        elif element.kind == "quote":
            chunks.append(f"引语：{element.text[:100]}")
        elif element.kind == "callout":
            chunks.append(f"结论：{element.text[:120]}")
    if chunks:
        parts.append("｜".join(chunks))
    return "｜".join(parts)[:800]


# ---------------------------------------------------------------------------
# Style renderer base
# ---------------------------------------------------------------------------


class _BaseStyle:
    style_id = ""
    chart_orientation = "vertical"
    chart_axis_color = "ink"

    def __init__(self, ctx: _Context, outline: DeckOutline) -> None:
        self.ctx = ctx
        self.outline = outline
        self.layout = ctx.layout
        self.weights = ctx.weights
        self.type = ctx.type_px

    # -- small geometry helpers -------------------------------------------------
    def d(self, value: float) -> int:
        return _round_int(value * self.ctx.density_factor)

    def dc(self, value: float) -> int:
        return _round_int(value * self.ctx.cover_density_factor)

    def fit(
        self,
        text: str,
        w: float,
        h: float,
        max_px: int,
        min_px: int,
        line_height: float = 1.3,
        *,
        letter_spacing: float = 0.0,
        single_line: bool = False,
    ) -> int:
        return _fit_size(
            text,
            max(1.0, w),
            max(1.0, h),
            max_px,
            max(1, min_px),
            line_height,
            letter_spacing=letter_spacing,
            single_line=single_line,
        )

    def est(
        self,
        text: str,
        w: float,
        size: int,
        line_height: float,
        letter_spacing: float = 0.0,
    ) -> float:
        return _est_height(text, max(1.0, w), size, line_height, letter_spacing)

    def fit_height(
        self,
        text: str,
        w: float,
        size: int,
        line_height: float,
        *,
        max_h: float | None = None,
        letter_spacing: float = 0.0,
    ) -> float:
        height = self.est(text, w, size, line_height, letter_spacing) + 2.0
        if max_h is not None:
            height = min(height, max_h)
        return max(float(size), height)

    def new_canvas(self, slide: SlideSpec, index: int, total: int) -> _SlideCanvas:
        return _SlideCanvas(slide.role, _bridge_role(slide.role), _summarize_slide(slide))

    def render_slide(self, slide: SlideSpec, index: int, total: int) -> _SlideCanvas:
        canvas = self.new_canvas(slide, index, total)
        self.chrome(canvas, slide, index, total)
        if slide.role == "cover":
            self.layout_cover(canvas, slide, index, total)
        elif slide.role == "section":
            self.layout_section(canvas, slide, index, total)
        elif slide.role == "agenda":
            self.layout_agenda(canvas, slide, index, total)
        else:
            self.layout_standard(canvas, slide, index, total)
        return canvas

    # -- hooks -----------------------------------------------------------------
    def chrome(self, s: _SlideCanvas, slide: SlideSpec, index: int, total: int) -> None:
        pass

    def header(self, s: _SlideCanvas, slide: SlideSpec, index: int, total: int) -> int:
        raise NotImplementedError

    def footer(self, s: _SlideCanvas, slide: SlideSpec, index: int, total: int) -> None:
        raise NotImplementedError

    def layout_cover(self, s: _SlideCanvas, slide: SlideSpec, index: int, total: int) -> None:
        raise NotImplementedError

    def layout_section(self, s: _SlideCanvas, slide: SlideSpec, index: int, total: int) -> None:
        raise NotImplementedError

    def layout_agenda(self, s: _SlideCanvas, slide: SlideSpec, index: int, total: int) -> None:
        raise NotImplementedError

    def band(self, s: _SlideCanvas, element: SlideElement, band_top: int) -> None:
        raise NotImplementedError

    # -- shared header bits ----------------------------------------------------
    def _kicker_text(self, slide: SlideSpec) -> str:
        return slide.kicker.strip() or _ROLE_LABELS.get(slide.role, slide.role.upper())

    def _add_kicker(
        self,
        s: _SlideCanvas,
        slide: SlideSpec,
        x: float,
        y: float,
        w: float,
        *,
        color: str = "accent",
        role: str = "kicker",
    ) -> int:
        text = self._kicker_text(slide)
        size = self.type["caption"]
        height = _round_int(size * 1.25)
        s.text(
            x,
            y,
            w,
            height,
            text,
            font="mono",
            size=size,
            color=color,
            weight=self.weights["label"],
            letter_spacing=1.2,
            line_height=1.2,
            role=role,
        )
        return _round_int(y + height)

    def _add_title_block(
        self,
        s: _SlideCanvas,
        slide: SlideSpec,
        x: float,
        y: float,
        w: float,
        *,
        color: str = "ink",
        font: str | None = None,
        max_size: int | None = None,
        line_height: float = 1.12,
        max_lines: float = 2.3,
        role: str = "title",
        min_size: int | None = None,
    ) -> int:
        max_px = max_size if max_size is not None else self.type["page_title"]
        min_px = min_size if min_size is not None else self.type["body"]
        max_h = max_px * line_height * max_lines
        size = self.fit(slide.title, w, max_h, max_px, min_px, line_height)
        height = self.fit_height(slide.title, w, size, line_height, max_h=max_h)
        s.text(
            x,
            y,
            w,
            height,
            slide.title,
            font=font or "display",
            size=size,
            color=color,
            weight=self.weights["heading"],
            line_height=line_height,
            role=role,
        )
        return _round_int(y + height)

    def _add_action_title(
        self,
        s: _SlideCanvas,
        slide: SlideSpec,
        x: float,
        y: float,
        w: float,
        *,
        color: str = "ink",
        font: str = "display",
        max_size: int | None = None,
        role: str = "action-title",
    ) -> int:
        text = slide.action_title.strip()
        if not text:
            return _round_int(y)
        max_px = max_size if max_size is not None else self.type["item_name"]
        line_height = 1.25
        max_h = max_px * line_height * 2.1
        size = self.fit(text, w, max_h, max_px, self.type["footnote"], line_height)
        height = self.fit_height(text, w, size, line_height, max_h=max_h)
        s.text(
            x,
            y,
            w,
            height,
            text,
            font=font,
            size=size,
            color=color,
            weight=self.weights["strong"],
            line_height=line_height,
            role=role,
        )
        return _round_int(y + height)

    def _add_subtitle(
        self,
        s: _SlideCanvas,
        slide: SlideSpec,
        x: float,
        y: float,
        w: float,
        *,
        color: str = "muted",
        max_size: int | None = None,
        role: str = "subtitle",
    ) -> int:
        text = slide.subtitle.strip()
        if not text:
            return _round_int(y)
        max_px = max_size if max_size is not None else self.type["body"]
        line_height = 1.4
        max_h = max_px * line_height * 2.2
        size = self.fit(text, w, max_h, max_px, self.type["footnote"], line_height)
        height = self.fit_height(text, w, size, line_height, max_h=max_h)
        s.text(
            x,
            y,
            w,
            height,
            text,
            font="body",
            size=size,
            color=color,
            weight=self.weights["body"],
            line_height=line_height,
            role=role,
        )
        return _round_int(y + height)

    def _footer_label(self) -> str:
        label = self.outline.title
        if self.outline.author:
            label = f"{label} · {self.outline.author}"
        return label

    # -- shared standard page --------------------------------------------------
    def layout_standard(self, s: _SlideCanvas, slide: SlideSpec, index: int, total: int) -> None:
        content_top = self.header(s, slide, index, total)
        callout = next((e for e in slide.elements if e.kind == "callout"), None)
        elements = [e for e in slide.elements if e.kind != "callout"]
        if slide.role in ("timeline", "roadmap"):
            elements = [self._as_timeline_element(e) for e in elements]
        band_top = int(self.layout["band_top_px"])
        if callout is not None:
            self.band(s, callout, band_top)
            content_bottom = band_top - self.d(24)
        else:
            content_bottom = int(self.layout["content_bottom_px"])
        height = max(1, content_bottom - content_top)
        if (
            callout is None
            and len(elements) == 1
            and elements[0].kind == "text"
            and not elements[0].title.strip()
            and not elements[0].caption.strip()
            and elements[0].text.strip()
        ):
            self.statement_text(
                s, elements[0], self.ctx.mx, content_top, self.ctx.content_w, height
            )
            self.footer(s, slide, index, total)
            return
        self.render_region(s, elements, self.ctx.mx, content_top, self.ctx.content_w, height)
        self.footer(s, slide, index, total)

    def statement_text(
        self,
        s: _SlideCanvas,
        element: SlideElement,
        x: float,
        y: float,
        w: float,
        h: float,
    ) -> None:
        pad_x = self.d(56)
        pad_y = self.d(48)
        inner_w = max(40.0, w - 2 * pad_x)
        max_size = self.type["item_name"]
        min_size = self.type["footnote"]
        line_height = 1.42
        max_inner_h = max(1.0, h - 2 * pad_y)
        paragraphs = [line for line in element.text.split("\n") if line.strip()]
        selected_size = min_size
        for candidate in range(max_size, min_size - 1, -1):
            widest = max(
                (_line_width_px(line, float(candidate)) for line in paragraphs),
                default=0.0,
            )
            if (
                widest <= inner_w * 0.92
                and max(1, len(paragraphs)) * candidate * line_height <= max_inner_h
            ):
                selected_size = candidate
                break
        size = selected_size
        text_h = self.fit_height(element.text, inner_w, size, line_height)
        panel_h = min(h, max(h * 0.56, text_h + 2 * pad_y))
        panel_y = y + (h - panel_h) / 2
        if self.style_id == "editorial":
            fill = "panel"
            color = "on_accent"
            stroke = None
        elif self.style_id == "technical":
            fill = "panel"
            color = "ink"
            stroke = "accent_alt"
        else:
            fill = "accent"
            color = "on_accent"
            stroke = None
        s.shape(
            x,
            panel_y,
            w,
            panel_h,
            fill=fill,
            stroke=stroke,
            stroke_px=float(self.ctx.hairline_px) if stroke else 0.0,
            role="statement-panel",
        )
        s.text(
            x + pad_x,
            panel_y + pad_y,
            inner_w,
            max(1.0, panel_h - 2 * pad_y),
            element.text,
            font="body",
            size=size,
            color=color,
            weight=self.weights["strong"],
            line_height=line_height,
            valign="middle",
            role="body",
        )

    def _as_timeline_element(self, element: SlideElement) -> SlideElement:
        if element.kind == "timeline":
            return element
        if element.kind in ("cards", "kv"):
            return SlideElement(
                kind="timeline",
                title=element.title,
                text=element.text,
                caption=element.caption,
                pairs=element.pairs,
            )
        if element.kind == "bullets":
            pairs = tuple(
                LabelValue(label=f"{i + 1:02d}", value=item) for i, item in enumerate(element.items)
            )
            return SlideElement(
                kind="timeline",
                title=element.title,
                text=element.text,
                caption=element.caption,
                pairs=pairs,
            )
        return element

    # -- element region allocation --------------------------------------------
    def _element_weight(self, element: SlideElement) -> float:
        if element.kind == "bullets":
            return max(1.0, 0.4 + len(element.items) * 0.45)
        if element.kind == "cards":
            cols = min(int(self.layout["cards_columns"]), max(1, len(element.pairs)))
            rows = math.ceil(len(element.pairs) / cols)
            return max(1.0, rows * 0.8)
        if element.kind in ("stat", "kv", "timeline"):
            return max(1.0, math.ceil(len(element.pairs) / 2) * 0.8)
        if element.kind in ("table", "comparison"):
            return 1.5
        if element.kind == "chart":
            return 1.6
        if element.kind == "image":
            return 1.0
        if element.kind == "quote":
            return 1.2
        return 1.0

    def render_region(
        self,
        s: _SlideCanvas,
        elements: Sequence[SlideElement],
        x: float,
        y: float,
        w: float,
        h: float,
    ) -> None:
        if not elements or h <= 4:
            return
        side = [e for e in elements if e.kind == "kv"]
        main = [e for e in elements if e.kind != "kv"]
        if not main:
            main, side = side, []
        if side:
            side_cols = int(self.layout["sidebar_cols"])
            side_w = min(self.ctx.col(side_cols), max(160.0, w * 0.42))
            gap = self.ctx.layout_gap("column_gap_px")
            main_w = max(80.0, w - side_w - gap)
            self._stack_elements(s, main, x, y, main_w, h)
            self._stack_elements(s, side, x + main_w + gap, y, side_w, h)
        else:
            self._stack_elements(s, main, x, y, w, h)

    def _stack_elements(
        self,
        s: _SlideCanvas,
        elements: Sequence[SlideElement],
        x: float,
        y: float,
        w: float,
        h: float,
    ) -> None:
        weights = [self._element_weight(e) for e in elements]
        total = sum(weights) or 1.0
        gap = self.ctx.layout_gap("row_gap_px")
        avail = max(1.0, h - gap * (len(elements) - 1))
        cursor = float(y)
        for element, weight in zip(elements, weights, strict=True):
            eh = max(1.0, avail * weight / total)
            self.render_element(s, element, x, cursor, w, eh)
            cursor += eh + gap

    def render_element(
        self, s: _SlideCanvas, element: SlideElement, x: float, y: float, w: float, h: float
    ) -> None:
        dispatch = {
            "text": self.el_text,
            "bullets": self.el_bullets,
            "cards": self.el_cards,
            "kv": self.el_kv,
            "stat": self.el_stat,
            "table": self.el_table,
            "comparison": self.el_comparison,
            "chart": self.el_chart,
            "image": self.el_image,
            "timeline": self.el_timeline,
            "quote": self.el_quote,
        }
        handler = dispatch.get(element.kind)
        if handler is not None:
            handler(s, element, x, y, w, h)

    def _with_caption(
        self,
        s: _SlideCanvas,
        element: SlideElement,
        x: float,
        y: float,
        w: float,
        h: float,
    ) -> tuple[float, float]:
        if not element.caption.strip():
            return y, h
        size = self.type["footnote"]
        cap_h = min(max(size * 1.3, h * 0.28), self.est(element.caption, w, size, 1.3) + 2)
        s.text(
            x,
            y + h - cap_h,
            w,
            cap_h,
            element.caption,
            font="mono",
            size=size,
            color="muted",
            weight=self.weights["body"],
            line_height=1.3,
            role="caption",
        )
        return y, max(1.0, h - cap_h - self.d(12))

    def _draw_heading(
        self,
        s: _SlideCanvas,
        text: str,
        x: float,
        y: float,
        w: float,
        h_limit: float,
        *,
        color: str = "ink",
        font: str = "display",
        role: str = "element-title",
        max_size: int | None = None,
    ) -> float:
        if not text.strip() or h_limit <= 8:
            return y
        max_px = max_size if max_size is not None else self.type["item_name"]
        line_height = 1.2
        max_h = min(h_limit, max_px * line_height * 1.6)
        size = self.fit(text, w, max_h, max_px, self.type["caption"], line_height)
        height = self.fit_height(text, w, size, line_height, max_h=max_h)
        s.text(
            x,
            y,
            w,
            height,
            text,
            font=font,
            size=size,
            color=color,
            weight=self.weights["strong"],
            line_height=line_height,
            role=role,
        )
        return y + height

    def _draw_intro(
        self,
        s: _SlideCanvas,
        element: SlideElement,
        x: float,
        y: float,
        w: float,
        h: float,
        *,
        color: str = "muted",
    ) -> tuple[float, float]:
        if not element.text.strip():
            return y, h
        max_h = min(h * 0.32, self.type["body"] * 2.3)
        size = self.fit(element.text, w, max_h, self.type["body"], self.type["footnote"], 1.4)
        height = self.fit_height(element.text, w, size, 1.4, max_h=max_h)
        s.text(
            x,
            y,
            w,
            height,
            element.text,
            font="body",
            size=size,
            color=color,
            weight=self.weights["body"],
            line_height=1.4,
            role="lede",
        )
        return y + height + self.d(10), max(1.0, h - height - self.d(10))

    def _reserve_element_heading(
        self,
        s: _SlideCanvas,
        element: SlideElement,
        x: float,
        y: float,
        w: float,
        h: float,
        *,
        max_height: float = 90.0,
    ) -> tuple[float, float]:
        if not element.title.strip():
            return y, h
        used_top = y
        new_y = self._draw_heading(s, element.title, x, y, w, min(h * 0.3, max_height)) + self.d(10)
        return new_y, max(1.0, h - (new_y - used_top))

    def el_text(
        self, s: _SlideCanvas, element: SlideElement, x: float, y: float, w: float, h: float
    ) -> None:
        y, h = self._with_caption(s, element, x, y, w, h)
        y, h = self._reserve_element_heading(s, element, x, y, w, h, max_height=80.0)
        size = self.fit(element.text, w, h, self.type["body"], self.type["footnote"], 1.45)
        height = self.fit_height(element.text, w, size, 1.45, max_h=h)
        s.text(
            x,
            y,
            w,
            max(height, h),
            element.text,
            font="body",
            size=size,
            color="ink",
            weight=self.weights["body"],
            line_height=1.45,
            role="body",
        )

    def el_image(
        self, s: _SlideCanvas, element: SlideElement, x: float, y: float, w: float, h: float
    ) -> None:
        y, h = self._with_caption(s, element, x, y, w, h)
        pad = self.d(20)
        s.shape(
            x,
            y,
            w,
            h,
            fill="surface",
            stroke="rule" if self.style_id != "technical" else "accent_alt",
            stroke_px=self.ctx.hairline_px,
            dashed=True,
            role="image-frame",
            kind_hint="image",
            image_path=element.image_path,
        )
        label = element.title.strip() or "IMAGE PLACEHOLDER"
        label_h = self.type["caption"] * 1.3
        s.text(
            x + pad,
            y + pad,
            max(40.0, w - 2 * pad),
            label_h,
            label,
            font="mono",
            size=self.type["caption"],
            color="accent" if self.style_id != "technical" else "accent_alt",
            weight=self.weights["label"],
            letter_spacing=0.8,
            line_height=1.25,
            role="image-label",
        )
        body = element.alt.strip() or "图片占位（可在桥接层替换为局部图片层）"
        body_top = y + pad + label_h + self.d(12)
        body_h = max(1.0, h - (body_top - y) - pad - self.type["footnote"] * 1.5)
        size = self.fit(body, w - 2 * pad, body_h, self.type["body"], self.type["footnote"], 1.35)
        s.text(
            x + pad,
            body_top,
            max(40.0, w - 2 * pad),
            body_h,
            body,
            font="body",
            size=size,
            color="ink",
            weight=self.weights["body"],
            align="center",
            valign="middle",
            line_height=1.35,
            role="image-alt",
        )
        path_h = self.type["footnote"] * 1.4
        s.text(
            x + pad,
            y + h - pad - path_h,
            max(40.0, w - 2 * pad),
            path_h,
            element.image_path,
            font="mono",
            size=self.type["footnote"],
            color="muted",
            weight=self.weights["body"],
            line_height=1.3,
            role="image-path",
        )

    def el_comparison(
        self, s: _SlideCanvas, element: SlideElement, x: float, y: float, w: float, h: float
    ) -> None:
        self._table_common(s, element, x, y, w, h, role_prefix="comparison")

    def el_table(
        self, s: _SlideCanvas, element: SlideElement, x: float, y: float, w: float, h: float
    ) -> None:
        self._table_common(s, element, x, y, w, h, role_prefix="table")

    def _table_common(
        self,
        s: _SlideCanvas,
        element: SlideElement,
        x: float,
        y: float,
        w: float,
        h: float,
        *,
        role_prefix: str,
    ) -> None:
        y, h = self._with_caption(s, element, x, y, w, h)
        if element.title:
            y, h = self._reserve_element_heading(s, element, x, y, w, h, max_height=84.0)
        if element.kind == "comparison" and element.text.strip():
            note_h = min(h * 0.22, self.type["caption"] * 2.4)
            size = self.fit(element.text, w, note_h, self.type["body"], self.type["footnote"], 1.35)
            note_h = min(
                note_h,
                max(
                    self.type["footnote"] * 1.3,
                    self.est(element.text, w, size, 1.35) + 2,
                ),
            )
            s.text(
                x,
                y + h - note_h,
                w,
                note_h,
                element.text,
                font="body",
                size=size,
                color="muted",
                weight=self.weights["body"],
                line_height=1.35,
                role="comparison-note",
            )
            h = max(1.0, h - note_h - self.d(10))
        headers = element.headers
        rows = element.rows
        n_rows = len(rows) + 1
        col_em: list[float] = []
        for col in range(len(headers)):
            widths = [sum(_char_em(ch) for ch in headers[col])]
            for row in rows:
                widths.append(sum(_char_em(ch) for ch in row[col]))
            col_em.append(min(18.0, max(4.0, max(widths))))
        total_em = sum(col_em) or 1.0
        col_widths = [w * em / total_em for em in col_em]
        avail_h = max(1.0, h)
        row_h = min(avail_h / n_rows, max(88.0, self.type["body"] * 2.4))
        if n_rows * row_h < self.type["footnote"] * 1.6 * n_rows:
            row_h = avail_h / n_rows
        pad_x = self.d(14)
        pad_y = self.d(8)
        header_size = self.type["caption"]
        cell_size = self.type["footnote"]
        for candidate in (self.type["body"], self.type["caption"], self.type["footnote"]):
            ok = True
            for r_idx in range(n_rows):
                values = headers if r_idx == 0 else rows[r_idx - 1]
                for c_idx, value in enumerate(values):
                    if not value.strip():
                        continue
                    box_w = max(1.0, col_widths[c_idx] - 2 * pad_x)
                    box_h = max(1.0, row_h - 2 * pad_y)
                    lines = _wrapped_line_count(value, box_w, float(candidate))
                    if lines * candidate * 1.25 > box_h:
                        ok = False
                        break
                if not ok:
                    break
            if ok:
                cell_size = candidate
                break
        header_size = min(header_size, cell_size)
        if self.style_id == "swiss":
            s.shape(x, y, w, row_h, fill="accent", role=f"{role_prefix}-header-bg")
        elif self.style_id == "technical":
            s.shape(
                x,
                y,
                w,
                row_h,
                fill="panel",
                stroke="rule",
                stroke_px=1.0,
                role=f"{role_prefix}-header-bg",
            )
            s.shape(
                x,
                y,
                w,
                row_h * n_rows,
                fill=None,
                stroke="rule",
                stroke_px=self.ctx.hairline_px,
                role=f"{role_prefix}-frame",
            )
            for c_idx in range(1, len(headers)):
                cx = x + sum(col_widths[:c_idx])
                s.vline(cx, y, row_h * n_rows, "rule", 1.0, role=f"{role_prefix}-rule")
        elif self.style_id == "editorial":
            s.hline(
                x,
                y,
                w,
                "ink",
                max(2.0, float(self.ctx.hairline_px)),
                role=f"{role_prefix}-top-rule",
            )
        for c_idx, value in enumerate(headers):
            cx = x + sum(col_widths[:c_idx])
            cw = col_widths[c_idx]
            h_text = max(1.0, row_h - 2 * pad_y)
            h_size = self.fit(
                value,
                max(1.0, cw - 2 * pad_x),
                h_text,
                header_size,
                self.type["footnote"],
                1.2,
            )
            if self.style_id == "editorial":
                color, font, weight = "muted", "mono", self.weights["label"]
            elif self.style_id == "swiss":
                color, font, weight = "on_accent", "body", self.weights["strong"]
            else:
                color, font, weight = "accent_alt", "mono", self.weights["label"]
            s.text(
                cx + pad_x,
                y + pad_y,
                max(1.0, cw - 2 * pad_x),
                h_text,
                value,
                font=font,
                size=h_size,
                color=color,
                weight=weight,
                valign="middle",
                line_height=1.2,
                role=f"{role_prefix}-head",
            )
        if self.style_id == "editorial":
            s.hline(
                x,
                y + row_h,
                w,
                "ink",
                max(1.0, float(self.ctx.hairline_px)),
                role=f"{role_prefix}-head-rule",
            )
        for r_idx, row in enumerate(rows):
            row_y = y + row_h * (r_idx + 1)
            if self.style_id == "swiss":
                s.shape(
                    x,
                    row_y,
                    w,
                    row_h,
                    fill="surface" if r_idx % 2 == 0 else "background",
                    role=f"{role_prefix}-row-bg",
                )
            if r_idx > 0:
                s.hline(
                    x,
                    row_y,
                    w,
                    "rule",
                    1.0,
                    role=f"{role_prefix}-row-rule",
                )
            for c_idx, value in enumerate(row):
                if not value.strip():
                    continue
                cx = x + sum(col_widths[:c_idx])
                cw = col_widths[c_idx]
                size = self.fit(
                    value,
                    max(1.0, cw - 2 * pad_x),
                    max(1.0, row_h - 2 * pad_y),
                    cell_size,
                    self.type["footnote"],
                    1.25,
                )
                s.text(
                    cx + pad_x,
                    row_y + pad_y,
                    max(1.0, cw - 2 * pad_x),
                    max(1.0, row_h - 2 * pad_y),
                    value,
                    font="mono" if self.style_id == "technical" and c_idx == 0 else "body",
                    size=size,
                    color="ink",
                    weight=(self.weights["strong"] if c_idx == 0 else self.weights["body"]),
                    valign="middle",
                    line_height=1.25,
                    role=f"{role_prefix}-cell",
                )
        if self.style_id == "editorial":
            s.hline(
                x,
                y + row_h * n_rows,
                w,
                "ink",
                max(2.0, float(self.ctx.hairline_px)),
                role=f"{role_prefix}-bottom-rule",
            )

    def el_chart(
        self, s: _SlideCanvas, element: SlideElement, x: float, y: float, w: float, h: float
    ) -> None:
        data_mode = bool(element.categories and element.series)
        if data_mode:
            y, h = self._with_caption(s, element, x, y, w, h)
        if element.title:
            y, h = self._reserve_element_heading(s, element, x, y, w, h, max_height=84.0)
        if not data_mode:
            y, h = self._with_caption(s, element, x, y, w, h)
            pad = self.d(28)
            s.shape(
                x,
                y,
                w,
                h,
                fill="surface",
                stroke="accent_alt" if self.style_id == "technical" else "rule",
                stroke_px=self.ctx.hairline_px,
                dashed=True,
                role="chart-placeholder",
            )
            label_h = self.type["caption"] * 1.4
            s.text(
                x + pad,
                y + pad,
                max(40.0, w - 2 * pad),
                label_h,
                "CHART PLACEHOLDER",
                font="mono",
                size=self.type["caption"],
                color="accent_alt" if self.style_id == "technical" else "accent",
                weight=self.weights["label"],
                letter_spacing=1.0,
                role="chart-placeholder-label",
            )
            body = element.text.strip()
            body_top = y + pad + label_h + self.d(8)
            body_h = max(1.0, h - (body_top - y) - pad)
            size = self.fit(
                body, w - 2 * pad, body_h, self.type["body"], self.type["footnote"], 1.35
            )
            s.text(
                x + pad,
                body_top,
                max(40.0, w - 2 * pad),
                body_h,
                body,
                font="body",
                size=size,
                color="ink",
                weight=self.weights["body"],
                valign="middle",
                line_height=1.35,
                role="chart-placeholder-text",
            )
            return
        if element.text.strip():
            note_h = min(h * 0.16, self.type["caption"] * 2.0)
            size = self.fit(
                element.text, w, note_h, self.type["caption"], self.type["footnote"], 1.3
            )
            note_h = min(
                note_h, max(self.type["footnote"] * 1.3, self.est(element.text, w, size, 1.3) + 2)
            )
            s.text(
                x,
                y + h - note_h,
                w,
                note_h,
                element.text,
                font="body",
                size=size,
                color="muted",
                weight=self.weights["body"],
                line_height=1.3,
                role="chart-note",
            )
            h = max(1.0, h - note_h - self.d(8))
        palette_cycle = ("accent", "accent_alt", "ink", "muted", "panel")
        series_colors = [
            palette_cycle[idx % len(palette_cycle)] for idx in range(len(element.series))
        ]
        legend_size = self.type["caption"]
        legend_line_h = _round_int(legend_size * 1.7)
        legend_h: float = 0.0
        if element.series:
            cx = x
            cy = y
            for idx, item in enumerate(element.series):
                chip = _round_int(legend_size * 0.72)
                item_w = chip + self.d(10) + _line_width_px(item.name, legend_size) + self.d(24)
                if cx > x and cx + item_w > x + w:
                    cx = x
                    cy += legend_line_h
                s.shape(
                    cx,
                    cy + (legend_line_h - chip) / 2.0,
                    chip,
                    chip,
                    fill=series_colors[idx],
                    role="chart-legend-chip",
                )
                s.text(
                    cx + chip + self.d(8),
                    cy,
                    max(40.0, min(item_w, x + w - (cx + chip + self.d(8)))),
                    legend_line_h,
                    item.name,
                    font="mono",
                    size=legend_size,
                    color="muted",
                    weight=self.weights["label"],
                    valign="middle",
                    line_height=1.2,
                    role="chart-legend",
                )
                cx += item_w
            legend_h = cy + legend_line_h - y + self.d(10)
        plot_x = x + self.d(12)
        plot_right = x + w - self.d(12)
        plot_top = y + legend_h
        plot_bottom = y + h - self.d(6)
        plot_w = max(1.0, plot_right - plot_x)
        plot_h = max(1.0, plot_bottom - plot_top)
        max_value = max((value for item in element.series for value in item.values), default=0.0)
        axis_width = max(2.0, float(self.ctx.hairline_px))
        if self.chart_orientation == "horizontal":
            label_w = min(plot_w * 0.3, 300.0)
            bar_x = plot_x + label_w + self.d(14)
            bar_right = plot_right
            bar_w_max = max(1.0, bar_right - bar_x)
            s.vline(
                bar_x - self.d(6),
                plot_top,
                plot_h,
                self.chart_axis_color,
                axis_width,
                role="chart-axis",
            )
            row_h = plot_h / len(element.categories)
            bar_gap = max(2, self.d(4))
            bar_h = max(
                4.0, (row_h * 0.7 - (len(element.series) - 1) * bar_gap) / len(element.series)
            )
            label_h = min(row_h, legend_size * 1.4)
            for c_idx, category in enumerate(element.categories):
                row_y = plot_top + c_idx * row_h
                size = self.fit(
                    category,
                    max(1.0, label_w - self.d(8)),
                    max(1.0, row_h),
                    legend_size,
                    self.type["footnote"],
                    1.2,
                )
                s.text(
                    plot_x,
                    row_y + (row_h - label_h) / 2.0,
                    max(1.0, label_w - self.d(8)),
                    label_h,
                    category,
                    font="mono" if self.style_id == "technical" else "body",
                    size=size,
                    color="ink" if self.style_id != "technical" else "muted",
                    weight=self.weights["body"],
                    align="right",
                    valign="middle",
                    line_height=1.2,
                    role="chart-category",
                )
                total_bars = len(element.series) * bar_h + (len(element.series) - 1) * bar_gap
                start_y = row_y + (row_h - total_bars) / 2.0
                for s_idx, series in enumerate(element.series):
                    value = series.values[c_idx]
                    if max_value <= 0.0 or value <= 0.0:
                        continue
                    length = max(2.0, value / max_value * bar_w_max)
                    bx = bar_x
                    by = start_y + s_idx * (bar_h + bar_gap)
                    s.shape(bx, by, length, bar_h, fill=series_colors[s_idx], role="chart-bar")
                    if len(element.series) == 1 and length + self.d(70) <= bar_w_max:
                        s.text(
                            bx + length + self.d(8),
                            by,
                            min(self.d(140), bar_right - (bx + length + self.d(8))),
                            bar_h,
                            _format_number(value),
                            font="mono",
                            size=self.type["footnote"],
                            color="muted",
                            weight=self.weights["body"],
                            valign="middle",
                            line_height=1.1,
                            role="chart-value",
                        )
        else:
            cat_h = legend_size * 1.5
            bar_bottom = y + h - cat_h
            bar_top = plot_top + self.d(8)
            bar_h_max = max(1.0, bar_bottom - bar_top)
            s.hline(
                plot_x,
                bar_bottom,
                plot_w,
                self.chart_axis_color,
                axis_width,
                role="chart-axis",
            )
            group_w = plot_w / len(element.categories)
            bar_gap = max(2, self.d(4))
            bar_w = max(
                6.0,
                min(
                    96.0,
                    (group_w * 0.62 - (len(element.series) - 1) * bar_gap) / len(element.series),
                ),
            )
            for c_idx, category in enumerate(element.categories):
                group_center = plot_x + (c_idx + 0.5) * group_w
                total_bars = len(element.series) * bar_w + (len(element.series) - 1) * bar_gap
                start_x = group_center - total_bars / 2.0
                for s_idx, series in enumerate(element.series):
                    value = series.values[c_idx]
                    if max_value <= 0.0 or value <= 0.0:
                        continue
                    height = max(2.0, value / max_value * bar_h_max)
                    bx = start_x + s_idx * (bar_w + bar_gap)
                    by = bar_bottom - height
                    s.shape(bx, by, bar_w, height, fill=series_colors[s_idx], role="chart-bar")
                    if len(element.series) == 1 and len(element.categories) <= 8:
                        s.text(
                            bx,
                            max(
                                bar_top - self.type["footnote"] * 1.4,
                                by - self.type["footnote"] * 1.4,
                            ),
                            bar_w,
                            self.type["footnote"] * 1.35,
                            _format_number(value),
                            font="mono",
                            size=self.type["footnote"],
                            color="muted",
                            weight=self.weights["body"],
                            align="center",
                            line_height=1.1,
                            role="chart-value",
                        )
                cat_size = self.fit(
                    category,
                    max(1.0, group_w - 4),
                    cat_h,
                    legend_size,
                    self.type["footnote"],
                    1.2,
                )
                s.text(
                    plot_x + c_idx * group_w,
                    bar_bottom + self.d(6),
                    max(1.0, group_w - 4),
                    cat_h,
                    category,
                    font="body",
                    size=cat_size,
                    color="ink",
                    weight=self.weights["body"],
                    align="center",
                    line_height=1.2,
                    role="chart-category",
                )

    def el_timeline(
        self, s: _SlideCanvas, element: SlideElement, x: float, y: float, w: float, h: float
    ) -> None:
        y, h = self._with_caption(s, element, x, y, w, h)
        if element.title:
            y, h = self._reserve_element_heading(s, element, x, y, w, h, max_height=84.0)
        if element.text.strip():
            y, h = self._draw_intro(s, element, x, y, w, h)
        n = len(element.pairs)
        cols = n if n <= 6 else 4
        rows = math.ceil(n / cols)
        gap_x = self.ctx.layout_gap("column_gap_px")
        gap_y = self.ctx.layout_gap("row_gap_px")
        cell_w = (w - gap_x * (cols - 1)) / cols
        cell_h = (h - gap_y * (rows - 1)) / rows
        for idx, pair in enumerate(element.pairs):
            col = idx % cols
            row = idx // cols
            cx = x + col * (cell_w + gap_x)
            cy = y + row * (cell_h + gap_y)
            self._timeline_cell(s, pair, idx, cx, cy, cell_w, cell_h)

    def _timeline_cell(
        self,
        s: _SlideCanvas,
        pair: LabelValue,
        index: int,
        x: float,
        y: float,
        w: float,
        h: float,
    ) -> None:
        raise NotImplementedError

    def el_quote(
        self, s: _SlideCanvas, element: SlideElement, x: float, y: float, w: float, h: float
    ) -> None:
        raise NotImplementedError

    def el_bullets(
        self, s: _SlideCanvas, element: SlideElement, x: float, y: float, w: float, h: float
    ) -> None:
        raise NotImplementedError

    def el_cards(
        self, s: _SlideCanvas, element: SlideElement, x: float, y: float, w: float, h: float
    ) -> None:
        raise NotImplementedError

    def el_kv(
        self, s: _SlideCanvas, element: SlideElement, x: float, y: float, w: float, h: float
    ) -> None:
        raise NotImplementedError

    def el_stat(
        self, s: _SlideCanvas, element: SlideElement, x: float, y: float, w: float, h: float
    ) -> None:
        raise NotImplementedError


# ---------------------------------------------------------------------------
# Shared cover panel / agenda helpers
# ---------------------------------------------------------------------------


def _panel_entries(
    element: SlideElement | None,
    fallback_text: str,
    default_label: str,
    *,
    numbered: bool = False,
) -> tuple[str, list[tuple[str, str, str]]]:
    label = (element.title.strip() if element is not None else "") or default_label
    entries: list[tuple[str, str, str]] = []
    if element is None:
        if fallback_text.strip():
            entries.append(("", fallback_text, ""))
    elif element.kind in ("cards", "kv", "stat", "timeline"):
        entries = [(pair.label, pair.value, pair.note) for pair in element.pairs]
    elif element.kind == "bullets":
        entries = [
            (f"{i + 1:02d}" if numbered else "", item, "") for i, item in enumerate(element.items)
        ]
    elif element.kind in ("text", "quote", "callout"):
        entries = [("", element.text, element.caption)]
    else:
        entries = [("", element.text or element.title, element.caption)]
    return label, entries


def _draw_panel(
    style: _BaseStyle,
    s: _SlideCanvas,
    element: SlideElement | None,
    x: float,
    y: float,
    w: float,
    h: float,
    *,
    fill: str,
    stroke: str | None,
    text_color: str,
    label_color: str,
    line_color: str,
    default_label: str,
    fallback_text: str = "",
    numbered: bool = False,
    cover: bool = False,
) -> None:
    s.shape(
        x,
        y,
        w,
        h,
        fill=fill,
        stroke=stroke,
        stroke_px=style.ctx.hairline_px if stroke else 0.0,
        role="panel",
    )
    pad = _round_int(style.dc(28) if cover else style.d(24))
    label, entries = _panel_entries(element, fallback_text, default_label, numbered=numbered)
    label_size = style.type["caption"]
    label_h = _round_int(label_size * 1.3)
    s.text(
        x + pad,
        y + pad,
        max(40.0, w - 2 * pad),
        label_h,
        label,
        font="mono",
        size=label_size,
        color=label_color,
        weight=style.weights["label"],
        letter_spacing=1.0,
        line_height=1.2,
        role="panel-label",
    )
    cursor = y + pad + label_h
    if entries:
        cursor += style.dc(10) if cover else style.d(8)
        s.hline(
            x + pad,
            cursor,
            max(40.0, w - 2 * pad),
            line_color,
            1.0,
            role="panel-rule",
        )
        cursor += style.dc(12) if cover else style.d(10)
    body_top = cursor
    body_h = max(1.0, y + h - pad - body_top)
    if not entries or body_h <= 4:
        return
    row_h = body_h / len(entries)
    inner_w = max(40.0, w - 2 * pad)
    for idx, (entry_label, body, note) in enumerate(entries):
        row_y = body_top + idx * row_h
        if idx > 0:
            s.hline(
                x + pad,
                row_y - style.d(6),
                inner_w,
                line_color,
                1.0,
                role="panel-rule",
            )
        avail = row_h - style.d(10)
        if entry_label:
            label_size_cur = style.fit(
                entry_label,
                inner_w,
                avail * 0.42,
                style.type["item_name"],
                style.type["caption"],
                1.15,
                single_line=True,
            )
            label_height = style.fit_height(
                entry_label, inner_w, label_size_cur, 1.15, max_h=avail * 0.45
            )
            s.text(
                x + pad,
                row_y,
                inner_w,
                label_height,
                entry_label,
                font="display",
                size=label_size_cur,
                color=text_color,
                weight=style.weights["strong"],
                line_height=1.15,
                role="panel-title",
            )
            value_top = row_y + label_height + style.d(4)
        else:
            value_top = row_y
        note_space = 0.0
        value_h = max(1.0, row_y + avail - value_top)
        if note:
            note_size = style.type["footnote"]
            note_h = min(value_h * 0.35, style.est(note, inner_w, note_size, 1.25) + 2)
            s.text(
                x + pad,
                row_y + avail - note_h,
                inner_w,
                note_h,
                note,
                font="mono",
                size=note_size,
                color=text_color,
                weight=style.weights["body"],
                line_height=1.25,
                role="panel-note",
            )
            note_space = note_h + style.d(4)
        value_h = max(1.0, value_h - note_space)
        if body.strip():
            body_size = style.fit(
                body,
                inner_w,
                value_h,
                style.type["body"],
                style.type["footnote"],
                1.35,
            )
            s.text(
                x + pad,
                value_top,
                inner_w,
                value_h,
                body,
                font="body",
                size=body_size,
                color=text_color,
                weight=style.weights["body"],
                line_height=1.35,
                role="panel-body",
            )


def _draw_meta_grid(
    style: _BaseStyle,
    s: _SlideCanvas,
    pairs: Sequence[LabelValue],
    x: float,
    y: float,
    w: float,
    h: float,
) -> None:
    if not pairs:
        return
    cols = min(4, len(pairs))
    rows = math.ceil(len(pairs) / cols)
    gap_x = style.ctx.layout_gap("column_gap_px")
    gap_y = style.d(10)
    cell_w = (w - gap_x * (cols - 1)) / cols
    cell_h = (h - gap_y * (rows - 1)) / rows
    for idx, pair in enumerate(pairs):
        col = idx % cols
        row = idx // cols
        cx = x + col * (cell_w + gap_x)
        cy = y + row * (cell_h + gap_y)
        s.hline(
            cx, cy, cell_w, "accent_alt", max(2.0, float(style.ctx.hairline_px)), role="meta-rule"
        )
        label_size = style.type["footnote"]
        label_h = label_size * 1.3
        s.text(
            cx,
            cy + style.d(8),
            cell_w,
            label_h,
            pair.label,
            font="mono",
            size=label_size,
            color="accent_alt",
            weight=style.weights["label"],
            line_height=1.2,
            role="meta-label",
        )
        value_top = cy + style.d(8) + label_h + style.d(4)
        value_h = max(1.0, cy + cell_h - value_top)
        value_size = style.fit(
            pair.value, cell_w, value_h, style.type["caption"], style.type["footnote"], 1.25
        )
        s.text(
            cx,
            value_top,
            cell_w,
            value_h,
            pair.value,
            font="mono" if style.style_id == "technical" else "body",
            size=value_size,
            color="ink",
            weight=style.weights["body"],
            line_height=1.25,
            role="meta-value",
        )


# ---------------------------------------------------------------------------
# A · Editorial (纸本评论)
# ---------------------------------------------------------------------------


class _EditorialStyle(_BaseStyle):
    style_id = "editorial"
    chart_orientation = "horizontal"
    chart_axis_color = "ink"

    def header(self, s: _SlideCanvas, slide: SlideSpec, index: int, total: int) -> int:
        x = self.ctx.mx
        y = int(self.layout["header_top_px"])
        w = self.ctx.content_w
        y = self._add_kicker(s, slide, x, y, w, color="accent") + self.d(10)
        y = self._add_title_block(
            s, slide, x, y, w, color="ink", max_size=self.type["page_title"], line_height=1.12
        )
        y += self.d(12)
        y = self._add_action_title(
            s,
            slide,
            x,
            y,
            w * 0.86,
            color="ink",
            font="display",
            max_size=self.type["item_name"],
        )
        if slide.action_title.strip():
            y += self.d(8)
        y = self._add_subtitle(s, slide, x, y, w * 0.82, color="muted")
        return y + self.d(22)

    def footer(self, s: _SlideCanvas, slide: SlideSpec, index: int, total: int) -> None:
        footer_y = int(self.layout["footer_y_px"])
        label = self._footer_label()
        s.text(
            self.ctx.mx,
            footer_y,
            self.ctx.content_w * 0.74,
            _round_int(self.type["footnote"] * 1.4),
            label,
            font="mono",
            size=self.type["footnote"],
            color="muted",
            weight=self.weights["body"],
            line_height=1.3,
            role="footer",
        )
        number = f"{index + 1:02d} / {total:02d}"
        s.text(
            self.ctx.mx + self.ctx.content_w - 260,
            footer_y - self.d(10),
            260,
            _round_int(self.type["item_name"] * 1.2),
            number,
            font="display",
            size=self.type["item_name"],
            color="accent",
            weight=self.weights["display"],
            align="right",
            italic=True,
            line_height=1.1,
            role="page-number",
        )

    def band(self, s: _SlideCanvas, element: SlideElement, band_top: int) -> None:
        height = int(self.layout["band_height_px"])
        x = self.ctx.mx
        w = self.ctx.content_w
        s.shape(x, band_top, w, height, fill="accent", role="callout-band")
        pad = self.d(32)
        label_w = min(220.0, w * 0.16)
        label = element.title.strip() or "TAKEAWAY"
        s.text(
            x + pad,
            band_top + pad,
            label_w,
            height - 2 * pad,
            label,
            font="mono",
            size=self.type["caption"],
            color="on_accent",
            weight=self.weights["label"],
            letter_spacing=1.0,
            valign="middle",
            line_height=1.25,
            role="callout-label",
        )
        text_x = x + pad + label_w + self.d(16)
        text_w = max(60.0, w - (text_x - x) - pad)
        text_h = height - 2 * pad
        size = self.fit(
            element.text,
            text_w,
            text_h,
            self.type["item_name"],
            self.type["body"],
            1.25,
        )
        s.text(
            text_x,
            band_top + pad,
            text_w,
            text_h,
            element.text,
            font="display",
            size=size,
            color="on_accent",
            weight=self.weights["heading"],
            valign="middle",
            line_height=1.25,
            role="callout",
        )

    def layout_cover(self, s: _SlideCanvas, slide: SlideSpec, index: int, total: int) -> None:
        x = self.ctx.mx
        w = self.ctx.content_w
        kicker = self._kicker_text(slide)
        s.text(
            x,
            30,
            w,
            _round_int(self.type["caption"] * 1.25),
            kicker,
            font="mono",
            size=self.type["caption"],
            color="accent",
            weight=self.weights["label"],
            letter_spacing=2.0,
            line_height=1.2,
            role="masthead",
        )
        rule_y = int(self.layout["masthead_rule_y_px"])
        rule_gap = int(self.layout["masthead_rule_gap_px"])
        s.hline(
            x, rule_y, w, "ink", max(3.0, float(self.ctx.hairline_px) + 1.0), role="masthead-rule"
        )
        s.hline(x, rule_y + rule_gap, w, "ink", 1.0, role="masthead-rule")
        panel_w = self.ctx.col(int(self.layout["cover_panel_cols"]))
        gap = self.ctx.gutter
        title_w = w - panel_w - gap
        title_top = int(self.layout["cover_title_top_px"])
        max_title_h = 460.0
        size = self.fit(
            slide.title,
            title_w,
            max_title_h,
            self.type["cover_title"],
            self.type["section"],
            1.08,
        )
        title_h = self.fit_height(slide.title, title_w, size, 1.08, max_h=max_title_h)
        s.text(
            x,
            title_top,
            title_w,
            title_h,
            slide.title,
            font="display",
            size=size,
            color="ink",
            weight=self.weights["heading"],
            line_height=1.08,
            role="title",
        )
        cursor = title_top + title_h + self.dc(22)
        action_text = slide.action_title.strip()
        if action_text:
            max_h = 190.0
            a_size = self.fit(
                action_text,
                title_w,
                max_h,
                self.type["cover_sub"],
                self.type["body"],
                1.25,
            )
            a_h = self.fit_height(action_text, title_w, a_size, 1.25, max_h=max_h)
            s.text(
                x,
                cursor,
                title_w,
                a_h,
                action_text,
                font="display",
                size=a_size,
                color="ink",
                weight=self.weights["strong"],
                line_height=1.25,
                role="action-title",
            )
            cursor += a_h + self.dc(14)
        subtitle = slide.subtitle.strip()
        if subtitle and cursor < 900:
            sub_max_h = max(60.0, 930.0 - cursor)
            sub_size = self.fit(
                subtitle, title_w, sub_max_h, self.type["body"], self.type["footnote"], 1.4
            )
            sub_h = self.fit_height(subtitle, title_w, sub_size, 1.4, max_h=sub_max_h)
            s.text(
                x,
                cursor,
                title_w,
                sub_h,
                subtitle,
                font="body",
                size=sub_size,
                color="muted",
                weight=self.weights["body"],
                line_height=1.4,
                role="subtitle",
            )
        panel_x = x + w - panel_w
        panel_y = int(self.layout["cover_panel_top_px"])
        panel_h = int(self.layout["cover_panel_height_px"])
        panel_el = next((e for e in slide.elements if e.kind != "callout"), None)
        fallback = slide.action_title.strip() or slide.subtitle.strip()
        _draw_panel(
            self,
            s,
            panel_el,
            panel_x,
            panel_y,
            panel_w,
            panel_h,
            fill="accent",
            stroke=None,
            text_color="on_accent",
            label_color="on_accent",
            line_color="on_accent",
            default_label="THESIS",
            fallback_text=fallback,
            cover=True,
        )
        self.footer(s, slide, index, total)

    def layout_section(self, s: _SlideCanvas, slide: SlideSpec, index: int, total: int) -> None:
        x = self.ctx.mx
        w = self.ctx.content_w
        top = int(self.layout["section_top_px"])
        number = f"{index + 1:02d}"
        number_w = 380.0
        title_w = w - number_w - self.ctx.gutter * 2
        s.text(
            x,
            top - self.d(64),
            title_w,
            _round_int(self.type["caption"] * 1.3),
            self._kicker_text(slide),
            font="mono",
            size=self.type["caption"],
            color="accent",
            weight=self.weights["label"],
            letter_spacing=1.5,
            line_height=1.2,
            role="kicker",
        )
        max_h = 400.0
        size = self.fit(
            slide.title,
            title_w,
            max_h,
            self.type["section"],
            self.type["item_name"],
            1.12,
        )
        title_h = self.fit_height(slide.title, title_w, size, 1.12, max_h=max_h)
        s.text(
            x,
            top,
            title_w,
            title_h,
            slide.title,
            font="display",
            size=size,
            color="ink",
            weight=self.weights["heading"],
            line_height=1.12,
            role="title",
        )
        cursor = top + title_h + self.d(20)
        cursor = self._add_action_title(
            s, slide, x, cursor, title_w, font="display", max_size=self.type["cover_sub"]
        )
        if slide.action_title.strip():
            cursor += self.d(10)
        cursor = self._add_subtitle(s, slide, x, cursor, title_w * 0.9, max_size=self.type["body"])
        num_size = self.fit(
            number,
            number_w,
            self.type["stat"] * 1.05,
            self.type["stat"],
            self.type["section"],
            0.95,
            single_line=True,
        )
        num_x = x + w - number_w
        s.text(
            num_x,
            top,
            number_w,
            self.type["stat"] * 1.05,
            number,
            font="display",
            size=num_size,
            color="accent",
            weight=self.weights["display"],
            align="right",
            italic=True,
            line_height=1.0,
            role="section-number",
        )
        self.footer(s, slide, index, total)

    def layout_agenda(self, s: _SlideCanvas, slide: SlideSpec, index: int, total: int) -> None:
        content_top = self.header(s, slide, index, total)
        callout = next((e for e in slide.elements if e.kind == "callout"), None)
        elements = [e for e in slide.elements if e.kind != "callout"]
        band_top = int(self.layout["band_top_px"])
        if callout is not None:
            self.band(s, callout, band_top)
            content_bottom = band_top - self.d(24)
        else:
            content_bottom = int(self.layout["content_bottom_px"])
        list_el = next(
            (e for e in elements if e.kind in ("bullets", "cards", "kv", "timeline")), None
        )
        panel_el = next((e for e in elements if e is not list_el), None)
        if list_el is None:
            self.render_region(
                s,
                elements,
                self.ctx.mx,
                content_top,
                self.ctx.content_w,
                content_bottom - content_top,
            )
            self.footer(s, slide, index, total)
            return
        panel_w = self.ctx.col(int(self.layout["agenda_panel_cols"])) if panel_el is not None else 0
        gap = self.ctx.gutter if panel_el is not None else 0
        rows_w = self.ctx.content_w - panel_w - gap
        rows_h = max(1.0, content_bottom - content_top)
        entries: list[tuple[str, str]] = []
        if list_el.kind == "bullets":
            entries = [("", item) for item in list_el.items]
        else:
            entries = [(pair.label, pair.value) for pair in list_el.pairs]
        n = len(entries)
        row_h = rows_h / max(1, n)
        num_w = min(96.0, rows_w * 0.08)
        title_w = min(360.0, rows_w * 0.28) if any(lbl for lbl, _ in entries) else 0.0
        desc_x_off = num_w + self.d(16)
        desc_w = rows_w - desc_x_off - (title_w + self.d(16) if title_w else 0)
        for idx, (entry_label, body) in enumerate(entries):
            row_y = content_top + idx * row_h
            s.hline(
                self.ctx.mx,
                row_y,
                rows_w,
                "accent" if idx == 0 else "ink",
                max(3.0, float(self.ctx.hairline_px) + 1.0)
                if idx == 0
                else max(2.0, float(self.ctx.hairline_px)),
                role="agenda-rule",
            )
            pad_top = self.d(12)
            num_text = f"{idx + 1:02d}"
            num_size = self.fit(
                num_text,
                num_w,
                max(1.0, row_h - pad_top),
                self.type["item_name"],
                self.type["caption"],
                1.0,
                single_line=True,
            )
            s.text(
                self.ctx.mx,
                row_y + pad_top,
                num_w,
                max(1.0, row_h - pad_top),
                num_text,
                font="display",
                size=num_size,
                color="accent",
                weight=self.weights["display"],
                italic=True,
                line_height=1.05,
                role="agenda-number",
            )
            title_x = self.ctx.mx + num_w + self.d(16)
            if entry_label and title_w:
                t_size = self.fit(
                    entry_label,
                    title_w,
                    max(1.0, row_h - pad_top),
                    self.type["item_name"],
                    self.type["caption"],
                    1.18,
                )
                s.text(
                    title_x,
                    row_y + pad_top,
                    title_w,
                    max(1.0, row_h - pad_top),
                    entry_label,
                    font="display",
                    size=t_size,
                    color="ink",
                    weight=self.weights["heading"],
                    line_height=1.18,
                    role="agenda-title",
                )
            d_x = title_x + (title_w + self.d(16) if title_w else 0)
            if desc_w > 20 and body.strip():
                b_size = self.fit(
                    body,
                    desc_w,
                    max(1.0, row_h - pad_top),
                    self.type["body"],
                    self.type["footnote"],
                    1.35,
                )
                s.text(
                    d_x,
                    row_y + pad_top,
                    desc_w,
                    max(1.0, row_h - pad_top),
                    body,
                    font="body",
                    size=b_size,
                    color="muted" if entry_label else "ink",
                    weight=self.weights["body"],
                    line_height=1.35,
                    role="agenda-desc",
                )
        if panel_el is not None:
            _draw_panel(
                self,
                s,
                panel_el,
                self.ctx.mx + rows_w + gap,
                content_top,
                panel_w,
                rows_h,
                fill="accent",
                stroke=None,
                text_color="on_accent",
                label_color="on_accent",
                line_color="on_accent",
                default_label="KEY DECISIONS",
                numbered=True,
            )
        self.footer(s, slide, index, total)

    def el_bullets(
        self, s: _SlideCanvas, element: SlideElement, x: float, y: float, w: float, h: float
    ) -> None:
        y, h = self._with_caption(s, element, x, y, w, h)
        if element.title:
            y, h = self._reserve_element_heading(s, element, x, y, w, h, max_height=80.0)
        if element.text.strip():
            y, h = self._draw_intro(s, element, x, y, w, h)
        n = len(element.items)
        if n == 0:
            return
        if n > 12:
            col_gap = float(self.ctx.layout_gap("column_gap_px"))
            cols = 2
            col_w = (w - col_gap * (cols - 1)) / cols
            line_height = 1.32
            flow_gap = 6.0
            block_w = 46.0
            block_h = 40.0
            body_w = max(40.0, col_w - block_w - self.d(12) - 32.0)
            half = math.ceil(n / 2)
            column_items = [element.items[:half], element.items[half:]]
            sizes = (
                self.type["body"],
                34,
                32,
                30,
                28,
                self.type["footnote"],
            )
            size = self.type["footnote"]
            for candidate in sizes:
                col_heights = [0.0] * cols
                for ci, items in enumerate(column_items):
                    for item in items:
                        lines = _wrapped_line_count(item, body_w, candidate)
                        col_heights[ci] += lines * candidate * line_height + flow_gap
                if max(col_heights) - flow_gap <= h:
                    size = candidate
                    break
            num_size = self.type["footnote"]
            start_index = 0
            for ci, items in enumerate(column_items):
                cx = x + ci * (col_w + col_gap)
                top = 0.0
                for offset, item in enumerate(items):
                    idx = start_index + offset
                    lines = _wrapped_line_count(item, body_w, size)
                    item_h = lines * size * line_height
                    cy = y + top
                    s.shape(cx, cy, block_w, block_h, fill="accent", role="bullet-number-block")
                    s.text(
                        cx,
                        cy,
                        block_w,
                        block_h,
                        f"{idx + 1:02d}",
                        font="display",
                        size=num_size,
                        color="on_accent",
                        weight=self.weights["display"],
                        align="center",
                        valign="middle",
                        line_height=1.0,
                        role="bullet-number",
                    )
                    s.text(
                        cx + block_w + self.d(12),
                        cy,
                        body_w,
                        item_h,
                        item,
                        font="body",
                        size=size,
                        color="ink",
                        weight=self.weights["body"],
                        line_height=line_height,
                        role="bullet",
                    )
                    top += item_h + flow_gap
                start_index += len(items)
            return
        cols = 2 if n > 6 else 1
        rows = math.ceil(n / cols)
        col_gap = self.ctx.layout_gap("column_gap_px")
        col_w = (w - col_gap * (cols - 1)) / cols
        row_h = h / rows
        for idx, item in enumerate(element.items):
            col = idx // rows
            row = idx % rows
            cx = x + col * (col_w + col_gap)
            cy = y + row * row_h
            if row > 0:
                s.hline(cx, cy - self.d(4), col_w, "rule", 1.0, role="bullet-rule")
            num_w = min(64.0, col_w * 0.14)
            num_text = f"{idx + 1:02d}"
            num_size = self.fit(
                num_text,
                num_w,
                row_h * 0.8,
                self.type["item_name"],
                self.type["caption"],
                1.0,
                single_line=True,
            )
            s.text(
                cx,
                cy + self.d(4),
                num_w,
                max(1.0, row_h - self.d(8)),
                num_text,
                font="display",
                size=num_size,
                color="accent",
                weight=self.weights["display"],
                italic=True,
                line_height=1.05,
                role="bullet-number",
            )
            body_x = cx + num_w + self.d(14)
            body_w = max(40.0, col_w - num_w - self.d(14))
            body_h = max(1.0, row_h - self.d(8))
            b_size = self.fit(item, body_w, body_h, self.type["body"], self.type["footnote"], 1.4)
            s.text(
                body_x,
                cy + self.d(4),
                body_w,
                body_h,
                item,
                font="body",
                size=b_size,
                color="ink",
                weight=self.weights["body"],
                line_height=1.4,
                role="bullet",
            )

    def el_cards(
        self, s: _SlideCanvas, element: SlideElement, x: float, y: float, w: float, h: float
    ) -> None:
        y, h = self._with_caption(s, element, x, y, w, h)
        if element.title:
            y, h = self._reserve_element_heading(s, element, x, y, w, h, max_height=80.0)
        if element.text.strip():
            y, h = self._draw_intro(s, element, x, y, w, h)
        n = len(element.pairs)
        cols = min(int(self.layout["cards_columns"]), max(1, n))
        rows = math.ceil(n / cols)
        gap_x = self.ctx.layout_gap("column_gap_px")
        gap_y = self.ctx.layout_gap("row_gap_px")
        cell_w = (w - gap_x * (cols - 1)) / cols
        cell_h = (h - gap_y * (rows - 1)) / rows
        for idx, pair in enumerate(element.pairs):
            col = idx % cols
            row = idx // cols
            cx = x + col * (cell_w + gap_x)
            cy = y + row * (cell_h + gap_y)
            s.hline(
                cx,
                cy,
                cell_w,
                "accent" if idx == 0 else "ink",
                max(2.0, float(self.ctx.hairline_px)),
                role="card-rule",
            )
            pad_top = self.d(14)
            inner_w = cell_w
            title_size = self.fit(
                pair.label,
                inner_w,
                max(1.0, (cell_h - pad_top) * 0.42),
                self.type["item_name"],
                self.type["caption"],
                1.18,
            )
            title_h = self.fit_height(
                pair.label, inner_w, title_size, 1.18, max_h=(cell_h - pad_top) * 0.45
            )
            s.text(
                cx,
                cy + pad_top,
                inner_w,
                title_h,
                pair.label,
                font="display",
                size=title_size,
                color="ink",
                weight=self.weights["heading"],
                line_height=1.18,
                role="card-title",
            )
            body_top = cy + pad_top + title_h + self.d(6)
            body_h = max(1.0, cy + cell_h - body_top)
            if pair.note:
                note_size = self.type["footnote"]
                note_h = min(body_h * 0.3, self.est(pair.note, inner_w, note_size, 1.3) + 2)
                s.text(
                    cx,
                    cy + cell_h - note_h,
                    inner_w,
                    note_h,
                    pair.note,
                    font="mono",
                    size=note_size,
                    color="muted",
                    weight=self.weights["body"],
                    line_height=1.3,
                    role="card-note",
                )
                body_h = max(1.0, body_h - note_h - self.d(4))
            body_size = self.fit(
                pair.value, inner_w, body_h, self.type["body"], self.type["footnote"], 1.4
            )
            s.text(
                cx,
                body_top,
                inner_w,
                body_h,
                pair.value,
                font="body",
                size=body_size,
                color="muted",
                weight=self.weights["body"],
                line_height=1.4,
                role="card-body",
            )

    def el_kv(
        self, s: _SlideCanvas, element: SlideElement, x: float, y: float, w: float, h: float
    ) -> None:
        y, h = self._with_caption(s, element, x, y, w, h)
        if element.title:
            y, h = self._reserve_element_heading(s, element, x, y, w, h, max_height=72.0)
        n = len(element.pairs)
        row_h = h / max(1, n)
        for idx, pair in enumerate(element.pairs):
            row_y = y + idx * row_h
            if idx > 0:
                s.hline(x, row_y, w, "rule", 1.0, role="kv-rule")
            label_size = self.type["caption"]
            label_h = label_size * 1.25
            s.text(
                x,
                row_y + self.d(6),
                w,
                label_h,
                pair.label,
                font="mono",
                size=label_size,
                color="accent",
                weight=self.weights["label"],
                line_height=1.2,
                role="kv-label",
            )
            value_top = row_y + self.d(6) + label_h + self.d(4)
            value_avail = max(1.0, row_y + row_h - value_top - self.d(4))
            note_h = 0.0
            if pair.note:
                note_h = min(
                    value_avail * 0.35,
                    self.est(pair.note, w, self.type["footnote"], 1.3) + 2,
                )
            value_h = max(1.0, value_avail - note_h - (self.d(4) if pair.note else 0))
            value_size = self.fit(
                pair.value, w, value_h, self.type["body"], self.type["footnote"], 1.35
            )
            value_actual = min(
                value_h, self.fit_height(pair.value, w, value_size, 1.35, max_h=value_h)
            )
            s.text(
                x,
                value_top,
                w,
                value_actual,
                pair.value,
                font="body",
                size=value_size,
                color="ink",
                weight=self.weights["strong"],
                line_height=1.35,
                role="kv-value",
            )
            if pair.note:
                s.text(
                    x,
                    value_top + value_actual + self.d(4),
                    w,
                    note_h,
                    pair.note,
                    font="mono",
                    size=self.type["footnote"],
                    color="muted",
                    weight=self.weights["body"],
                    line_height=1.3,
                    role="kv-note",
                )

    def el_stat(
        self, s: _SlideCanvas, element: SlideElement, x: float, y: float, w: float, h: float
    ) -> None:
        y, h = self._with_caption(s, element, x, y, w, h)
        if element.title:
            y, h = self._reserve_element_heading(s, element, x, y, w, h, max_height=80.0)
        if element.text.strip():
            note_h = min(h * 0.22, self.type["body"] * 2.0)
            note_size = self.fit(
                element.text, w, note_h, self.type["body"], self.type["footnote"], 1.35
            )
            note_h = min(
                note_h,
                max(self.type["footnote"] * 1.3, self.est(element.text, w, note_size, 1.35) + 2),
            )
            s.text(
                x,
                y + h - note_h,
                w,
                note_h,
                element.text,
                font="body",
                size=note_size,
                color="muted",
                weight=self.weights["body"],
                line_height=1.35,
                role="stat-context",
            )
            h = max(1.0, h - note_h - self.d(10))
        n = len(element.pairs)
        cols = min(int(self.layout["stat_columns"]), max(1, n))
        rows = math.ceil(n / cols)
        gap_x = self.ctx.layout_gap("column_gap_px")
        gap_y = self.ctx.layout_gap("row_gap_px")
        cell_w = (w - gap_x * (cols - 1)) / cols
        cell_h = (h - gap_y * (rows - 1)) / rows
        for idx, pair in enumerate(element.pairs):
            col = idx % cols
            row = idx // cols
            cx = x + col * (cell_w + gap_x)
            cy = y + row * (cell_h + gap_y)
            if col > 0:
                s.vline(cx - gap_x / 2.0, cy, cell_h, "rule", 1.0, role="stat-divider")
            value_h = max(1.0, cell_h * 0.56)
            value_size = self.fit(
                pair.value,
                cell_w,
                value_h,
                self.type["stat"],
                self.type["item_name"],
                0.98,
                single_line=True,
            )
            s.text(
                cx,
                cy,
                cell_w,
                value_h,
                pair.value,
                font="display",
                size=value_size,
                color="accent" if idx % 2 == 1 else "ink",
                weight=self.weights["display"],
                line_height=1.0,
                role="stat-value",
            )
            label_top = cy + value_h + self.d(6)
            label_h = min(
                max(self.type["body"] * 1.25, cell_h * 0.2),
                max(1.0, cy + cell_h - label_top) * (0.62 if pair.note else 1.0),
            )
            label_size = self.fit(
                pair.label, cell_w, label_h, self.type["body"], self.type["footnote"], 1.3
            )
            s.text(
                cx,
                label_top,
                cell_w,
                label_h,
                pair.label,
                font="body",
                size=label_size,
                color="ink",
                weight=self.weights["strong"],
                line_height=1.3,
                role="stat-label",
            )
            if pair.note:
                note_top = label_top + label_h + self.d(4)
                note_h = max(1.0, cy + cell_h - note_top)
                n_size = self.fit(
                    pair.note, cell_w, note_h, self.type["footnote"], self.type["footnote"], 1.3
                )
                s.text(
                    cx,
                    note_top,
                    cell_w,
                    note_h,
                    pair.note,
                    font="mono",
                    size=n_size,
                    color="muted",
                    weight=self.weights["body"],
                    line_height=1.3,
                    role="stat-note",
                )

    def _timeline_cell(
        self,
        s: _SlideCanvas,
        pair: LabelValue,
        index: int,
        x: float,
        y: float,
        w: float,
        h: float,
    ) -> None:
        s.hline(
            x,
            y,
            w,
            "accent" if index == 0 else "ink",
            max(3.0, float(self.ctx.hairline_px) + 1.0)
            if index == 0
            else max(2.0, float(self.ctx.hairline_px)),
            role="timeline-rule",
        )
        pad_top = self.d(12)
        label_h = min(max(self.type["item_name"] * 1.15, h * 0.28), h - pad_top)
        label_size = self.fit(
            pair.label,
            w,
            label_h,
            self.type["item_name"],
            self.type["caption"],
            1.12,
        )
        s.text(
            x,
            y + pad_top,
            w,
            label_h,
            pair.label,
            font="display",
            size=label_size,
            color="accent",
            weight=self.weights["strong"],
            italic=True,
            line_height=1.12,
            role="timeline-time",
        )
        body_top = y + pad_top + label_h + self.d(6)
        body_h = max(1.0, y + h - body_top)
        if pair.note:
            note_size = self.type["footnote"]
            note_h = min(body_h * 0.3, self.est(pair.note, w, note_size, 1.3) + 2)
            s.text(
                x,
                y + h - note_h,
                w,
                note_h,
                pair.note,
                font="mono",
                size=note_size,
                color="muted",
                weight=self.weights["body"],
                line_height=1.3,
                role="timeline-note",
            )
            body_h = max(1.0, body_h - note_h - self.d(4))
        body_size = self.fit(pair.value, w, body_h, self.type["body"], self.type["footnote"], 1.4)
        s.text(
            x,
            body_top,
            w,
            body_h,
            pair.value,
            font="body",
            size=body_size,
            color="ink",
            weight=self.weights["body"],
            line_height=1.4,
            role="timeline-value",
        )

    def el_quote(
        self, s: _SlideCanvas, element: SlideElement, x: float, y: float, w: float, h: float
    ) -> None:
        top = y
        if element.title.strip():
            label_size = self.type["caption"]
            label_h = label_size * 1.3
            s.text(
                x,
                top,
                w,
                label_h,
                element.title,
                font="mono",
                size=label_size,
                color="accent",
                weight=self.weights["label"],
                letter_spacing=1.2,
                line_height=1.2,
                role="quote-label",
            )
            top += label_h + self.d(10)
        attr = element.caption.strip()
        attr_h = 0.0
        if attr:
            attr_h = min(
                self.type["caption"] * 2.2, self.est(attr, w, self.type["caption"], 1.3) + 2
            )
        rules_gap = self.d(8)
        rule_block = self.ctx.hairline_px + rules_gap
        quote_top = top + rule_block
        quote_bottom = y + h - (attr_h + self.d(18) if attr else 0) - rule_block
        quote_h = max(1.0, quote_bottom - quote_top)
        s.hline(x, top, w, "ink", max(2.0, float(self.ctx.hairline_px)), role="quote-rule")
        s.hline(x, top + rules_gap, w, "ink", 1.0, role="quote-rule")
        size = self.fit(
            element.text,
            w,
            quote_h,
            self.type["section"],
            self.type["item_name"],
            1.2,
        )
        s.text(
            x,
            quote_top,
            w,
            quote_h,
            element.text,
            font="display",
            size=size,
            color="ink",
            weight=self.weights["heading"],
            valign="middle",
            line_height=1.2,
            role="quote-text",
        )
        s.hline(x, quote_bottom, w, "ink", max(2.0, float(self.ctx.hairline_px)), role="quote-rule")
        s.hline(x, quote_bottom + rules_gap, w, "ink", 1.0, role="quote-rule")
        if attr:
            s.text(
                x,
                y + h - attr_h,
                w,
                attr_h,
                attr,
                font="mono",
                size=self.type["caption"],
                color="accent",
                weight=self.weights["label"],
                line_height=1.3,
                role="quote-attribution",
            )


# ---------------------------------------------------------------------------
# B · Swiss (瑞士网格)
# ---------------------------------------------------------------------------


class _SwissStyle(_BaseStyle):
    style_id = "swiss"
    chart_orientation = "vertical"
    chart_axis_color = "ink"

    def chrome(self, s: _SlideCanvas, slide: SlideSpec, index: int, total: int) -> None:
        rule_h = int(self.layout["top_rule_height_px"])
        if rule_h > 0:
            s.hline(
                self.ctx.mx,
                int(self.layout["top_rule_y_px"]),
                self.ctx.content_w,
                "ink",
                float(rule_h),
                role="grid-rule",
            )

    def _page_number(
        self, s: _SlideCanvas, index: int, total: int, *, y: int, color: str = "ink"
    ) -> None:
        page_w = int(self.layout["page_number_width_px"])
        number = f"{index + 1:02d} / {total:02d}"
        size = self.fit(
            number,
            page_w,
            self.type["item_name"] * 1.2,
            self.type["item_name"],
            self.type["caption"],
            1.1,
            single_line=True,
        )
        s.text(
            self.ctx.mx + self.ctx.content_w - page_w,
            y,
            page_w,
            _round_int(self.type["item_name"] * 1.2),
            number,
            font="display",
            size=size,
            color=color,
            weight=self.weights["heading"],
            align="right",
            line_height=1.1,
            role="page-number",
        )

    def header(self, s: _SlideCanvas, slide: SlideSpec, index: int, total: int) -> int:
        x = self.ctx.mx
        y = int(self.layout["header_top_px"])
        w = self.ctx.content_w
        page_top_right = bool(self.layout["page_number_top_right"])
        page_w = int(self.layout["page_number_width_px"]) if page_top_right else 0
        title_w = w - page_w - (self.ctx.gutter if page_top_right else 0)
        y = self._add_kicker(s, slide, x, y, title_w, color="accent") + self.d(12)
        if page_top_right:
            self._page_number(s, index, total, y=int(self.layout["header_top_px"]) - self.d(8))
        y = self._add_title_block(
            s,
            slide,
            x,
            y,
            title_w,
            color="ink",
            max_size=self.type["page_title"],
            line_height=1.05,
        )
        y += self.d(12)
        y = self._add_action_title(
            s,
            slide,
            x,
            y,
            title_w * 0.9,
            color="ink",
            font="display",
            max_size=self.type["item_name"],
        )
        if slide.action_title.strip():
            y += self.d(8)
        y = self._add_subtitle(s, slide, x, y, title_w * 0.86, color="muted")
        return y + self.d(20)

    def footer(self, s: _SlideCanvas, slide: SlideSpec, index: int, total: int) -> None:
        footer_y = int(self.layout["footer_y_px"])
        s.text(
            self.ctx.mx,
            footer_y,
            self.ctx.content_w,
            _round_int(self.type["caption"] * 1.3),
            self._footer_label(),
            font="mono",
            size=self.type["caption"],
            color="muted",
            weight=self.weights["body"],
            line_height=1.2,
            role="footer",
        )

    def band(self, s: _SlideCanvas, element: SlideElement, band_top: int) -> None:
        height = int(self.layout["band_height_px"])
        x = self.ctx.mx
        w = self.ctx.content_w
        s.shape(x, band_top, w, height, fill="accent", role="callout-band")
        pad = self.d(30)
        label_w = min(220.0, w * 0.16)
        label = element.title.strip() or "TAKEAWAY"
        s.text(
            x + pad,
            band_top + pad,
            label_w,
            height - 2 * pad,
            label,
            font="mono",
            size=self.type["caption"],
            color="on_accent",
            weight=self.weights["label"],
            letter_spacing=1.0,
            valign="middle",
            line_height=1.25,
            role="callout-label",
        )
        text_x = x + pad + label_w + self.d(16)
        text_w = max(60.0, w - (text_x - x) - pad)
        text_h = height - 2 * pad
        size = self.fit(
            element.text,
            text_w,
            text_h,
            self.type["item_name"],
            self.type["body"],
            1.25,
        )
        s.text(
            text_x,
            band_top + pad,
            text_w,
            text_h,
            element.text,
            font="display",
            size=size,
            color="on_accent",
            weight=self.weights["heading"],
            valign="middle",
            line_height=1.25,
            role="callout",
        )

    def layout_cover(self, s: _SlideCanvas, slide: SlideSpec, index: int, total: int) -> None:
        x = self.ctx.mx
        w = self.ctx.content_w
        self._page_number(s, index, total, y=self.d(70), color="ink")
        panel_w = self.ctx.col(int(self.layout["cover_panel_cols"]))
        gap = self.ctx.gutter
        title_w = w - panel_w - gap
        kicker = self._kicker_text(slide)
        kicker_y = self.d(92)
        s.text(
            x,
            kicker_y,
            title_w,
            _round_int(self.type["caption"] * 1.25),
            kicker,
            font="mono",
            size=self.type["caption"],
            color="accent",
            weight=self.weights["label"],
            letter_spacing=2.0,
            line_height=1.2,
            role="masthead",
        )
        title_top = int(self.layout["cover_title_top_px"])
        max_h = 430.0
        size = self.fit(
            slide.title,
            title_w,
            max_h,
            self.type["cover_title"],
            self.type["section"],
            1.02,
        )
        title_h = self.fit_height(slide.title, title_w, size, 1.02, max_h=max_h)
        s.text(
            x,
            title_top,
            title_w,
            title_h,
            slide.title,
            font="display",
            size=size,
            color="ink",
            weight=self.weights["heading"],
            line_height=1.02,
            role="title",
        )
        cursor = title_top + title_h + self.dc(22)
        action_text = slide.action_title.strip()
        if action_text:
            a_max_h = 150.0
            a_size = self.fit(
                action_text,
                title_w,
                a_max_h,
                self.type["cover_sub"],
                self.type["body"],
                1.22,
            )
            a_h = self.fit_height(action_text, title_w, a_size, 1.22, max_h=a_max_h)
            s.text(
                x,
                cursor,
                title_w,
                a_h,
                action_text,
                font="display",
                size=a_size,
                color="ink",
                weight=self.weights["strong"],
                line_height=1.22,
                role="action-title",
            )
            cursor += a_h + self.dc(12)
        subtitle = slide.subtitle.strip()
        if subtitle and cursor < 900:
            sub_max_h = max(56.0, 930.0 - cursor)
            sub_size = self.fit(
                subtitle, title_w, sub_max_h, self.type["body"], self.type["footnote"], 1.4
            )
            sub_h = self.fit_height(subtitle, title_w, sub_size, 1.4, max_h=sub_max_h)
            s.text(
                x,
                cursor,
                title_w,
                sub_h,
                subtitle,
                font="body",
                size=sub_size,
                color="muted",
                weight=self.weights["body"],
                line_height=1.4,
                role="subtitle",
            )
        panel_x = x + w - panel_w
        panel_y = int(self.layout["cover_panel_top_px"])
        panel_h = int(self.layout["cover_panel_height_px"])
        panel_el = next((e for e in slide.elements if e.kind != "callout"), None)
        fallback = slide.action_title.strip() or slide.subtitle.strip()
        _draw_panel(
            self,
            s,
            panel_el,
            panel_x,
            panel_y,
            panel_w,
            panel_h,
            fill="accent",
            stroke=None,
            text_color="on_accent",
            label_color="on_accent",
            line_color="on_accent",
            default_label="SYSTEM SUMMARY",
            fallback_text=fallback,
            numbered=True,
            cover=True,
        )
        self.footer(s, slide, index, total)

    def layout_section(self, s: _SlideCanvas, slide: SlideSpec, index: int, total: int) -> None:
        x = self.ctx.mx
        w = self.ctx.content_w
        top = int(self.layout["section_top_px"])
        s.text(
            x,
            self.d(75),
            w,
            _round_int(self.type["caption"] * 1.3),
            self._kicker_text(slide),
            font="mono",
            size=self.type["caption"],
            color="accent",
            weight=self.weights["label"],
            letter_spacing=1.5,
            line_height=1.2,
            role="kicker",
        )
        number = f"{index + 1:02d}"
        content_bottom = int(self.layout["content_bottom_px"])
        panel_w = min(700.0, w * 0.38)
        panel_gap = self.d(56)
        panel_h = min(600.0, max(420.0, float(content_bottom - top - 120)))
        panel_x = x + w - panel_w
        panel_y = float(top)
        s.shape(panel_x, panel_y, panel_w, panel_h, fill="accent", role="section-panel")
        pad = self.d(40)
        num_size = self.fit(
            number,
            max(40.0, panel_w - 2 * pad),
            max(40.0, panel_h - 2 * pad),
            self.type["stat"],
            self.type["section"],
            0.95,
            single_line=True,
        )
        s.text(
            panel_x + pad,
            panel_y + pad,
            max(40.0, panel_w - 2 * pad),
            max(40.0, panel_h - 2 * pad),
            number,
            font="display",
            size=num_size,
            color="on_accent",
            weight=self.weights["heading"],
            align="center",
            valign="middle",
            line_height=0.95,
            role="section-number",
        )
        title_w = max(120.0, w - panel_w - panel_gap)
        max_h = min(260.0, panel_h - 40.0)
        single_size = self.fit(
            slide.title,
            title_w,
            max_h,
            self.type["cover_title"],
            self.type["caption"],
            1.05,
            single_line=True,
        )
        widest_line = max(
            (_line_width_px(line, float(single_size)) for line in slide.title.split("\n")),
            default=0.0,
        )
        single_fits = (
            widest_line <= title_w * 0.94 and single_size * 1.05 <= max_h * 0.98
        )
        if single_fits:
            size = single_size
        else:
            size = self.fit(
                slide.title,
                title_w,
                max_h,
                self.type["cover_title"],
                self.type["caption"],
                1.05,
            )
        title_h = self.fit_height(slide.title, title_w, size, 1.05, max_h=max_h)
        cursor: float = panel_y + max(0.0, (panel_h - title_h) / 2 - self.d(10))
        s.text(
            x,
            cursor,
            title_w,
            title_h,
            slide.title,
            font="display",
            size=size,
            color="ink",
            weight=self.weights["heading"],
            line_height=1.05,
            role="title",
        )
        cursor += title_h + self.d(16)
        if slide.action_title.strip() and cursor < panel_y + panel_h - 40:
            cursor = self._add_action_title(
                s, slide, x, cursor, title_w, font="display", max_size=self.type["item_name"]
            )
            if cursor < panel_y + panel_h - 20:
                cursor += self.d(8)
        if slide.subtitle.strip() and cursor < panel_y + panel_h - 30:
            self._add_subtitle(
                s,
                slide,
                x,
                cursor,
                title_w * 0.94,
                max_size=self.type["body"],
            )
        self.footer(s, slide, index, total)

    def layout_agenda(self, s: _SlideCanvas, slide: SlideSpec, index: int, total: int) -> None:
        content_top = self.header(s, slide, index, total)
        callout = next((e for e in slide.elements if e.kind == "callout"), None)
        elements = [e for e in slide.elements if e.kind != "callout"]
        band_top = int(self.layout["band_top_px"])
        if callout is not None:
            self.band(s, callout, band_top)
            content_bottom = band_top - self.d(24)
        else:
            content_bottom = int(self.layout["content_bottom_px"])
        list_el = next(
            (e for e in elements if e.kind in ("bullets", "cards", "kv", "timeline")), None
        )
        panel_el = next((e for e in elements if e is not list_el), None)
        if list_el is None:
            self.render_region(
                s,
                elements,
                self.ctx.mx,
                content_top,
                self.ctx.content_w,
                content_bottom - content_top,
            )
            self.footer(s, slide, index, total)
            return
        panel_w = self.ctx.col(int(self.layout["agenda_panel_cols"])) if panel_el is not None else 0
        gap = self.ctx.gutter if panel_el is not None else 0
        rows_w = self.ctx.content_w - panel_w - gap
        rows_h = max(1.0, content_bottom - content_top)
        if list_el.kind == "bullets":
            entries = [("", item) for item in list_el.items]
        else:
            entries = [(pair.label, pair.value) for pair in list_el.pairs]
        n = len(entries)
        row_h = rows_h / max(1, n)
        num_w = min(120.0, rows_w * 0.085)
        title_w = min(360.0, rows_w * 0.3) if any(lbl for lbl, _ in entries) else 0.0
        for idx, (entry_label, body) in enumerate(entries):
            row_y = content_top + idx * row_h
            s.hline(
                self.ctx.mx,
                row_y,
                rows_w,
                "accent" if idx == 0 else "ink",
                max(3.0, float(self.ctx.hairline_px) + 1.0),
                role="agenda-rule",
            )
            pad_top = self.d(8)
            num_text = f"{idx + 1:02d}"
            num_size = self.fit(
                num_text,
                num_w,
                max(1.0, row_h - pad_top),
                self.type["page_title"],
                self.type["caption"],
                1.0,
                single_line=True,
            )
            s.text(
                self.ctx.mx,
                row_y + pad_top,
                num_w,
                max(1.0, row_h - pad_top),
                num_text,
                font="display",
                size=num_size,
                color="accent",
                weight=self.weights["heading"],
                line_height=1.05,
                role="agenda-number",
            )
            title_x = self.ctx.mx + num_w + self.d(16)
            if entry_label and title_w:
                t_size = self.fit(
                    entry_label,
                    title_w,
                    max(1.0, row_h - pad_top),
                    self.type["item_name"],
                    self.type["caption"],
                    1.16,
                )
                s.text(
                    title_x,
                    row_y + pad_top,
                    title_w,
                    max(1.0, row_h - pad_top),
                    entry_label,
                    font="display",
                    size=t_size,
                    color="ink",
                    weight=self.weights["heading"],
                    line_height=1.16,
                    role="agenda-title",
                )
            d_x = title_x + (title_w + self.d(16) if title_w else 0)
            d_w = max(40.0, rows_w - (d_x - self.ctx.mx))
            if d_w > 20 and body.strip():
                b_size = self.fit(
                    body,
                    d_w,
                    max(1.0, row_h - pad_top),
                    self.type["page_title"],
                    self.type["footnote"],
                    1.15,
                )
                s.text(
                    d_x,
                    row_y + pad_top,
                    d_w,
                    max(1.0, row_h - pad_top),
                    body,
                    font="body",
                    size=b_size,
                    color="muted" if entry_label else "ink",
                    weight=self.weights["body"],
                    line_height=1.15,
                    role="agenda-desc",
                )
        if panel_el is not None:
            _draw_panel(
                self,
                s,
                panel_el,
                self.ctx.mx + rows_w + gap,
                content_top,
                panel_w,
                rows_h,
                fill="panel",
                stroke=None,
                text_color="on_accent",
                label_color="on_accent",
                line_color="on_accent",
                default_label="KEY DECISIONS",
                numbered=True,
            )
        self.footer(s, slide, index, total)

    def el_bullets(
        self, s: _SlideCanvas, element: SlideElement, x: float, y: float, w: float, h: float
    ) -> None:
        y, h = self._with_caption(s, element, x, y, w, h)
        if element.title:
            y, h = self._reserve_element_heading(s, element, x, y, w, h, max_height=80.0)
        if element.text.strip():
            y, h = self._draw_intro(s, element, x, y, w, h)
        n = len(element.items)
        if n == 0:
            return
        gap_x = float(self.ctx.layout_gap("column_gap_px"))
        gap_y = float(self.ctx.layout_gap("row_gap_px"))
        if n <= 6:
            row_h = h / n
            num_w = min(160.0, max(112.0, w * 0.09))
            num_gap = self.d(14)
            body_w = max(80.0, w - num_w - num_gap)
            pad = self.d(20)
            inner_h = max(24.0, row_h - 2 * pad)
            line_height = 1.3
            min_px = self.type["footnote"]
            max_px = self.type["page_title"]
            multi_wrap_w = body_w * 0.92
            rows_layout: list[tuple[int, float]] = []
            rows_fit = True
            for item in element.items:
                single_size = self.fit(
                    item,
                    body_w,
                    inner_h,
                    max_px,
                    min_px,
                    line_height,
                    single_line=True,
                )
                widest = max(
                    (_line_width_px(line, float(single_size)) for line in item.split("\n")),
                    default=0.0,
                )
                single_ok = (
                    widest <= body_w * 0.94 and single_size * line_height <= inner_h * 0.98
                )
                if single_ok:
                    b_size = single_size
                    needed = self.fit_height(item, body_w, b_size, line_height)
                    if needed > inner_h:
                        rows_fit = False
                        break
                    body_h = needed
                else:
                    b_size = self.fit(
                        item,
                        multi_wrap_w,
                        inner_h,
                        max_px,
                        min_px,
                        line_height,
                    )
                    needed = self.fit_height(item, multi_wrap_w, b_size, line_height)
                    if needed > inner_h:
                        rows_fit = False
                        break
                    body_h = needed
                rows_layout.append((b_size, body_h))
            if rows_fit:
                for idx, item in enumerate(element.items):
                    b_size, body_h = rows_layout[idx]
                    row_y = y + idx * row_h
                    s.hline(
                        x,
                        row_y,
                        w,
                        "accent" if idx == 0 else "ink",
                        max(3.0, float(self.ctx.hairline_px) + 1.0),
                        role="point-rule",
                    )
                    num = f"{idx + 1:02d}"
                    num_size = self.fit(
                        num,
                        num_w,
                        inner_h,
                        self.type["page_title"],
                        self.type["caption"],
                        1.0,
                        single_line=True,
                    )
                    block_y = row_y + pad
                    s.shape(
                        x,
                        block_y,
                        num_w,
                        inner_h,
                        fill="accent",
                        role="point-number-block",
                    )
                    s.text(
                        x,
                        block_y,
                        num_w,
                        inner_h,
                        num,
                        font="display",
                        size=num_size,
                        color="on_accent",
                        weight=self.weights["heading"],
                        align="center",
                        valign="middle",
                        line_height=1.05,
                        role="point-number",
                    )
                    body_y = row_y + max(pad, (row_h - body_h) / 2)
                    s.text(
                        x + num_w + num_gap,
                        body_y,
                        body_w,
                        body_h,
                        item,
                        font="body",
                        size=b_size,
                        color="ink",
                        weight=self.weights["body"],
                        line_height=line_height,
                        role="point",
                    )
                return
        if n <= 12:
            cols = 2 if n in (2, 4) else min(int(self.layout["bullets_columns"]), n)
            rows = math.ceil(n / cols)
            cell_w = (w - gap_x * (cols - 1)) / cols
            cell_h = (h - gap_y * (rows - 1)) / rows
            max_px = self.type["body"]
            for idx, item in enumerate(element.items):
                col = idx % cols
                row = idx // cols
                cx = x + col * (cell_w + gap_x)
                cy = y + row * (cell_h + gap_y)
                s.hline(
                    cx,
                    cy,
                    cell_w,
                    "accent" if idx == 0 else "ink",
                    max(3.0, float(self.ctx.hairline_px)),
                    role="point-rule",
                )
                pad_top = self.d(12)
                num = f"{idx + 1:02d}"
                num_h = _round_int(self.type["caption"] * 1.25)
                s.text(
                    cx,
                    cy + pad_top,
                    cell_w,
                    num_h,
                    num,
                    font="mono",
                    size=self.type["caption"],
                    color="accent",
                    weight=self.weights["label"],
                    letter_spacing=1.0,
                    line_height=1.2,
                    role="point-number",
                )
                body_top = cy + pad_top + num_h + self.d(8)
                body_h = max(1.0, cy + cell_h - body_top)
                b_size = self.fit(item, cell_w, body_h, max_px, self.type["footnote"], 1.4)
                s.text(
                    cx,
                    body_top,
                    cell_w,
                    body_h,
                    item,
                    font="body",
                    size=b_size,
                    color="ink",
                    weight=self.weights["body"],
                    line_height=1.4,
                    role="point",
                )
            return
        num_w = 42.0
        num_gap = self.d(24)
        flow_gap = self.d(12)
        line_height = 1.35
        top_pad = self.d(14)
        avail_h = max(40.0, h - top_pad)
        sizes = (self.type["body"], 34, 32, 30, 28, self.type["footnote"])
        chosen: tuple[int, int, float] | None = None
        for cols in (3, 4, 5):
            if cols > n:
                continue
            col_w = (w - gap_x * (cols - 1)) / cols
            body_w = max(40.0, col_w - num_w - num_gap)
            for size in sizes:
                heights = [0.0] * cols
                for item in element.items:
                    ci = min(range(cols), key=lambda c: heights[c])
                    lines = _wrapped_line_count(item, body_w, size)
                    heights[ci] += lines * size * line_height + flow_gap
                if max(heights) - flow_gap <= avail_h:
                    chosen = (cols, size, col_w)
                    break
            if chosen is not None:
                break
        if chosen is None:
            cols = min(5, n)
            size = self.type["footnote"]
            col_w = (w - gap_x * (cols - 1)) / cols
            chosen = (cols, size, col_w)
        cols, size, col_w = chosen
        body_w = max(40.0, col_w - num_w - num_gap)
        num_size = min(self.type["caption"], max(self.type["footnote"], int(size * 0.8)))
        placements: list[tuple[int, int, float, float]] = []
        col_heights = [0.0] * cols
        for idx, item in enumerate(element.items):
            ci = min(range(cols), key=lambda c: col_heights[c])
            top = col_heights[ci]
            lines = _wrapped_line_count(item, body_w, size)
            item_h = lines * size * line_height
            col_heights[ci] += item_h + flow_gap
            placements.append((idx, ci, top, item_h))
        rule_color = "ink"
        rule_w = max(2.0, float(self.ctx.hairline_px))
        for ci in range(cols):
            cx = x + ci * (col_w + gap_x)
            role = "point-rule"
            s.hline(cx, y, col_w, "accent" if ci == 0 else rule_color, rule_w, role=role)
        for ci in range(1, cols):
            vx = x + ci * (col_w + gap_x) - gap_x / 2.0
            s.vline(
                vx,
                y,
                min(h, top_pad + max(col_heights)),
                rule_color,
                rule_w,
                role="column-rule",
            )
        for idx, ci, top, item_h in placements:
            item = element.items[idx]
            cx = x + ci * (col_w + gap_x)
            cy = y + top_pad + top
            num = f"{idx + 1:02d}"
            s.text(
                cx,
                cy,
                num_w,
                max(1.0, min(item_h, num_size * 1.3)),
                num,
                font="mono",
                size=num_size,
                color="accent",
                weight=self.weights["label"],
                letter_spacing=0.5,
                line_height=1.2,
                role="point-number",
            )
            s.text(
                cx + num_w + num_gap,
                cy,
                body_w,
                item_h,
                item,
                font="body",
                size=size,
                color="ink",
                weight=self.weights["body"],
                line_height=line_height,
                role="point",
            )

    def el_cards(
        self, s: _SlideCanvas, element: SlideElement, x: float, y: float, w: float, h: float
    ) -> None:
        y, h = self._with_caption(s, element, x, y, w, h)
        if element.title:
            y, h = self._reserve_element_heading(s, element, x, y, w, h, max_height=80.0)
        if element.text.strip():
            y, h = self._draw_intro(s, element, x, y, w, h)
        n = len(element.pairs)
        cols = min(int(self.layout["cards_columns"]), max(1, n))
        rows = math.ceil(n / cols)
        gap_x = self.ctx.layout_gap("column_gap_px")
        gap_y = self.ctx.layout_gap("row_gap_px")
        cell_w = (w - gap_x * (cols - 1)) / cols
        cell_h = (h - gap_y * (rows - 1)) / rows
        pad = self.d(18)
        for idx, pair in enumerate(element.pairs):
            col = idx % cols
            row = idx // cols
            cx = x + col * (cell_w + gap_x)
            cy = y + row * (cell_h + gap_y)
            s.shape(cx, cy, cell_w, cell_h, fill="surface", role="card-panel")
            s.hline(
                cx,
                cy,
                cell_w,
                "accent" if idx == 0 else "ink",
                max(4.0, float(self.ctx.hairline_px) + 1.0)
                if idx == 0
                else max(3.0, float(self.ctx.hairline_px)),
                role="card-rule",
            )
            inner_x = cx + pad
            inner_y = cy + pad + self.d(6)
            inner_w = max(40.0, cell_w - 2 * pad)
            inner_h = max(1.0, cy + cell_h - inner_y - pad)
            title_size = self.fit(
                pair.label,
                inner_w,
                inner_h * 0.36,
                self.type["item_name"],
                self.type["caption"],
                1.16,
            )
            title_h = self.fit_height(pair.label, inner_w, title_size, 1.16, max_h=inner_h * 0.4)
            s.text(
                inner_x,
                inner_y,
                inner_w,
                title_h,
                pair.label,
                font="display",
                size=title_size,
                color="ink",
                weight=self.weights["heading"],
                line_height=1.16,
                role="card-title",
            )
            body_top = inner_y + title_h + self.d(8)
            body_h = max(1.0, inner_y + inner_h - body_top)
            if pair.note:
                note_size = self.type["footnote"]
                note_h = min(body_h * 0.3, self.est(pair.note, inner_w, note_size, 1.3) + 2)
                s.text(
                    inner_x,
                    inner_y + inner_h - note_h,
                    inner_w,
                    note_h,
                    pair.note,
                    font="mono",
                    size=note_size,
                    color="muted",
                    weight=self.weights["body"],
                    line_height=1.3,
                    role="card-note",
                )
                body_h = max(1.0, body_h - note_h - self.d(4))
            body_size = self.fit(
                pair.value, inner_w, body_h, self.type["body"], self.type["footnote"], 1.4
            )
            s.text(
                inner_x,
                body_top,
                inner_w,
                body_h,
                pair.value,
                font="body",
                size=body_size,
                color="muted",
                weight=self.weights["body"],
                line_height=1.4,
                role="card-body",
            )

    def el_kv(
        self, s: _SlideCanvas, element: SlideElement, x: float, y: float, w: float, h: float
    ) -> None:
        y, h = self._with_caption(s, element, x, y, w, h)
        if element.title:
            y, h = self._reserve_element_heading(s, element, x, y, w, h, max_height=72.0)
        n = len(element.pairs)
        row_h = h / max(1, n)
        for idx, pair in enumerate(element.pairs):
            row_y = y + idx * row_h
            if idx > 0:
                s.hline(x, row_y, w, "rule", 1.0, role="kv-rule")
            label_size = self.type["caption"]
            label_h = label_size * 1.25
            s.text(
                x,
                row_y + self.d(6),
                w,
                label_h,
                pair.label,
                font="mono",
                size=label_size,
                color="muted",
                weight=self.weights["label"],
                line_height=1.2,
                role="kv-label",
            )
            value_top = row_y + self.d(6) + label_h + self.d(2)
            value_avail = max(1.0, row_y + row_h - value_top - self.d(4))
            note_h = 0.0
            if pair.note:
                note_h = min(
                    value_avail * 0.3,
                    self.est(pair.note, w, self.type["footnote"], 1.3) + 2,
                )
            value_h = max(1.0, value_avail - note_h - (self.d(4) if pair.note else 0))
            value_size = self.fit(
                pair.value,
                w,
                value_h,
                self.type["item_name"],
                self.type["caption"],
                1.1,
            )
            value_actual = min(
                value_h, self.fit_height(pair.value, w, value_size, 1.1, max_h=value_h)
            )
            s.text(
                x,
                value_top,
                w,
                value_actual,
                pair.value,
                font="display",
                size=value_size,
                color="ink",
                weight=self.weights["heading"],
                line_height=1.1,
                role="kv-value",
            )
            if pair.note:
                s.text(
                    x,
                    value_top + value_actual + self.d(4),
                    w,
                    note_h,
                    pair.note,
                    font="mono",
                    size=self.type["footnote"],
                    color="muted",
                    weight=self.weights["body"],
                    line_height=1.3,
                    role="kv-note",
                )

    def el_stat(
        self, s: _SlideCanvas, element: SlideElement, x: float, y: float, w: float, h: float
    ) -> None:
        y, h = self._with_caption(s, element, x, y, w, h)
        if element.title:
            y, h = self._reserve_element_heading(s, element, x, y, w, h, max_height=80.0)
        if element.text.strip():
            note_h = min(h * 0.2, self.type["body"] * 2.0)
            note_size = self.fit(
                element.text, w, note_h, self.type["body"], self.type["footnote"], 1.35
            )
            note_h = min(
                note_h,
                max(self.type["footnote"] * 1.3, self.est(element.text, w, note_size, 1.35) + 2),
            )
            s.text(
                x,
                y + h - note_h,
                w,
                note_h,
                element.text,
                font="body",
                size=note_size,
                color="muted",
                weight=self.weights["body"],
                line_height=1.35,
                role="stat-context",
            )
            h = max(1.0, h - note_h - self.d(10))
        n = len(element.pairs)
        cols = min(int(self.layout["stat_columns"]), max(1, n))
        rows = math.ceil(n / cols)
        gap_x = self.ctx.layout_gap("column_gap_px")
        gap_y = self.ctx.layout_gap("row_gap_px")
        cell_w = (w - gap_x * (cols - 1)) / cols
        cell_h = (h - gap_y * (rows - 1)) / rows
        for idx, pair in enumerate(element.pairs):
            col = idx % cols
            row = idx // cols
            cx = x + col * (cell_w + gap_x)
            cy = y + row * (cell_h + gap_y)
            value_h = max(1.0, cell_h * 0.58)
            value_size = self.fit(
                pair.value,
                cell_w,
                value_h,
                self.type["stat"],
                self.type["item_name"],
                0.95,
                single_line=True,
            )
            s.text(
                cx,
                cy,
                cell_w,
                value_h,
                pair.value,
                font="display",
                size=value_size,
                color="accent" if idx % 2 == 1 else "ink",
                weight=self.weights["heading"],
                line_height=0.95,
                role="stat-value",
            )
            label_top = cy + value_h + self.d(6)
            label_h = min(
                max(self.type["body"] * 1.25, cell_h * 0.2),
                max(1.0, cy + cell_h - label_top) * (0.65 if pair.note else 1.0),
            )
            label_size = self.fit(
                pair.label, cell_w, label_h, self.type["body"], self.type["footnote"], 1.3
            )
            s.text(
                cx,
                label_top,
                cell_w,
                label_h,
                pair.label,
                font="body",
                size=label_size,
                color="ink",
                weight=self.weights["strong"],
                line_height=1.3,
                role="stat-label",
            )
            if pair.note:
                note_top = label_top + label_h + self.d(4)
                note_h = max(1.0, cy + cell_h - note_top)
                n_size = self.fit(
                    pair.note, cell_w, note_h, self.type["footnote"], self.type["footnote"], 1.3
                )
                s.text(
                    cx,
                    note_top,
                    cell_w,
                    note_h,
                    pair.note,
                    font="mono",
                    size=n_size,
                    color="muted",
                    weight=self.weights["body"],
                    line_height=1.3,
                    role="stat-note",
                )

    def _timeline_cell(
        self,
        s: _SlideCanvas,
        pair: LabelValue,
        index: int,
        x: float,
        y: float,
        w: float,
        h: float,
    ) -> None:
        s.hline(
            x,
            y,
            w,
            "accent" if index == 0 else "ink",
            max(4.0, float(self.ctx.hairline_px) + 1.0),
            role="timeline-rule",
        )
        pad_top = self.d(14)
        label_h = min(max(self.type["item_name"] * 1.15, h * 0.28), h - pad_top)
        label_size = self.fit(
            pair.label,
            w,
            label_h,
            self.type["item_name"],
            self.type["caption"],
            1.1,
        )
        s.text(
            x,
            y + pad_top,
            w,
            label_h,
            pair.label,
            font="display",
            size=label_size,
            color="accent" if index == 0 else "ink",
            weight=self.weights["heading"],
            line_height=1.1,
            role="timeline-time",
        )
        body_top = y + pad_top + label_h + self.d(6)
        body_h = max(1.0, y + h - body_top)
        if pair.note:
            note_size = self.type["footnote"]
            note_h = min(body_h * 0.3, self.est(pair.note, w, note_size, 1.3) + 2)
            s.text(
                x,
                y + h - note_h,
                w,
                note_h,
                pair.note,
                font="mono",
                size=note_size,
                color="muted",
                weight=self.weights["body"],
                line_height=1.3,
                role="timeline-note",
            )
            body_h = max(1.0, body_h - note_h - self.d(4))
        body_size = self.fit(pair.value, w, body_h, self.type["body"], self.type["footnote"], 1.4)
        s.text(
            x,
            body_top,
            w,
            body_h,
            pair.value,
            font="body",
            size=body_size,
            color="ink",
            weight=self.weights["body"],
            line_height=1.4,
            role="timeline-value",
        )

    def el_quote(
        self, s: _SlideCanvas, element: SlideElement, x: float, y: float, w: float, h: float
    ) -> None:
        top = y
        if element.title.strip():
            label_size = self.type["caption"]
            label_h = label_size * 1.3
            s.text(
                x,
                top,
                w,
                label_h,
                element.title,
                font="mono",
                size=label_size,
                color="accent",
                weight=self.weights["label"],
                letter_spacing=1.2,
                line_height=1.2,
                role="quote-label",
            )
            top += label_h + self.d(12)
        attr = element.caption.strip()
        attr_h = 0.0
        if attr:
            attr_h = min(
                self.type["caption"] * 2.2, self.est(attr, w, self.type["caption"], 1.3) + 2
            )
        quote_h = max(1.0, y + h - top - (attr_h + self.d(18) if attr else 0))
        size = self.fit(
            element.text,
            w,
            quote_h,
            self.type["section"],
            self.type["item_name"],
            1.14,
        )
        s.text(
            x,
            top,
            w,
            quote_h,
            element.text,
            font="display",
            size=size,
            color="ink",
            weight=self.weights["heading"],
            valign="middle",
            line_height=1.14,
            role="quote-text",
        )
        if attr:
            s.text(
                x,
                y + h - attr_h,
                w,
                attr_h,
                attr,
                font="mono",
                size=self.type["caption"],
                color="accent",
                weight=self.weights["label"],
                line_height=1.3,
                role="quote-attribution",
            )


# ---------------------------------------------------------------------------
# C · Technical (技术蓝图)
# ---------------------------------------------------------------------------


class _TechnicalStyle(_BaseStyle):
    style_id = "technical"
    chart_orientation = "horizontal"
    chart_axis_color = "accent_alt"

    def chrome(self, s: _SlideCanvas, slide: SlideSpec, index: int, total: int) -> None:
        if bool(self.layout["frame_enabled"]):
            inset = int(self.layout["frame_inset_px"])
            w = HTML_DECK_WIDTH_PX - 2 * inset
            h = HTML_DECK_HEIGHT_PX - 2 * inset
            s.shape(
                inset,
                inset,
                w,
                h,
                fill=None,
                stroke="rule",
                stroke_px=float(self.ctx.hairline_px),
                role="frame",
            )
            tick = 26
            tw = float(self.ctx.hairline_px)
            left = float(inset)
            right = float(HTML_DECK_WIDTH_PX - inset)
            top = float(inset)
            bottom = float(HTML_DECK_HEIGHT_PX - inset)
            for x1, y1, x2, y2 in (
                (left, top, left + tick, top),
                (left, top, left, top + tick),
                (right, top, right - tick, top),
                (right, top, right, top + tick),
                (left, bottom, left + tick, bottom),
                (left, bottom, left, bottom - tick),
                (right, bottom, right - tick, bottom),
                (right, bottom, right, bottom - tick),
            ):
                s.line(x1, y1, x2, y2, "accent_alt", tw, role="frame-tick")
        sheet = (
            f"SHEET {index + 1:02d} / {total:02d} · "
            f"{_ROLE_LABELS.get(slide.role, slide.role.upper())}"
        )
        s.text(
            self.ctx.mx,
            48,
            self.ctx.content_w - 320,
            _round_int(self.type["caption"] * 1.15),
            sheet,
            font="mono",
            size=self.type["caption"],
            color="accent_alt",
            weight=self.weights["label"],
            letter_spacing=1.2,
            line_height=1.15,
            role="sheet-id",
        )
        s.text(
            self.ctx.mx + self.ctx.content_w - 300,
            48,
            300,
            _round_int(self.type["footnote"] * 1.25),
            "TECHNICAL BRIEF",
            font="mono",
            size=self.type["footnote"],
            color="muted",
            weight=self.weights["body"],
            align="right",
            letter_spacing=1.0,
            line_height=1.15,
            role="style-tag",
        )

    def header(self, s: _SlideCanvas, slide: SlideSpec, index: int, total: int) -> int:
        x = self.ctx.mx
        y = int(self.layout["header_top_px"])
        w = self.ctx.content_w
        if slide.kicker.strip():
            y = self._add_kicker(s, slide, x, y, w, color="accent_alt") + self.d(8)
        y = self._add_title_block(
            s,
            slide,
            x,
            y,
            w * 0.9,
            color="ink",
            max_size=self.type["page_title"],
            line_height=1.1,
        )
        y += self.d(10)
        y = self._add_action_title(
            s,
            slide,
            x,
            y,
            w * 0.86,
            color="accent_alt",
            font="body",
            max_size=self.type["item_name"],
        )
        if slide.action_title.strip():
            y += self.d(8)
        y = self._add_subtitle(s, slide, x, y, w * 0.84, color="muted")
        return y + self.d(18)

    def footer(self, s: _SlideCanvas, slide: SlideSpec, index: int, total: int) -> None:
        footer_y = int(self.layout["footer_y_px"])
        s.text(
            self.ctx.mx,
            footer_y,
            self.ctx.content_w - 320,
            _round_int(self.type["footnote"] * 1.25),
            self._footer_label(),
            font="mono",
            size=self.type["footnote"],
            color="muted",
            weight=self.weights["body"],
            line_height=1.25,
            role="footer",
        )
        s.text(
            self.ctx.mx + self.ctx.content_w - 280,
            footer_y,
            280,
            _round_int(self.type["footnote"] * 1.25),
            f"{index + 1:02d} / {total:02d}",
            font="mono",
            size=self.type["footnote"],
            color="accent_alt",
            weight=self.weights["label"],
            align="right",
            line_height=1.25,
            role="page-number",
        )

    def band(self, s: _SlideCanvas, element: SlideElement, band_top: int) -> None:
        height = int(self.layout["band_height_px"])
        if bool(self.layout["band_full_bleed"]):
            x = 0
            w = HTML_DECK_WIDTH_PX
        else:
            x = self.ctx.mx
            w = self.ctx.content_w
        s.shape(x, band_top, w, height, fill="accent", role="callout-band")
        pad_x = self.ctx.mx
        pad_y = self.d(20)
        label_w = min(260.0, w * 0.16)
        label = element.title.strip() or "SO WHAT"
        s.text(
            x + pad_x,
            band_top + pad_y,
            label_w,
            height - 2 * pad_y,
            label,
            font="mono",
            size=self.type["caption"],
            color="on_accent",
            weight=self.weights["label"],
            letter_spacing=1.2,
            valign="middle",
            line_height=1.2,
            role="callout-label",
        )
        text_x = x + pad_x + label_w + self.d(16)
        text_w = max(60.0, x + w - pad_x - text_x)
        text_h = height - 2 * pad_y
        size = self.fit(
            element.text,
            text_w,
            text_h,
            self.type["item_name"],
            self.type["body"],
            1.25,
        )
        s.text(
            text_x,
            band_top + pad_y,
            text_w,
            text_h,
            element.text,
            font="display",
            size=size,
            color="on_accent",
            weight=self.weights["heading"],
            valign="middle",
            line_height=1.25,
            role="callout",
        )

    def layout_cover(self, s: _SlideCanvas, slide: SlideSpec, index: int, total: int) -> None:
        x = self.ctx.mx
        w = self.ctx.content_w
        panel_w = self.ctx.col(int(self.layout["cover_panel_cols"]))
        gap = self.ctx.gutter
        title_w = w - panel_w - gap
        title_top = int(self.layout["cover_title_top_px"])
        max_h = 300.0
        size = self.fit(
            slide.title,
            title_w,
            max_h,
            self.type["cover_title"],
            self.type["section"],
            1.08,
        )
        title_h = self.fit_height(slide.title, title_w, size, 1.08, max_h=max_h)
        s.text(
            x,
            title_top,
            title_w,
            title_h,
            slide.title,
            font="display",
            size=size,
            color="ink",
            weight=self.weights["heading"],
            line_height=1.08,
            role="title",
        )
        cursor = title_top + title_h + self.dc(18)
        action_text = slide.action_title.strip()
        if action_text:
            a_max_h = 140.0
            a_size = self.fit(
                action_text, title_w, a_max_h, self.type["cover_sub"], self.type["body"], 1.22
            )
            a_h = self.fit_height(action_text, title_w, a_size, 1.22, max_h=a_max_h)
            s.text(
                x,
                cursor,
                title_w,
                a_h,
                action_text,
                font="body",
                size=a_size,
                color="accent_alt",
                weight=self.weights["strong"],
                line_height=1.22,
                role="action-title",
            )
            cursor += a_h + self.dc(10)
        subtitle = slide.subtitle.strip()
        if subtitle and cursor < 760:
            sub_max_h = max(50.0, 800.0 - cursor)
            sub_size = self.fit(
                subtitle, title_w, sub_max_h, self.type["body"], self.type["footnote"], 1.4
            )
            sub_h = self.fit_height(subtitle, title_w, sub_size, 1.4, max_h=sub_max_h)
            s.text(
                x,
                cursor,
                title_w,
                sub_h,
                subtitle,
                font="body",
                size=sub_size,
                color="muted",
                weight=self.weights["body"],
                line_height=1.4,
                role="subtitle",
            )
        panel_x = x + w - panel_w
        panel_y = int(self.layout["cover_panel_top_px"])
        panel_h = int(self.layout["cover_panel_height_px"])
        panel_el = next(
            (e for e in slide.elements if e.kind in ("cards", "bullets", "text", "timeline")),
            None,
        )
        if panel_el is None:
            panel_el = next((e for e in slide.elements if e.kind != "kv"), None)
        meta_el = next((e for e in slide.elements if e.kind == "kv" and e is not panel_el), None)
        fallback = slide.action_title.strip() or slide.subtitle.strip()
        _draw_panel(
            self,
            s,
            panel_el,
            panel_x,
            panel_y,
            panel_w,
            panel_h,
            fill="surface",
            stroke="accent_alt",
            text_color="ink",
            label_color="accent_alt",
            line_color="rule",
            default_label="FIG. 01 · SYSTEM",
            fallback_text=fallback,
            numbered=True,
            cover=True,
        )
        if meta_el is not None:
            _draw_meta_grid(self, s, meta_el.pairs, x, 848, title_w, 132)
        self.footer(s, slide, index, total)

    def layout_section(self, s: _SlideCanvas, slide: SlideSpec, index: int, total: int) -> None:
        x = self.ctx.mx
        w = self.ctx.content_w
        top = int(self.layout["section_top_px"])
        if slide.kicker.strip():
            s.text(
                x,
                self.d(96),
                w,
                _round_int(self.type["caption"] * 1.3),
                slide.kicker,
                font="mono",
                size=self.type["caption"],
                color="accent_alt",
                weight=self.weights["label"],
                letter_spacing=1.2,
                line_height=1.2,
                role="kicker",
            )
        number_w = 460.0
        title_w = w - number_w - self.ctx.gutter * 2
        max_h = 300.0
        size = self.fit(
            slide.title,
            title_w,
            max_h,
            self.type["section"],
            self.type["item_name"],
            1.12,
        )
        title_h = self.fit_height(slide.title, title_w, size, 1.12, max_h=max_h)
        s.text(
            x,
            top,
            title_w,
            title_h,
            slide.title,
            font="display",
            size=size,
            color="ink",
            weight=self.weights["heading"],
            line_height=1.12,
            role="title",
        )
        cursor = top + title_h + self.d(18)
        cursor = self._add_action_title(
            s,
            slide,
            x,
            cursor,
            title_w,
            color="accent_alt",
            font="body",
            max_size=self.type["item_name"],
        )
        if slide.action_title.strip():
            cursor += self.d(8)
        self._add_subtitle(s, slide, x, cursor, title_w * 0.9, color="muted")
        number = f"{index + 1:02d}"
        num_size = self.fit(
            number,
            number_w,
            self.type["stat"] * 1.05,
            self.type["stat"],
            self.type["section"],
            0.95,
            single_line=True,
        )
        s.text(
            x + w - number_w,
            top - self.d(20),
            number_w,
            self.type["stat"] * 1.05,
            number,
            font="display",
            size=num_size,
            color="accent_alt",
            weight=self.weights["heading"],
            align="right",
            line_height=1.0,
            role="section-number",
        )
        self.footer(s, slide, index, total)

    def layout_agenda(self, s: _SlideCanvas, slide: SlideSpec, index: int, total: int) -> None:
        content_top = self.header(s, slide, index, total)
        callout = next((e for e in slide.elements if e.kind == "callout"), None)
        elements = [e for e in slide.elements if e.kind != "callout"]
        band_top = int(self.layout["band_top_px"])
        if callout is not None:
            self.band(s, callout, band_top)
            content_bottom = band_top - self.d(24)
        else:
            content_bottom = int(self.layout["content_bottom_px"])
        list_el = next(
            (e for e in elements if e.kind in ("bullets", "cards", "kv", "timeline")), None
        )
        panel_el = next((e for e in elements if e is not list_el), None)
        if list_el is None:
            self.render_region(
                s,
                elements,
                self.ctx.mx,
                content_top,
                self.ctx.content_w,
                content_bottom - content_top,
            )
            self.footer(s, slide, index, total)
            return
        panel_w = self.ctx.col(int(self.layout["agenda_panel_cols"])) if panel_el is not None else 0
        gap = self.ctx.gutter if panel_el is not None else 0
        rows_w = self.ctx.content_w - panel_w - gap
        rows_h = max(1.0, content_bottom - content_top)
        if list_el.kind == "bullets":
            entries = [("", item) for item in list_el.items]
        else:
            entries = [(pair.label, pair.value) for pair in list_el.pairs]
        n = len(entries)
        row_h = rows_h / max(1, n)
        num_w = min(96.0, rows_w * 0.08)
        title_w = min(340.0, rows_w * 0.28) if any(lbl for lbl, _ in entries) else 0.0
        for idx, (entry_label, body) in enumerate(entries):
            row_y = content_top + idx * row_h
            s.hline(
                self.ctx.mx,
                row_y,
                rows_w,
                "accent" if idx == 0 else "rule",
                float(self.ctx.hairline_px),
                role="agenda-rule",
            )
            pad_top = self.d(12)
            num_text = f"{idx + 1:02d}"
            num_size = self.fit(
                num_text,
                num_w,
                max(1.0, row_h - pad_top),
                self.type["item_name"],
                self.type["caption"],
                1.0,
                single_line=True,
            )
            s.text(
                self.ctx.mx,
                row_y + pad_top,
                num_w,
                max(1.0, row_h - pad_top),
                num_text,
                font="mono",
                size=num_size,
                color="accent_alt",
                weight=self.weights["label"],
                line_height=1.05,
                role="agenda-number",
            )
            title_x = self.ctx.mx + num_w + self.d(16)
            if entry_label and title_w:
                t_size = self.fit(
                    entry_label,
                    title_w,
                    max(1.0, row_h - pad_top),
                    self.type["item_name"],
                    self.type["caption"],
                    1.16,
                )
                s.text(
                    title_x,
                    row_y + pad_top,
                    title_w,
                    max(1.0, row_h - pad_top),
                    entry_label,
                    font="display",
                    size=t_size,
                    color="ink",
                    weight=self.weights["heading"],
                    line_height=1.16,
                    role="agenda-title",
                )
            d_x = title_x + (title_w + self.d(16) if title_w else 0)
            d_w = max(40.0, rows_w - (d_x - self.ctx.mx))
            if d_w > 20 and body.strip():
                b_size = self.fit(
                    body,
                    d_w,
                    max(1.0, row_h - pad_top),
                    self.type["body"],
                    self.type["footnote"],
                    1.35,
                )
                s.text(
                    d_x,
                    row_y + pad_top,
                    d_w,
                    max(1.0, row_h - pad_top),
                    body,
                    font="body",
                    size=b_size,
                    color="muted" if entry_label else "ink",
                    weight=self.weights["body"],
                    line_height=1.35,
                    role="agenda-desc",
                )
        if panel_el is not None:
            _draw_panel(
                self,
                s,
                panel_el,
                self.ctx.mx + rows_w + gap,
                content_top,
                panel_w,
                rows_h,
                fill="surface",
                stroke="accent_alt",
                text_color="ink",
                label_color="accent_alt",
                line_color="rule",
                default_label="DECISION INDEX",
                numbered=True,
            )
        self.footer(s, slide, index, total)

    def el_bullets(
        self, s: _SlideCanvas, element: SlideElement, x: float, y: float, w: float, h: float
    ) -> None:
        y, h = self._with_caption(s, element, x, y, w, h)
        if element.title:
            y, h = self._reserve_element_heading(s, element, x, y, w, h, max_height=80.0)
        if element.text.strip():
            y, h = self._draw_intro(s, element, x, y, w, h, color="accent_alt")
        n = len(element.items)
        cols = min(int(self.layout["bullets_columns"]), max(1, n))
        rows = math.ceil(n / cols)
        gap_x = self.ctx.layout_gap("column_gap_px")
        gap_y = self.ctx.layout_gap("row_gap_px")
        cell_w = (w - gap_x * (cols - 1)) / cols
        cell_h = (h - gap_y * (rows - 1)) / rows
        for idx, item in enumerate(element.items):
            col = idx % cols
            row = idx // cols
            cx = x + col * (cell_w + gap_x)
            cy = y + row * (cell_h + gap_y)
            s.hline(
                cx,
                cy,
                cell_w,
                "accent" if idx == 0 else "accent_alt",
                float(self.ctx.hairline_px),
                role="step-rule",
            )
            pad_top = self.d(10)
            num = f"{idx + 1:02d}"
            num_h = _round_int(self.type["caption"] * 1.25)
            s.text(
                cx,
                cy + pad_top,
                cell_w,
                num_h,
                num,
                font="mono",
                size=self.type["caption"],
                color="accent" if idx == 0 else "accent_alt",
                weight=self.weights["label"],
                letter_spacing=1.0,
                line_height=1.2,
                role="step-number",
            )
            body_top = cy + pad_top + num_h + self.d(6)
            body_h = max(1.0, cy + cell_h - body_top)
            b_size = self.fit(item, cell_w, body_h, self.type["body"], self.type["footnote"], 1.4)
            s.text(
                cx,
                body_top,
                cell_w,
                body_h,
                item,
                font="body",
                size=b_size,
                color="ink",
                weight=self.weights["body"],
                line_height=1.4,
                role="step",
            )

    def el_cards(
        self, s: _SlideCanvas, element: SlideElement, x: float, y: float, w: float, h: float
    ) -> None:
        y, h = self._with_caption(s, element, x, y, w, h)
        if element.title:
            y, h = self._reserve_element_heading(s, element, x, y, w, h, max_height=80.0)
        if element.text.strip():
            y, h = self._draw_intro(s, element, x, y, w, h, color="accent_alt")
        n = len(element.pairs)
        cols = min(int(self.layout["cards_columns"]), max(1, n))
        rows = math.ceil(n / cols)
        gap_x = self.ctx.layout_gap("column_gap_px")
        gap_y = self.ctx.layout_gap("row_gap_px")
        cell_w = (w - gap_x * (cols - 1)) / cols
        cell_h = (h - gap_y * (rows - 1)) / rows
        pad = self.d(18)
        for idx, pair in enumerate(element.pairs):
            col = idx % cols
            row = idx // cols
            cx = x + col * (cell_w + gap_x)
            cy = y + row * (cell_h + gap_y)
            s.shape(
                cx,
                cy,
                cell_w,
                cell_h,
                fill="surface",
                stroke="accent_alt" if idx == 0 else "rule",
                stroke_px=float(self.ctx.hairline_px),
                role="card-panel",
            )
            inner_x = cx + pad
            inner_y = cy + pad
            inner_w = max(40.0, cell_w - 2 * pad)
            inner_h = max(1.0, cell_h - 2 * pad)
            num_h = _round_int(self.type["footnote"] * 1.3)
            s.text(
                inner_x,
                inner_y,
                inner_w,
                num_h,
                f"{idx + 1:02d}",
                font="mono",
                size=self.type["footnote"],
                color="accent_alt",
                weight=self.weights["label"],
                letter_spacing=1.0,
                line_height=1.2,
                role="card-index",
            )
            title_top = inner_y + num_h + self.d(6)
            title_size = self.fit(
                pair.label,
                inner_w,
                max(1.0, inner_h * 0.34),
                self.type["item_name"],
                self.type["caption"],
                1.16,
            )
            title_h = self.fit_height(
                pair.label, inner_w, title_size, 1.16, max_h=max(1.0, inner_h * 0.38)
            )
            s.text(
                inner_x,
                title_top,
                inner_w,
                title_h,
                pair.label,
                font="display",
                size=title_size,
                color="ink",
                weight=self.weights["heading"],
                line_height=1.16,
                role="card-title",
            )
            body_top = title_top + title_h + self.d(6)
            body_h = max(1.0, inner_y + inner_h - body_top)
            if pair.note:
                note_size = self.type["footnote"]
                note_h = min(body_h * 0.3, self.est(pair.note, inner_w, note_size, 1.3) + 2)
                s.text(
                    inner_x,
                    inner_y + inner_h - note_h,
                    inner_w,
                    note_h,
                    pair.note,
                    font="mono",
                    size=note_size,
                    color="muted",
                    weight=self.weights["body"],
                    line_height=1.3,
                    role="card-note",
                )
                body_h = max(1.0, body_h - note_h - self.d(4))
            body_size = self.fit(
                pair.value, inner_w, body_h, self.type["body"], self.type["footnote"], 1.4
            )
            s.text(
                inner_x,
                body_top,
                inner_w,
                body_h,
                pair.value,
                font="body",
                size=body_size,
                color="muted",
                weight=self.weights["body"],
                line_height=1.4,
                role="card-body",
            )

    def el_kv(
        self, s: _SlideCanvas, element: SlideElement, x: float, y: float, w: float, h: float
    ) -> None:
        y, h = self._with_caption(s, element, x, y, w, h)
        if element.title:
            y, h = self._reserve_element_heading(s, element, x, y, w, h, max_height=72.0)
        n = len(element.pairs)
        row_h = h / max(1, n)
        for idx, pair in enumerate(element.pairs):
            row_y = y + idx * row_h
            if idx > 0:
                s.hline(x, row_y, w, "rule", 1.0, role="kv-rule")
            label_size = self.type["caption"]
            label_h = label_size * 1.25
            s.text(
                x,
                row_y + self.d(6),
                w,
                label_h,
                pair.label,
                font="mono",
                size=label_size,
                color="accent_alt",
                weight=self.weights["label"],
                letter_spacing=0.8,
                line_height=1.2,
                role="kv-label",
            )
            value_top = row_y + self.d(6) + label_h + self.d(4)
            value_avail = max(1.0, row_y + row_h - value_top - self.d(4))
            note_h = 0.0
            if pair.note:
                note_h = min(
                    value_avail * 0.35,
                    self.est(pair.note, w, self.type["footnote"], 1.3) + 2,
                )
            value_h = max(1.0, value_avail - note_h - (self.d(4) if pair.note else 0))
            value_size = self.fit(
                pair.value, w, value_h, self.type["body"], self.type["footnote"], 1.35
            )
            value_actual = min(
                value_h, self.fit_height(pair.value, w, value_size, 1.35, max_h=value_h)
            )
            s.text(
                x,
                value_top,
                w,
                value_actual,
                pair.value,
                font="body",
                size=value_size,
                color="ink",
                weight=self.weights["body"],
                line_height=1.35,
                role="kv-value",
            )
            if pair.note:
                s.text(
                    x,
                    value_top + value_actual + self.d(4),
                    w,
                    note_h,
                    pair.note,
                    font="mono",
                    size=self.type["footnote"],
                    color="muted",
                    weight=self.weights["body"],
                    line_height=1.3,
                    role="kv-note",
                )

    def el_stat(
        self, s: _SlideCanvas, element: SlideElement, x: float, y: float, w: float, h: float
    ) -> None:
        y, h = self._with_caption(s, element, x, y, w, h)
        if element.title:
            y, h = self._reserve_element_heading(s, element, x, y, w, h, max_height=80.0)
        if element.text.strip():
            note_h = min(h * 0.22, self.type["body"] * 2.0)
            note_size = self.fit(
                element.text, w, note_h, self.type["body"], self.type["footnote"], 1.35
            )
            note_h = min(
                note_h,
                max(self.type["footnote"] * 1.3, self.est(element.text, w, note_size, 1.35) + 2),
            )
            s.text(
                x,
                y + h - note_h,
                w,
                note_h,
                element.text,
                font="body",
                size=note_size,
                color="muted",
                weight=self.weights["body"],
                line_height=1.35,
                role="stat-context",
            )
            h = max(1.0, h - note_h - self.d(10))
        n = len(element.pairs)
        cols = min(int(self.layout["stat_columns"]), max(1, n))
        rows = math.ceil(n / cols)
        gap_x = self.ctx.layout_gap("column_gap_px")
        gap_y = self.ctx.layout_gap("row_gap_px")
        cell_w = (w - gap_x * (cols - 1)) / cols
        cell_h = (h - gap_y * (rows - 1)) / rows
        pad = self.d(20)
        for idx, pair in enumerate(element.pairs):
            col = idx % cols
            row = idx // cols
            cx = x + col * (cell_w + gap_x)
            cy = y + row * (cell_h + gap_y)
            s.shape(
                cx,
                cy,
                cell_w,
                cell_h,
                fill="surface",
                stroke="rule",
                stroke_px=float(self.ctx.hairline_px),
                role="stat-panel",
            )
            s.hline(
                cx,
                cy,
                cell_w,
                "accent_alt",
                float(self.ctx.hairline_px),
                role="stat-rule",
            )
            inner_x = cx + pad
            inner_w = max(40.0, cell_w - 2 * pad)
            inner_h = max(1.0, cell_h - 2 * pad)
            label_h = _round_int(self.type["caption"] * 1.3)
            s.text(
                inner_x,
                cy + pad,
                inner_w,
                label_h,
                pair.label,
                font="mono",
                size=self.type["caption"],
                color="accent_alt",
                weight=self.weights["label"],
                letter_spacing=0.8,
                line_height=1.2,
                role="stat-label",
            )
            value_top = cy + pad + label_h + self.d(6)
            note_h = 0.0
            if pair.note:
                note_size = self.type["footnote"]
                note_h = min(inner_h * 0.3, self.est(pair.note, inner_w, note_size, 1.3) + 2)
                s.text(
                    inner_x,
                    cy + pad + inner_h - note_h,
                    inner_w,
                    note_h,
                    pair.note,
                    font="mono",
                    size=note_size,
                    color="muted",
                    weight=self.weights["body"],
                    line_height=1.3,
                    role="stat-note",
                )
            value_h = max(1.0, cy + pad + inner_h - value_top - note_h)
            value_size = self.fit(
                pair.value,
                inner_w,
                value_h,
                self.type["stat"],
                self.type["item_name"],
                0.95,
                single_line=True,
            )
            s.text(
                inner_x,
                value_top,
                inner_w,
                value_h,
                pair.value,
                font="display",
                size=value_size,
                color="ink" if idx % 2 == 0 else "accent_alt",
                weight=self.weights["heading"],
                line_height=0.95,
                role="stat-value",
            )

    def _timeline_cell(
        self,
        s: _SlideCanvas,
        pair: LabelValue,
        index: int,
        x: float,
        y: float,
        w: float,
        h: float,
    ) -> None:
        s.shape(
            x,
            y,
            w,
            h,
            fill="surface",
            stroke="rule",
            stroke_px=float(self.ctx.hairline_px),
            role="timeline-panel",
        )
        s.hline(
            x,
            y,
            w,
            "accent" if index == 0 else "accent_alt",
            float(self.ctx.hairline_px),
            role="timeline-rule",
        )
        pad = self.d(16)
        inner_x = x + pad
        inner_w = max(40.0, w - 2 * pad)
        inner_y = y + pad
        inner_h = max(1.0, h - 2 * pad)
        label_h = min(max(self.type["item_name"] * 1.1, inner_h * 0.26), inner_h)
        label_size = self.fit(
            pair.label,
            inner_w,
            label_h,
            self.type["item_name"],
            self.type["caption"],
            1.1,
        )
        s.text(
            inner_x,
            inner_y,
            inner_w,
            label_h,
            pair.label,
            font="mono",
            size=label_size,
            color="accent" if index == 0 else "accent_alt",
            weight=self.weights["label"],
            line_height=1.1,
            role="timeline-time",
        )
        body_top = inner_y + label_h + self.d(6)
        body_h = max(1.0, inner_y + inner_h - body_top)
        if pair.note:
            note_size = self.type["footnote"]
            note_h = min(body_h * 0.3, self.est(pair.note, inner_w, note_size, 1.3) + 2)
            s.text(
                inner_x,
                inner_y + inner_h - note_h,
                inner_w,
                note_h,
                pair.note,
                font="mono",
                size=note_size,
                color="muted",
                weight=self.weights["body"],
                line_height=1.3,
                role="timeline-note",
            )
            body_h = max(1.0, body_h - note_h - self.d(4))
        body_size = self.fit(
            pair.value, inner_w, body_h, self.type["body"], self.type["footnote"], 1.4
        )
        s.text(
            inner_x,
            body_top,
            inner_w,
            body_h,
            pair.value,
            font="body",
            size=body_size,
            color="ink",
            weight=self.weights["body"],
            line_height=1.4,
            role="timeline-value",
        )

    def el_quote(
        self, s: _SlideCanvas, element: SlideElement, x: float, y: float, w: float, h: float
    ) -> None:
        pad = self.d(28)
        s.shape(
            x,
            y,
            w,
            h,
            fill="surface",
            stroke="accent_alt",
            stroke_px=float(self.ctx.hairline_px),
            role="quote-panel",
        )
        inner_x = x + pad
        inner_y = y + pad
        inner_w = max(40.0, w - 2 * pad)
        inner_h = max(1.0, h - 2 * pad)
        label = element.title.strip() or "STATEMENT"
        label_size = self.type["caption"]
        label_h = label_size * 1.3
        s.text(
            inner_x,
            inner_y,
            inner_w,
            label_h,
            label,
            font="mono",
            size=label_size,
            color="accent_alt",
            weight=self.weights["label"],
            letter_spacing=1.2,
            line_height=1.2,
            role="quote-label",
        )
        attr = element.caption.strip()
        attr_h = 0.0
        if attr:
            attr_h = min(label_size * 2.2, self.est(attr, inner_w, label_size, 1.3) + 2)
        quote_top = inner_y + label_h + self.d(12)
        quote_h = max(1.0, inner_y + inner_h - quote_top - (attr_h + self.d(12) if attr else 0))
        size = self.fit(
            element.text,
            inner_w,
            quote_h,
            self.type["section"],
            self.type["body"],
            1.18,
        )
        s.text(
            inner_x,
            quote_top,
            inner_w,
            quote_h,
            element.text,
            font="display",
            size=size,
            color="ink",
            weight=self.weights["heading"],
            valign="middle",
            line_height=1.18,
            role="quote-text",
        )
        if attr:
            s.text(
                inner_x,
                inner_y + inner_h - attr_h,
                inner_w,
                attr_h,
                attr,
                font="mono",
                size=label_size,
                color="accent_alt",
                weight=self.weights["label"],
                line_height=1.3,
                role="quote-attribution",
            )


# ---------------------------------------------------------------------------
# HTML + DOM snapshot rendering
# ---------------------------------------------------------------------------


_STYLE_RENDERERS: dict[str, type[_BaseStyle]] = {
    "editorial": _EditorialStyle,
    "swiss": _SwissStyle,
    "technical": _TechnicalStyle,
}


def _validate_density(value: object, field: str) -> str:
    text = ensure_str(value, field)
    if text not in DENSITIES:
        raise DesignValidationError(f"未知密度 {value!r}，可选 {DENSITIES}", field=field)
    return text


def _fmt_px(value: float) -> str:
    text = f"{float(value):.2f}".rstrip("0").rstrip(".")
    return f"{text or '0'}px"


def _css_font_stack(families: Sequence[str]) -> str:
    generic = {"serif", "sans-serif", "monospace", "system-ui"}
    parts: list[str] = []
    for name in families:
        if name in generic:
            parts.append(name)
        else:
            parts.append(f'"{name}"')
    return ", ".join(parts)


def _color_var(token: str) -> str:
    if token not in PALETTE_KEYS:
        raise DesignValidationError(f"未知 palette token {token!r}", field="color")
    return f"var(--color-{token.replace('_', '-')})"


def _render_css(ctx: _Context) -> str:
    lines: list[str] = [":root {"]
    lines.append(f'  --pptf-style: "{ctx.style_id}";')
    lines.append(f'  --pptf-engine-version: "{HTML_TEMPLATE_ENGINE_VERSION}";')
    for key in PALETTE_KEYS:
        lines.append(f"  --color-{key.replace('_', '-')}: {ctx.palette[key].upper()};")
    for role in ("display", "body", "mono"):
        lines.append(f"  --font-{role}: {_css_font_stack(ctx.fonts[role])};")
    for key in TYPE_SCALE_KEYS:
        lines.append(f"  --type-{key.replace('_', '-')}: {ctx.type_px[key]}px;")
    lines.append(f"  --grid-columns: {ctx.grid_cols};")
    lines.append(f"  --grid-margin-x: {ctx.mx}px;")
    lines.append(f"  --grid-margin-y: {ctx.my}px;")
    lines.append(f"  --grid-gutter: {ctx.gutter}px;")
    lines.append(f"  --grid-col-width: {_fmt_px(ctx.col_w)};")
    for key, value in ctx.sp.items():
        lines.append(f"  --space-{key}: {value}px;")
    lines.append(f"  --hairline: {ctx.hairline_px}px;")
    for key, value in ctx.radius_px.items():
        lines.append(f"  --radius-{key}: {value}px;")
    grid_color = ctx.palette[str(ctx.layout["grid_color_token"])]
    grid_alpha = float(ctx.layout["grid_alpha"])
    lines.append(f"  --grid-line: {_rgba(grid_color, grid_alpha)};")
    lines.append(f"  --grid-step: {int(ctx.layout['grid_step_px'])}px;")
    lines.append("}")
    lines.extend(
        [
            "* { box-sizing: border-box; }",
            "html, body { margin: 0; padding: 0; background-color: var(--color-background); }",
            "body { font-family: var(--font-body); color: var(--color-ink); }",
            ".pptf-deck { width: 1920px; margin: 0 auto; }",
            ".slide { position: relative; width: 1920px; height: 1080px; overflow: hidden;"
            " background-color: var(--color-background); color: var(--color-ink);"
            " font-family: var(--font-body); }",
            ".pptf-shape { position: absolute; box-shadow: none; border-radius: 0; }",
            ".pptf-rule { position: absolute; background-color: transparent; }",
            ".pptf-text { position: absolute; display: flex; flex-direction: column;"
            " margin: 0; padding: 0; white-space: pre-wrap; overflow-wrap: break-word; }",
            ".pptf-font-display { font-family: var(--font-display); }",
            ".pptf-font-body { font-family: var(--font-body); }",
            ".pptf-font-mono { font-family: var(--font-mono); }",
            ".pptf-grid { position: absolute; inset: 0; pointer-events: none; }",
        ]
    )
    if int(ctx.layout["grid_step_px"]) > 0:
        lines.extend(
            [
                ".pptf-grid { background-image:"
                " linear-gradient(to right, var(--grid-line) 1px, transparent 1px),"
                " linear-gradient(to bottom, var(--grid-line) 1px, transparent 1px);"
                " background-size: var(--grid-step) var(--grid-step); }",
            ]
        )
    lines.extend(
        [
            "@page { size: 1920px 1080px; margin: 0; }",
            "@media print {",
            "  html, body { background: var(--color-background);"
            " -webkit-print-color-adjust: exact; print-color-adjust: exact; }",
            "  .pptf-deck { width: 1920px; margin: 0; }",
            "  .slide { break-after: page; page-break-after: always; }",
            "  .slide:last-child { break-after: auto; page-break-after: auto; }",
            "}",
        ]
    )
    return "\n".join(lines)


def _render_shape_html(shape: _Shape) -> str:
    styles = [
        f"left:{_fmt_px(shape.x)}",
        f"top:{_fmt_px(shape.y)}",
        f"width:{_fmt_px(shape.w)}",
        f"height:{_fmt_px(shape.h)}",
    ]
    styles.append(
        f"background-color:{_color_var(shape.fill)}"
        if shape.fill
        else "background-color:transparent"
    )
    if shape.stroke:
        border_style = "dashed" if shape.dashed else "solid"
        styles.append(
            f"border:{_fmt_px(shape.stroke_px)} {border_style} {_color_var(shape.stroke)}"
        )
    if shape.radius_px > 0:
        styles.append(f"border-radius:{_fmt_px(shape.radius_px)}")
    attrs = [
        'class="pptf-shape"',
        'data-pptf-node="shape"',
        f'data-pptf-role="{_html.escape(shape.role, quote=True)}"',
    ]
    if shape.kind_hint:
        attrs.append(f'data-pptf-kind="{_html.escape(shape.kind_hint, quote=True)}"')
    if shape.image_path:
        attrs.append(f'data-image-path="{_html.escape(shape.image_path, quote=True)}"')
    attrs.append(f'style="{";".join(styles)};"')
    return "<div " + " ".join(attrs) + "></div>"


def _render_line_html(line: _Line) -> str:
    color = _color_var(line.color)
    border_style = "dashed" if line.dashed else "solid"
    if abs(line.y1 - line.y2) < 0.02:
        left = min(line.x1, line.x2)
        width = abs(line.x2 - line.x1)
        top = line.y1 - line.width_px / 2.0
        orientation = "horizontal"
        styles = (
            f"left:{_fmt_px(left)};top:{_fmt_px(top)};width:{_fmt_px(width)};"
            f"height:{_fmt_px(line.width_px)};"
            f"border-top:{_fmt_px(line.width_px)} {border_style} {color};"
        )
    elif abs(line.x1 - line.x2) < 0.02:
        top = min(line.y1, line.y2)
        height = abs(line.y2 - line.y1)
        left = line.x1 - line.width_px / 2.0
        orientation = "vertical"
        styles = (
            f"left:{_fmt_px(left)};top:{_fmt_px(top)};width:{_fmt_px(line.width_px)};"
            f"height:{_fmt_px(height)};"
            f"border-left:{_fmt_px(line.width_px)} {border_style} {color};"
        )
    else:
        raise DesignValidationError("内部布局只支持水平/垂直线条", field="line")
    attrs = [
        f'class="pptf-rule pptf-rule-{orientation}"',
        'data-pptf-node="line"',
        f'data-pptf-role="{_html.escape(line.role, quote=True)}"',
        f'style="{styles}"',
    ]
    return "<div " + " ".join(attrs) + "></div>"


def _render_text_html(text: _Text) -> str:
    justify = {"top": "flex-start", "middle": "center", "bottom": "flex-end"}.get(
        text.valign, "flex-start"
    )
    styles = [
        f"left:{_fmt_px(text.x)}",
        f"top:{_fmt_px(text.y)}",
        f"width:{_fmt_px(text.w)}",
        f"height:{_fmt_px(text.h)}",
        f"font-size:{_fmt_px(text.size_px)}",
        f"line-height:{text.line_height:g}",
        f"font-weight:{text.weight}",
        f"color:{_color_var(text.color)}",
        f"text-align:{text.align}",
        f"justify-content:{justify}",
    ]
    if text.italic:
        styles.append("font-style:italic")
    if text.letter_spacing:
        styles.append(f"letter-spacing:{_fmt_px(text.letter_spacing)}")
    if text.pre:
        styles.append("white-space:pre")
    attrs = [
        f'class="pptf-text pptf-font-{text.font}"',
        'data-pptf-node="text"',
        f'data-pptf-role="{_html.escape(text.role, quote=True)}"',
        f'style="{";".join(styles)};"',
    ]
    return "<div " + " ".join(attrs) + ">" + _html.escape(text.text, quote=False) + "</div>"


def _render_slide_html(canvas: _SlideCanvas, ctx: _Context, index: int) -> str:
    notes_attr = _html.escape(canvas.notes, quote=True).replace("\n", "&#10;")
    parts: list[str] = [
        f'<section class="slide pptf-slide pptf-role-{canvas.bridge_role}"'
        f' data-role="{canvas.bridge_role}"'
        f' data-pptf-role="{_html.escape(canvas.semantic_role, quote=True)}"'
        f' data-slide-index="{index + 1}"'
        f' data-notes="{notes_attr}">'
    ]
    if int(ctx.layout["grid_step_px"]) > 0:
        parts.append('<div class="pptf-grid" aria-hidden="true"></div>')
    for shape in canvas.shapes:
        parts.append(_render_shape_html(shape))
    for line in canvas.lines:
        parts.append(_render_line_html(line))
    for text in canvas.texts:
        parts.append(_render_text_html(text))
    parts.append("</section>")
    return "\n".join(parts)


def _render_html_document(
    layouts: Sequence[_SlideCanvas],
    ctx: _Context,
    outline: DeckOutline,
) -> str:
    slides_html = "\n".join(
        _render_slide_html(canvas, ctx, index) for index, canvas in enumerate(layouts)
    )
    style_version = ctx.stylepack.version
    template_version = ctx.template.version
    title = _html.escape(outline.title, quote=False)
    head = (
        "<!doctype html>\n"
        f'<html lang="zh-CN" data-pptf-style="{ctx.style_id}"'
        f' data-pptf-style-version="{_html.escape(style_version, quote=True)}"'
        f' data-pptf-template-version="{_html.escape(template_version, quote=True)}"'
        f' data-pptf-engine-version="{HTML_TEMPLATE_ENGINE_VERSION}"'
        f' data-pptf-schema="{HTML_DECK_SCHEMA_VERSION}">\n'
        "<head>\n"
        '<meta charset="utf-8">\n'
        '<meta name="viewport" content="width=1920, initial-scale=1">\n'
        f"<title>{title}</title>\n"
        f'<meta name="generator" content="PPTForge STYLE-002 HTML Template Engine'
        f' {HTML_TEMPLATE_ENGINE_VERSION}">\n'
        "<style>\n"
        f"{_render_css(ctx)}\n"
        "</style>\n"
        "</head>\n"
        "<body>\n"
        f'<main class="pptf-deck" data-pptf-style="{ctx.style_id}"'
        f' data-pptf-style-version="{_html.escape(style_version, quote=True)}"'
        f' data-pptf-template-version="{_html.escape(template_version, quote=True)}">\n'
    )
    return head + slides_html + "\n</main>\n</body>\n</html>\n"


def _build_layouts(
    outline: DeckOutline,
    style_id: str,
    *,
    density: str,
    cover_density: str,
) -> tuple[_Context, list[_SlideCanvas]]:
    if not isinstance(outline, DeckOutline):
        raise DesignValidationError("outline 必须是 DeckOutline 实例", field="outline")
    density_value = _validate_density(density, "density")
    cover_value = _validate_density(cover_density, "cover_density")
    if not isinstance(style_id, str) or not style_id.strip():
        raise DesignValidationError("style_id 必须是非空字符串", field="style_id")
    sid = style_id.strip()
    get_stylepack(sid)
    template = load_html_template(sid)
    renderer_cls = _STYLE_RENDERERS.get(sid)
    if renderer_cls is None:
        raise DesignValidationError(f"风格 {sid!r} 尚未实现 HTML 版式生成函数", field="style_id")
    ctx = _build_context(sid, template, density=density_value, cover_density=cover_value)
    renderer = renderer_cls(ctx, outline)
    total = len(outline.slides)
    layouts = [
        renderer.render_slide(slide, index, total) for index, slide in enumerate(outline.slides)
    ]
    return ctx, layouts


@dataclass
class HtmlDeck:
    """``render_html_deck`` 的返回值：HTML 字符串 + 确定性元数据（不含路径报告）。"""

    html: str
    style_id: str
    style_version: str
    template_version: str
    slide_count: int
    density: str
    cover_density: str
    path: Path | None = None
    width_px: int = HTML_DECK_WIDTH_PX
    height_px: int = HTML_DECK_HEIGHT_PX
    schema_version: int = HTML_DECK_SCHEMA_VERSION
    engine_version: str = HTML_TEMPLATE_ENGINE_VERSION

    def to_dict(self) -> dict[str, Any]:
        """脱敏元数据摘要（不包含 HTML 正文与任何本地绝对路径）。"""
        return {
            "schema_version": self.schema_version,
            "engine_version": self.engine_version,
            "style_id": self.style_id,
            "style_version": self.style_version,
            "template_version": self.template_version,
            "width_px": self.width_px,
            "height_px": self.height_px,
            "slide_count": self.slide_count,
            "density": self.density,
            "cover_density": self.cover_density,
            "html_sha256": hashlib.sha256(self.html.encode("utf-8")).hexdigest(),
            "written": self.path is not None,
        }


def _write_atomic(path: Path, text: str) -> None:
    try:
        parent = path.parent
        if parent and not parent.exists():
            parent.mkdir(parents=True, exist_ok=True)
        fd, tmp_name = tempfile.mkstemp(
            prefix=".pptf-html-", suffix=".tmp", dir=str(parent if str(parent) else ".")
        )
    except OSError as exc:
        raise DesignValidationError("无法准备 HTML 输出路径", field="out_path") from exc
    tmp_path = Path(tmp_name)
    try:
        with os.fdopen(fd, "w", encoding="utf-8", newline="\n") as handle:
            handle.write(text)
        os.replace(tmp_path, path)
    except OSError as exc:
        try:
            tmp_path.unlink()
        except OSError:
            pass
        raise DesignValidationError("写入 HTML 文件失败", field="out_path") from exc


def render_html_deck(
    outline: DeckOutline,
    style_id: str = "swiss",
    *,
    density: str = DEFAULT_DENSITY,
    cover_density: str | None = None,
    out_path: str | Path | None = None,
) -> HtmlDeck:
    """渲染 1920×1080 确定性 standalone HTML deck。

    - ``style_id`` 未知抛 ``StylePackNotFoundError``；
    - ``outline`` 非法抛 ``DesignValidationError``；
    - 可选 ``out_path`` 原子写入 UTF-8 HTML（不写时间戳，不联网）。
    """
    cover_value = density if cover_density is None else cover_density
    ctx, layouts = _build_layouts(
        outline,
        style_id,
        density=density,
        cover_density=cover_value,
    )
    html_text = _render_html_document(layouts, ctx, outline)
    written: Path | None = None
    if out_path is not None:
        if not isinstance(out_path, (str, Path)):
            raise DesignValidationError("out_path 必须是路径或字符串", field="out_path")
        target = Path(out_path)
        if str(target).strip() == "":
            raise DesignValidationError("out_path 不能为空", field="out_path")
        _write_atomic(target, html_text)
        written = target
    return HtmlDeck(
        html=html_text,
        style_id=ctx.style_id,
        style_version=ctx.stylepack.version,
        template_version=ctx.template.version,
        slide_count=len(layouts),
        density=density,
        cover_density=cover_value,
        path=written,
    )


def _canvas_to_snapshot_page(canvas: _SlideCanvas, ctx: _Context) -> dict[str, Any]:
    def hex_color(token: str) -> str:
        return ctx.palette[token].upper()

    shapes: list[dict[str, Any]] = []
    for shape in canvas.shapes:
        shapes.append(
            {
                "rect": {
                    "x": shape.x,
                    "y": shape.y,
                    "w": shape.w,
                    "h": shape.h,
                },
                "fill": hex_color(shape.fill) if shape.fill else None,
                "line_color": hex_color(shape.stroke) if shape.stroke else None,
                "line_width_px": (shape.stroke_px if shape.stroke else 1.0),
                "dashed": shape.dashed,
                "radius_px": shape.radius_px,
                "kind": "rect",
                "shadow": False,
            }
        )
    lines: list[dict[str, Any]] = []
    for line in canvas.lines:
        lines.append(
            {
                "x1": line.x1,
                "y1": line.y1,
                "x2": line.x2,
                "y2": line.y2,
                "color": hex_color(line.color),
                "width_px": line.width_px,
                "dashed": line.dashed,
            }
        )
    text_blocks: list[dict[str, Any]] = []
    for text in canvas.texts:
        text_blocks.append(
            {
                "text": text.text,
                "rect": {
                    "x": text.x,
                    "y": text.y,
                    "w": text.w,
                    "h": text.h,
                },
                "font_size_px": text.size_px,
                "color": hex_color(text.color),
                "bold": text.weight >= 600,
                "font_weight": text.weight,
                "font_family": ctx.font_first[text.font],
                "align": text.align,
                "valign": text.valign,
                "line_height": text.line_height,
                "pre": text.pre,
                "italic": text.italic,
                "letter_spacing_px": text.letter_spacing,
            }
        )
    return {
        "role": canvas.bridge_role,
        "background": hex_color("background"),
        "notes": canvas.notes,
        "shapes": shapes,
        "lines": lines,
        "text_blocks": text_blocks,
        "images": [],
    }


def outline_to_snapshot(
    outline: DeckOutline,
    style_id: str = "swiss",
    *,
    density: str = DEFAULT_DENSITY,
    cover_density: str | None = None,
) -> dict[str, Any]:
    """从 outline 直接用同一套布局产出 html_native ``dom_snapshot`` JSON。

    与浏览器提取结果共享同一 DOM 语义约定（.slide/data-role/data-notes、
    原生文本/形状/线条），可离线喂给 ``html_native.convert_html_to_native``；
    输出不含时间戳/绝对路径，确定性可复现。
    """
    cover_value = density if cover_density is None else cover_density
    ctx, layouts = _build_layouts(
        outline,
        style_id,
        density=density,
        cover_density=cover_value,
    )
    pages = [_canvas_to_snapshot_page(canvas, ctx) for canvas in layouts]
    return {
        "schema_version": 1,
        "kind": "dom_snapshot",
        "title": outline.title,
        "author": outline.author.strip() or "PPTForge",
        "width_px": HTML_DECK_WIDTH_PX,
        "height_px": HTML_DECK_HEIGHT_PX,
        "pages": pages,
    }


def validate_outline_data(data: Mapping[str, Any]) -> DeckOutline:
    """严格校验 outline JSON mapping（未知字段/非法内容显式报错）。"""
    if not isinstance(data, Mapping):
        raise DesignValidationError("outline 顶层必须是对象", field="outline")
    return DeckOutline.from_dict(data)


__all__ = [
    "CANVAS_HEIGHT_PX",
    "CANVAS_WIDTH_PX",
    "DEFAULT_DENSITY",
    "DENSITIES",
    "DeckOutline",
    "ELEMENT_KINDS",
    "HTML_DECK_HEIGHT_PX",
    "HTML_DECK_SCHEMA_VERSION",
    "HTML_DECK_WIDTH_PX",
    "HTML_TEMPLATE_ENGINE_VERSION",
    "HtmlDeck",
    "LabelValue",
    "SLIDE_ROLES",
    "SNAPSHOT_PAGE_ROLES",
    "ChartSeries",
    "SlideElement",
    "SlideSpec",
    "outline_to_snapshot",
    "render_html_deck",
    "validate_outline_data",
]
