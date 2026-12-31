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
from dataclasses import dataclass, field, replace
from pathlib import Path
from typing import Any, Self

from pptforge.design.diagram import (
    DiagramSpec,
    DiagramStyle,
    layout_diagram,
    min_layer_gap,
)
from pptforge.design.errors import DesignValidationError
from pptforge.design.html_templates import (
    HtmlTemplate,
    load_html_template,
)
from pptforge.design.models import DesignModel
from pptforge.design.stylepacks import StylePack, get_stylepack
from pptforge.design.template_master import normalize_master_blueprint
from pptforge.design.tokens import (
    PALETTE_KEYS,
    TYPE_SCALE_KEYS,
    contrast_ratio,
    normalize_hex_color,
)
from pptforge.design.validation import (
    ensure_float,
    ensure_int,
    ensure_keys,
    ensure_mapping,
    ensure_sequence,
    ensure_str,
    redact_report_text,
    sanitize_json_value,
)
from pptforge.theme import is_font_family_allowed, normalize_font_name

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
    "diagram",
    "metric-band",
    "matrix",
    "pull-quote",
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

BRAND_ORIGINS: tuple[str, ...] = ("user_template", "source_theme")
_BRAND_FONT_ROLES: tuple[str, ...] = ("display", "body", "mono")
_BRAND_CANVAS_ASPECT = 16.0 / 9.0
_BRAND_CANVAS_ASPECT_TOLERANCE = 0.005
_BRAND_CANVAS_MIN_WIDTH_IN = 13.333
_BRAND_CANVAS_MAX_WIDTH_IN = 40.0
_YAH_ALLOWED_FONTS: tuple[str, ...] = (
    "Microsoft YaHei",
    "Microsoft YaHei UI",
    "微软雅黑",
    "微软雅黑 UI",
)
_BRAND_CONTRAST_CHECKS: tuple[tuple[str, str, float], ...] = (
    ("ink", "background", 4.5),
    ("ink", "surface", 4.5),
    ("muted", "background", 4.5),
    ("muted", "surface", 4.5),
    ("on_accent", "accent", 4.5),
    ("on_accent", "accent_alt", 4.5),
    ("accent", "background", 3.0),
    ("accent_alt", "background", 4.5),
    ("background", "panel", 4.5),
)

_BRAND_WARNING_TEXT_LIMIT = 300


def _sanitize_report_fragment(value: object, limit: int = _BRAND_WARNING_TEXT_LIMIT) -> str:
    raw = redact_report_text(str(value))
    raw = "".join(" " if ord(ch) < 32 or ord(ch) == 127 else ch for ch in raw)
    raw = redact_report_text(raw)
    text = re.sub(r"\s+", " ", raw).strip()
    if not text:
        return "<invalid>"
    if len(text) > limit:
        text = text[: limit - 1] + "…"
    return text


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
    "diagram",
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
    diagram: DiagramSpec | Mapping[str, Any] | None = None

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
        raw_diagram = self.diagram
        if raw_diagram is not None:
            if isinstance(raw_diagram, DiagramSpec):
                raw_diagram.validate()
            elif isinstance(raw_diagram, Mapping):
                raw_diagram = DiagramSpec.from_dict(raw_diagram)
            else:
                raise DesignValidationError(
                    "diagram 必须是 DiagramSpec 或对象", field="diagram"
                )
            object.__setattr__(self, "diagram", raw_diagram)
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
        elif kind == "diagram":
            if not isinstance(self.diagram, DiagramSpec):
                raise DesignValidationError("diagram 元素缺少 diagram", field="diagram")
            allowed_extra = ("diagram", "title", "text", "caption")
        elif kind == "metric-band":
            self._require_pairs()
            allowed_extra = ("pairs", "title", "text", "caption")
        elif kind == "matrix":
            self._require_table(require_two_headers=True)
            allowed_extra = ("headers", "rows", "title", "text", "caption")
        elif kind == "pull-quote":
            self._require("text", self.text)
            self._require("caption", self.caption)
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
        if isinstance(self.diagram, DiagramSpec):
            payload["diagram"] = self.diagram.to_dict()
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
            diagram=mapping.get("diagram"),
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
    reason: str = ""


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
    ) -> _Shape | None:
        left = max(0.0, min(float(x), float(HTML_DECK_WIDTH_PX)))
        top = max(0.0, min(float(y), float(HTML_DECK_HEIGHT_PX)))
        width = max(0.0, min(float(w), HTML_DECK_WIDTH_PX - left))
        height = max(0.0, min(float(h), HTML_DECK_HEIGHT_PX - top))
        if width <= 0.01 or height <= 0.01:
            return None
        created = _Shape(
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
        self.shapes.append(created)
        return created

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
        reason: str = "",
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
                reason=reason,
            )
        )


@dataclass(frozen=True)
class BrandInjection:
    """品牌 token 注入结果（模板/源稿色板、字体、画布的安全解析与回退记录）。"""

    applied: bool
    origin: str | None
    palette: dict[str, str]
    palette_source: str
    palette_replaced: tuple[str, ...]
    fonts: dict[str, tuple[str, ...]]
    font_families: dict[str, str]
    font_source: str
    font_strategy: str
    canvas_width_in: float | None
    canvas_height_in: float | None
    canvas_applied: bool
    canvas_reason: str | None
    metadata: dict[str, Any]
    warnings: tuple[str, ...]
    master: dict[str, Any] = field(default_factory=dict)

    def to_dict(self) -> dict[str, Any]:
        payload: dict[str, Any] = {
            "applied": bool(self.applied),
            "origin": self.origin,
            "palette_source": self.palette_source,
            "palette": {
                key: (
                    self.palette[key].upper()
                    if self.palette[key].startswith("#")
                    else "#" + self.palette[key].upper()
                )
                for key in PALETTE_KEYS
            },
            "palette_replaced": list(self.palette_replaced),
            "font_source": self.font_source,
            "font_families": dict(self.font_families),
            "fonts": {role: list(self.fonts[role]) for role in _BRAND_FONT_ROLES},
            "font_strategy": _sanitize_report_fragment(self.font_strategy, 200),
            "canvas": {
                "applied": bool(self.canvas_applied),
                "width_in": self.canvas_width_in,
                "height_in": self.canvas_height_in,
                "reason": self.canvas_reason,
            },
            "metadata": {
                key: (
                    _sanitize_report_fragment(value, 200)
                    if isinstance(value, str)
                    else value
                )
                for key, value in self.metadata.items()
            },
            "warnings": [
                _sanitize_report_fragment(item) for item in self.warnings
            ],
            "master": normalize_master_blueprint(self.master) if self.master else {},
        }
        cleaned = sanitize_json_value(payload, "brand_injection")
        if not isinstance(cleaned, dict):
            raise DesignValidationError("brand_injection 必须序列化为对象", field="brand_injection")
        return cleaned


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
    brand: BrandInjection
    effective_canvas_in: tuple[float, float] | None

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
    brand_tokens: Any = None,
    overrides: Any = None,
    canvas: Any = None,
) -> _Context:
    stylepack = get_stylepack(style_id)
    tokens = stylepack.tokens
    px_per_in = HTML_DECK_WIDTH_PX / tokens.canvas_width_in
    px_per_pt = px_per_in / 72.0
    brand = _resolve_brand_style(
        style_id, template, stylepack, brand_tokens, overrides
    )
    effective_canvas_in = _parse_effective_canvas(canvas)
    if (
        effective_canvas_in is None
        and brand.applied
        and brand.canvas_applied
        and brand.canvas_width_in is not None
        and brand.canvas_height_in is not None
    ):
        effective_canvas_in = (brand.canvas_width_in, brand.canvas_height_in)
    palette: dict[str, str] = {}
    for key in PALETTE_KEYS:
        raw_color = brand.palette[key]
        hex_value = "#" + (raw_color if raw_color.startswith("#") else raw_color)
        if not _HEX6_RE.match(hex_value.lstrip("#").upper()):
            raise DesignValidationError("stylepack palette 颜色非法", field=f"palette.{key}")
        palette[key] = hex_value.upper()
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
    fonts = {role: tuple(brand.fonts[role]) for role in _BRAND_FONT_ROLES}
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
        brand=brand,
        effective_canvas_in=effective_canvas_in,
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
        elif element.kind in ("cards", "kv", "stat", "timeline", "metric-band"):
            chunks.append("；".join(f"{pair.label}：{pair.value}" for pair in element.pairs[:4]))
        elif element.kind == "text":
            chunks.append(element.text[:120])
        elif element.kind in ("table", "comparison", "matrix"):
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
        elif element.kind in ("quote", "pull-quote"):
            chunks.append(f"引语：{element.text[:100]}")
        elif element.kind == "callout":
            chunks.append(f"结论：{element.text[:120]}")
        elif element.kind == "diagram" and isinstance(element.diagram, DiagramSpec):
            chunks.append(
                f"架构图：{len(element.diagram.nodes)} 节点 / {len(element.diagram.edges)} 边"
            )
    if chunks:
        parts.append("｜".join(chunks))
    return "｜".join(parts)[:800]


# ---------------------------------------------------------------------------
# Style renderer base
# ---------------------------------------------------------------------------


def _diagram_style(ctx: _Context, spec: DiagramSpec, *, compact: bool = False) -> DiagramStyle:
    caption = ctx.type_px["caption"]
    body_px = ctx.type_px["body"]
    line_px = max(1, ctx.hairline_px)
    group_px = max(1, caption)
    if compact:
        node_pad = group_pad = node_gap = group_gap = 1
        node_min_w = max(3, caption * 2)
        node_max_w = max(node_min_w, ctx.col(2))
        node_max_h = max(ctx.type_px["body"] * 2, caption * 2)
    else:
        node_min_w = max(ctx.col(1), body_px * 2)
        node_max_w = max(node_min_w, ctx.col(3))
        node_max_h = max(body_px * 4, caption * 3)
        node_pad = max(1, ctx.spx("xs"))
        group_pad = max(1, ctx.spx("xs"))
        node_gap = max(1, ctx.spx("sm"))
        group_gap = ctx.layout_gap("row_gap_px")
    min_gap = min_layer_gap(group_pad, group_px, line_px)
    gap_key = "row_gap_px" if spec.resolved_direction() == "down" else "column_gap_px"
    return DiagramStyle(
        palette=ctx.palette,
        fonts={role: ", ".join(ctx.fonts[role]) for role in ("display", "body", "mono")},
        weights=ctx.weights,
        label_px=caption if compact else body_px,
        group_px=group_px,
        node_min_w=node_min_w,
        node_max_w=node_max_w,
        node_max_h=node_max_h,
        node_pad=node_pad,
        node_gap=node_gap,
        group_pad=group_pad,
        group_gap=group_gap,
        layer_gap=max(ctx.layout_gap(gap_key), min_gap),
        line_px=line_px,
    )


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

    def _fit_cover_title(
        self, title: str, width: float, max_h: float, line_height: float
    ) -> tuple[str, int]:
        single = self.fit(
            title,
            width,
            max_h,
            self.type["cover_title"],
            self.type["section"],
            line_height,
            single_line=True,
        )
        if _wrapped_line_count(title, width, float(single), 0.0) == 1:
            multi = self.fit(
                title, width, max_h, self.type["cover_title"], self.type["section"],
                line_height,
            )
            if single >= 0.8 * multi:
                return title, single
        size = self.fit(
            title, width, max_h, self.type["cover_title"], self.type["section"],
            line_height,
        )
        if self.est(title, width, size, line_height) > max_h:
            size = self.fit(title, width, max_h, self.type["cover_title"], 1, line_height)
        if _wrapped_line_count(title, width, float(size), 0.0) <= 1:
            return title, size
        broken = self._wrap_title_text(title, width, size)
        if self.est(broken, width, size, line_height) > max_h:
            size = self.fit(broken, width, max_h, self.type["cover_title"], 1, line_height)
            broken = self._wrap_title_text(title, width, size)
            while size > 1 and self.est(broken, width, size, line_height) > max_h:
                size -= 1
                broken = self._wrap_title_text(title, width, size)
        return broken, size

    def _wrap_title_text(self, text: str, width: float, size: int) -> str:
        limit = max(1.0, width * 0.96)
        out: list[str] = []
        for para in text.split("\n"):
            if not para:
                out.append("")
                continue
            start = 0
            while start < len(para):
                rest = para[start:]
                if _line_width_px(rest, float(size)) <= limit:
                    out.append(rest)
                    break
                end = len(rest)
                while end > 1 and _line_width_px(rest[:end], float(size)) > limit:
                    end -= 1
                cut = end
                for i in range(end, 0, -1):
                    if rest[i - 1] in (" ", "-"):
                        cut = i
                        break
                cut = max(1, cut)
                piece = rest[:cut].rstrip()
                if piece:
                    out.append(piece)
                start += cut
                while start < len(para) and para[start] == " ":
                    start += 1
        return "\n".join(out)

    def _fit_text_box(
        self, text: str, width: float, max_h: float, max_px: int, min_px: int,
        line_height: float,
    ) -> tuple[str, int, float]:
        if not text.strip() or max_h <= 0:
            return "", max_px, 0.0
        floor_px = max(1, min(min_px, max_px))
        if floor_px * line_height > max_h + 0.01:
            return "", floor_px, 0.0
        size = self.fit(text, width, max_h, max_px, floor_px, line_height)
        line = text
        if self.est(line, width, size, line_height) > max_h + 0.01:
            lo, hi = 0, len(line)
            while lo < hi:
                mid = (lo + hi + 1) // 2
                cand = line[:mid].rstrip() + "…"
                if self.est(cand, width, size, line_height) <= max_h + 0.01:
                    lo = mid
                else:
                    hi = mid - 1
            if lo:
                line = line[:lo].rstrip() + "…"
            else:
                line = "…" if self.est("…", width, size, line_height) <= max_h + 0.01 else ""
        if not line:
            return "", size, 0.0
        height = min(max_h, self.fit_height(line, width, size, line_height, max_h=max_h))
        if self.est(line, width, size, line_height) > height + 0.01:
            return "", size, 0.0
        return line, size, height

    def _single_bullet(self, s, element, x, y, w, h, role, valign="top"):
        items = [item.strip() for item in element.items if item.strip()]
        parts = [f"{i + 1:02d} {item}" for i, item in enumerate(items)]
        if not parts:
            return
        inset = self.d(14)
        tx, tw = x + inset, max(1.0, w - 2 * inset)
        d, z, th = self._fit_text_box(
            "\n".join(parts), tw, h, self.type["body"], self.type["footnote"], 1.4
        )
        if d and th > 0:
            s.text(tx, y, tw, h, d, font="body", size=z, color="ink",
                   weight=self.weights["body"], line_height=1.4, valign=valign, role=role)

    def _split_quote_clause(self, text: str) -> str:
        if "\n" in text:
            return text
        for sep in ("：", ":"):
            start = 0
            while True:
                idx = text.find(sep, start)
                if idx < 0:
                    break
                before = text[idx - 1] if idx else ""
                tail = text[idx + 1 :]
                after = tail.lstrip()[:1]
                left = text[:idx].strip()
                right = tail.strip()
                if (
                    len(left) >= 4
                    and right
                    and not before.isdigit()
                    and not after.isdigit()
                    and after not in ("/", "\\")
                ):
                    return left + sep + "\n" + right
                start = idx + 1
        return text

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
        title_text = slide.title
        if _wrapped_line_count(title_text, w, float(size), 0.0) > 1:
            title_text = self._wrap_title_text(title_text, w, size)
            if self.est(title_text, w, size, line_height) > max_h:
                size = self.fit(slide.title, w, max_h, max_px, min_px, line_height)
                title_text = self._wrap_title_text(slide.title, w, size)
                while size > min_px and self.est(title_text, w, size, line_height) > max_h:
                    size = max(min_px, size - 1)
                    title_text = self._wrap_title_text(slide.title, w, size)
        height = self.fit_height(title_text, w, size, line_height, max_h=max_h)
        s.text(
            x,
            y,
            w,
            height,
            title_text,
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
        statement = next(
            (
                e
                for e in elements
                if e.kind == "text"
                and not e.title.strip()
                and not e.caption.strip()
                and e.text.strip()
            ),
            None,
        )
        support = next(
            (
                e
                for e in elements
                if e.kind == "kv"
                and e.pairs
                and not e.title.strip()
                and not e.caption.strip()
                and not e.text.strip()
            ),
            None,
        )
        if (
            slide.role == "content"
            and statement is not None
            and support is not None
            and len(elements) == 2
            and len(support.pairs) <= 4
        ):
            self.statement_split(
                s, statement, support, self.ctx.mx, content_top, self.ctx.content_w, height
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

    def statement_split(
        self,
        s: _SlideCanvas,
        statement_el: SlideElement,
        support_el: SlideElement,
        x: float,
        y: float,
        w: float,
        h: float,
    ) -> None:
        gap = float(self.ctx.layout_gap("column_gap_px"))
        left_w = min(max(160.0, (w - gap) * 0.58), max(1.0, w - gap - 1.0))
        rx = x + left_w + gap
        rw = max(1.0, w - left_w - gap)
        lw = max(1.0, float(self.ctx.hairline_px))
        T, W = self.type, self.weights
        s.shape(rx, y, rw, h, fill="rule", role="statement-split-ledger")
        s.vline(x + left_w + gap / 2.0, y, h, "rule", lw, role="statement-split-rule")
        lh = 1.24
        stext, size, th = self._fit_text_box(
            statement_el.text, left_w, h, T["page_title"], T["footnote"], lh
        )
        if stext and th > 0:
            s.text(
                x, y + max(0.0, (h - th) / 2.0), left_w, th, stext,
                font="display", size=size, color="ink", weight=W["heading"],
                line_height=lh, valign="middle", role="statement-split-text",
            )
        pairs = support_el.pairs
        row_h = h / max(1, len(pairs))
        pad = self.d(12)
        tx = rx + pad
        tw = max(1.0, rw - 2 * pad)
        for idx, pair in enumerate(pairs):
            ry = y + idx * row_h
            s.hline(
                tx, ry, tw, "accent" if idx == 0 else "rule",
                max(2.0, lw) if idx == 0 else 1.0, role="statement-split-rule",
            )
            label_text, label_size, label_h = self._fit_text_box(
                pair.label, tw, row_h * 0.30, T["caption"], T["footnote"], 1.2
            )
            if label_text and label_h > 0:
                s.text(
                    tx, ry + pad, tw, label_h, label_text, font="mono", size=label_size,
                    color="ink", weight=W["label"], line_height=1.2,
                    role="statement-split-label",
                )
            vtop = ry + pad + label_h + self.d(4)
            note_text, _, nh = (
                self._fit_text_box(
                    pair.note, tw, row_h * 0.28, T["footnote"], T["footnote"], 1.3
                )
                if pair.note else ("", T["footnote"], 0.0)
            )
            note_y = ry + row_h - pad - nh
            value_limit = (note_y - self.d(4)) if note_text and nh > 0 else (ry + row_h - pad)
            avail = value_limit - vtop
            value_text, vs, vh = ("", T["item_name"], 0.0)
            if avail > 0:
                value_text, vs, vh = self._fit_text_box(
                    pair.value, tw, avail, T["item_name"], T["footnote"], 1.28
                )
            if value_text and vh > 0:
                s.text(
                    tx, vtop, tw, vh, value_text, font="body", size=vs, color="ink",
                    weight=W["strong"], line_height=1.28, role="statement-split-value",
                )
            if note_text and nh > 0 and note_y >= vtop:
                s.text(
                    tx, note_y, tw, nh, note_text, font="mono",
                    size=T["footnote"], color="ink", weight=W["body"],
                    line_height=1.3, role="statement-split-note",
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
        if element.kind == "metric-band":
            return 1.0
        if element.kind in ("stat", "kv", "timeline"):
            return max(1.0, math.ceil(len(element.pairs) / 2) * 0.8)
        if element.kind in ("table", "comparison", "matrix"):
            return 1.5
        if element.kind == "chart":
            return 1.6
        if element.kind == "image":
            return 1.0
        if element.kind in ("quote", "pull-quote"):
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
            "diagram": self.el_diagram,
            "metric-band": self.el_metric_band,
            "matrix": self.el_matrix,
            "pull-quote": self.el_pull_quote,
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

    def el_diagram(
        self, s: _SlideCanvas, element: SlideElement, x: float, y: float, w: float, h: float
    ) -> None:
        y, h = self._with_caption(s, element, x, y, w, h)
        if element.title:
            y, h = self._reserve_element_heading(s, element, x, y, w, h, max_height=84.0)
        if element.text.strip():
            y, h = self._draw_intro(s, element, x, y, w, h)
        spec = element.diagram
        if not isinstance(spec, DiagramSpec) or h <= 1:
            return
        spec.validate()
        try:
            layout = layout_diagram(
                spec, x=x, y=y, width=w, height=h, style=_diagram_style(self.ctx, spec)
            )
        except DesignValidationError:
            try:
                layout = layout_diagram(
                    spec, x=x, y=y, width=w, height=h,
                    style=_diagram_style(self.ctx, spec, compact=True),
                )
            except DesignValidationError:
                outline = " · ".join(node.label for node in spec.nodes)
                size = self.fit(outline, w, h, self.type["body"], self.type["footnote"], 1.4)
                height = self.fit_height(outline, w, size, 1.4, max_h=h)
                s.text(
                    x, y, w, height, outline, font="body", size=size, color="ink",
                    weight=self.weights["body"], line_height=1.4,
                    role="diagram-fallback", reason="layout-overflow",
                )
                return
        hair = float(self.ctx.hairline_px)
        for box in layout.boxes:
            if box.role == "diagram-group":
                s.shape(
                    box.x, box.y, box.w, box.h, fill="accent", stroke="ink",
                    stroke_px=hair, dashed=True, role="diagram-group",
                )
        for box in layout.boxes:
            if box.role != "diagram-group":
                s.shape(
                    box.x, box.y, box.w, box.h, fill="rule", stroke="ink",
                    stroke_px=hair, role="diagram-node",
                )
        for seg in layout.segments:
            s.line(
                seg.x1, seg.y1, seg.x2, seg.y2, "muted",
                width_px=max(1.0, hair), role="diagram-edge",
            )
            if seg.arrow_end:
                dx, dy = seg.x2 - seg.x1, seg.y2 - seg.y1
                dist = math.hypot(dx, dy)
                if dist > 0.01:
                    ux, uy = dx / dist, dy / dist
                    alen = max(6.0, hair * 4.0)
                    bx, by = seg.x2 - ux * alen, seg.y2 - uy * alen
                    px, py = -uy * alen * 0.5, ux * alen * 0.5
                    for sign in (1.0, -1.0):
                        s.line(
                            seg.x2, seg.y2, bx + sign * px, by + sign * py,
                            "muted", width_px=max(1.0, hair), role="diagram-arrow",
                        )
        for text in layout.texts:
            if text.role == "diagram-node-label":
                s.text(
                    text.x, text.y, text.w, text.h, text.text, font="display",
                    size=text.size_px, color="ink", weight=self.weights["strong"],
                    line_height=1.22, valign="middle", role="diagram-node-label",
                )
            else:
                s.text(
                    text.x, text.y, text.w, text.h, text.text, font="mono",
                    size=text.size_px, color="on_accent", weight=self.weights["label"],
                    line_height=1.2, valign="top", role="diagram-group-label",
                )

    def _put_txt(
        self, s: _SlideCanvas, x: float, y: float, w: float, h: float, text: str, role: str,
        size: int, *, font: str = "body", color: str = "ink", weight: str = "body",
        valign: str = "top", lh: float = 1.3,
    ) -> None:
        s.text(
            x, y, w, h, text, font=font, size=size, color=color,
            weight=self.weights[weight], valign=valign, line_height=lh, role=role,
        )

    def el_metric_band(
        self, s: _SlideCanvas, element: SlideElement, x: float, y: float, w: float, h: float
    ) -> None:
        y, h = self._with_caption(s, element, x, y, w, h)
        if element.title:
            y, h = self._reserve_element_heading(s, element, x, y, w, h, max_height=80.0)
        T = self.type
        min_band = self.d(36) + self.d(18) + self.d(8) + T["footnote"]
        if h <= min_band:
            return
        ctx_note: tuple[float, float, int, str] | None = None
        if element.text.strip():
            note_h = min(h * 0.18, T["body"] * 2.0)
            note_text, n_size, note_h = self._fit_text_box(
                element.text, w, note_h, T["body"], T["footnote"], 1.35
            )
            if note_text and note_h > 0:
                ctx_note = (y + h - note_h, note_h, n_size, note_text)
                h = max(1.0, h - note_h - self.d(12))
        pairs = element.pairs
        if not pairs or h <= min_band:
            return
        n = len(pairs)
        lw = max(1.0, float(self.ctx.hairline_px))
        s.shape(x, y, w, h, fill="accent", role="metric-band-panel")
        s.hline(x, y, w, "on_accent", max(3.0, lw + 1.0), role="metric-band-rule")
        s.hline(x, y + h, w, "on_accent", lw, role="metric-band-rule")
        top = y + self.d(18)
        band_h = max(0.0, h - self.d(36))
        cw = w / n
        pad = self.d(14)
        for idx, pair in enumerate(pairs):
            cx = x + idx * cw
            if idx > 0:
                s.vline(cx, top, band_h, "on_accent", lw, role="metric-band-divider")
            ix = cx + (pad if idx > 0 else 0.0)
            iw = max(0.0, cw - pad * (2 if idx > 0 else 1))
            if iw < T["footnote"]:
                continue
            vh = max(1.0, min(band_h * 0.54, band_h - self.d(8) - T["footnote"]))
            vs = self.fit(
                pair.value, iw, vh, T["stat"], T["item_name"], 0.98, single_line=True
            )
            self._put_txt(s, ix, top, iw, vh, pair.value, "metric-band-value", vs,
                          font="display", color="on_accent", weight="display", lh=1.0)
            lab_top = top + vh + self.d(8)
            avail = max(0.0, top + band_h - lab_top)
            na = max(0.0, min(avail * 0.34, T["footnote"] * 1.5)) if pair.note else 0.0
            lh = max(0.0, avail - (na + self.d(4) if na > 0 else 0.0))
            if lh <= 0:
                continue
            label_text, ls, label_h = self._fit_text_box(
                pair.label, iw, lh, T["body"], T["footnote"], 1.3
            )
            if label_text and label_h > 0:
                self._put_txt(s, ix, lab_top, iw, label_h, label_text,
                              "metric-band-label", ls, color="on_accent", weight="strong")
            if pair.note and na > 0:
                note_text, _, note_h = self._fit_text_box(
                    pair.note, iw, na, T["footnote"], T["footnote"], 1.3
                )
                if note_text and note_h > 0:
                    self._put_txt(s, ix, lab_top + lh + self.d(4), iw, note_h, note_text,
                                  "metric-band-note", T["footnote"], font="mono",
                                  color="on_accent")
        if ctx_note is not None:
            ny, nh, n_size, note_text = ctx_note
            self._put_txt(s, x, ny, w, nh, note_text, "metric-band-context", n_size,
                          color="muted", lh=1.35)

    def el_matrix(
        self, s: _SlideCanvas, element: SlideElement, x: float, y: float, w: float, h: float
    ) -> None:
        y, h = self._with_caption(s, element, x, y, w, h)
        if element.title:
            y, h = self._reserve_element_heading(s, element, x, y, w, h, max_height=80.0)
        if element.text.strip():
            y, h = self._draw_intro(s, element, x, y, w, h)
        headers, rows = element.headers, element.rows
        if len(headers) < 2 or not rows or h <= 1:
            return
        T = self.type
        lw = max(1.0, float(self.ctx.hairline_px))
        label_w = min(
            min(max(180.0, w * 0.20), self.ctx.col(3)), max(0.0, w * 0.45)
        )
        data_cols = len(headers) - 1
        col_w = max(0.0, (w - label_w) / data_cols)
        header_h = min(max(T["caption"] * 1.6, h * 0.16), T["item_name"] * 2.2)
        header_h = min(header_h, max(0.0, h * 0.35))
        min_row = max(T["footnote"] * 1.1, self.d(8) + 2.0)
        if col_w <= 1.0 or header_h <= self.d(8) + 1.0 or h - header_h < len(rows) * min_row:
            return
        row_h = (h - header_h) / len(rows)
        cell_h = row_h - self.d(8)
        if cell_h <= 1.0:
            return
        pad_x = self.d(12)
        s.shape(x, y, w, header_h, fill="rule", role="matrix-header-band")
        s.hline(x, y, w, "ink", max(3.0, lw + 1.0), role="matrix-rule")
        lw_text = label_w - pad_x
        if lw_text > 1.0:
            h_text = header_h - self.d(8)
            c_size = self.fit(headers[0], lw_text, h_text, T["caption"], T["footnote"], 1.2)
            self._put_txt(s, x, y + self.d(8), lw_text, h_text, headers[0], "matrix-header",
                          c_size, font="mono", weight="label", valign="middle", lh=1.2)
        cw_text = col_w - 2 * pad_x
        for ci, title in enumerate(headers[1:]):
            if cw_text <= 1.0:
                continue
            cx = x + label_w + ci * col_w
            sz = self.fit(
                title, cw_text, header_h - self.d(8),
                T["item_name"], T["caption"], 1.15,
            )
            self._put_txt(s, cx + pad_x, y + self.d(8), cw_text, header_h - self.d(8),
                          title, "matrix-header", sz, font="display", weight="strong",
                          valign="middle", lh=1.15)
        header_bottom = y + header_h
        s.hline(x, header_bottom, w, "accent", max(2.0, lw + 0.5), role="matrix-rule")
        s.vline(x + label_w, y, h, "ink", max(2.0, lw), role="matrix-divider")
        for ci in range(1, data_cols):
            s.vline(
                x + label_w + ci * col_w, header_bottom, h - header_h, "rule",
                lw, role="matrix-divider",
            )
        label_avail = label_w - pad_x * 1.5
        for ri, row in enumerate(rows):
            ry = header_bottom + ri * row_h
            if ri > 0:
                s.hline(x, ry, w, "rule", lw, role="matrix-rule")
            label = row[0] if row else ""
            if label.strip() and label_avail > 1.0:
                sz = self.fit(label, label_avail, cell_h, T["body"], T["footnote"], 1.28)
                self._put_txt(s, x, ry + self.d(4), label_avail, cell_h, label,
                              "matrix-row-label", sz, font="mono", weight="strong",
                              valign="middle", lh=1.28)
            if cw_text <= 1.0:
                continue
            for ci, value in enumerate(row[1:]):
                if not value.strip():
                    continue
                cx = x + label_w + ci * col_w
                sz = self.fit(value, cw_text, cell_h, T["body"], T["footnote"], 1.28)
                self._put_txt(s, cx + pad_x, ry + self.d(4), cw_text, cell_h, value,
                              "matrix-cell", sz, weight="strong" if ci == 0 else "body",
                              valign="middle", lh=1.28)
        s.hline(x, y + h, w, "ink", max(2.0, lw), role="matrix-rule")

    def el_pull_quote(
        self, s: _SlideCanvas, element: SlideElement, x: float, y: float, w: float, h: float
    ) -> None:
        if h <= 1:
            return
        T = self.type
        lw = max(1.0, float(self.ctx.hairline_px))
        gap = float(self.ctx.layout_gap("column_gap_px"))
        rail_w = min(max(220.0, w * 0.24), self.ctx.col(4), max(0.0, w - gap - 160.0))
        pad_rail = self.d(14)
        if rail_w < max(80.0, 2 * pad_rail + 2.0):
            rail_w = 0.0
        quote_w = max(1.0, w - (rail_w + gap if rail_w else 0.0))
        rx = x + quote_w + (gap if rail_w else 0.0)
        label = element.title.strip() or "QUOTE"
        label_h = round(T["caption"] * 1.25)
        attr = element.caption.strip()
        rule_t = max(3.0, lw + 1.0)
        if rail_w > 0:
            s.shape(rx, y, rail_w, h, fill="rule", role="pull-quote-rail")
            s.vline(rx - gap / 2.0, y, h, "accent", max(2.0, lw + 1.0), role="pull-quote-rule")
            s.hline(x, y, quote_w, "ink", rule_t, role="pull-quote-rule")
            quote_top = y + self.d(22)
            quote_h = max(1.0, h - self.d(22))
            pad = pad_rail
            px, pw = rx + pad, max(1.0, rail_w - 2 * pad)
            label_y = y
        else:
            s.hline(x, y, w, "ink", rule_t, role="pull-quote-rule")
            pad = self.d(8)
            px, pw = x, max(1.0, w)
            label_y = y + rule_t + self.d(8)
        label_size = self.fit(
            label, pw, label_h, T["caption"], T["footnote"], 1.2, single_line=True
        )
        self._put_txt(s, px, label_y, pw, label_h, label, "pull-quote-label", label_size,
                      font="mono", weight="label", lh=1.2)
        below = max(0.0, y + h - (label_y + label_h) - self.d(16))
        a_avail = below if rail_w > 0 else below * 0.32
        actual = 0.0
        if attr and a_avail >= 1.0:
            attr_text, size_a, actual = self._fit_text_box(
                attr, pw, a_avail, T["body"], T["footnote"], 1.35
            )
            if attr_text and actual > 0:
                self._put_txt(s, px, y + h - actual, pw, actual, attr_text,
                              "pull-quote-attribution", size_a, font="mono", lh=1.35)
        if rail_w == 0:
            quote_top = label_y + label_h + self.d(10)
            quote_h = max(0.0, y + h - actual - (self.d(10) if actual > 0 else 0.0) - quote_top)
        if quote_h > 1.0:
            lh = 1.2
            qtext = element.text
            size = self.fit(qtext, quote_w, quote_h, T["section"], T["item_name"], lh)
            orig_lines = _wrapped_line_count(qtext, quote_w, float(size), 0.0)
            if orig_lines > 1:
                candidate = self._split_quote_clause(qtext)
                if candidate != qtext:
                    csize = self.fit(
                        candidate, quote_w, quote_h, T["section"], T["item_name"], lh
                    )
                    clines = _wrapped_line_count(candidate, quote_w, float(csize), 0.0)
                    if (
                        (csize > size or (csize == size and clines <= orig_lines))
                        and self.est(candidate, quote_w, csize, lh) <= quote_h
                    ):
                        qtext, size = candidate, csize
            th = min(quote_h, self.fit_height(qtext, quote_w, size, lh, max_h=quote_h))
            self._put_txt(s, x, quote_top + max(0.0, (quote_h - th) / 2.0), quote_w, th,
                          qtext, "pull-quote-text", size, font="display",
                          weight="heading", valign="middle", lh=lh)
        s.hline(x, y + h, quote_w, "rule", lw, role="pull-quote-rule")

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
        pairs = element.pairs
        if not pairs or h <= 1:
            return
        n = len(pairs)
        lw = max(1.0, float(self.ctx.hairline_px))
        W, T = self.weights, self.type
        if n <= 4:
            base = self.d(12) + self.d(16)
            if h <= base + 2.0:
                return
            mark = min(max(T["caption"] * 2.2, h * 0.20), T["item_name"] * 2.2)
            mark = min(mark, max(1.0, h - base - 2.0))
            lh: float = round(T["caption"] * 1.25)
            lh = min(lh, max(1.0, h - base - mark))
            band_h = min(lh + base + mark, max(1.0, h))
            ns = max(1, min(T["caption"], _round_int(mark * 0.8)))
            col_w = w / n
            track_y = y + lh + self.d(12) + mark / 2.0
            s.shape(x, y, w, band_h, fill="rule", role="timeline-band")
            if n > 1:
                s.hline(
                    x + col_w / 2.0, track_y, w - col_w, "ink", max(2.0, lw),
                    role="timeline-rule",
                )
            body_top = y + band_h + self.d(12)
            body_h = y + h - body_top
            for i, pair in enumerate(pairs):
                cx = x + col_w * (i + 0.5)
                first = i == 0
                s.shape(
                    cx - mark / 2.0, track_y - mark / 2.0, mark, mark,
                    fill="accent" if first else "surface",
                    stroke="accent" if first else "ink", stroke_px=lw,
                    role="timeline-step-marker",
                )
                s.text(
                    cx - mark / 2.0, track_y - mark / 2.0, mark, mark, f"{i + 1:02d}",
                    font="mono", size=ns, color="on_accent" if first else "ink",
                    weight=W["label"], align="center", valign="middle",
                    line_height=1.1, role="timeline-step",
                )
                cw = max(60.0, col_w - self.d(16))
                lx = cx - cw / 2.0
                s.text(
                    lx, y, cw, lh, pair.label, font="mono",
                    size=self.fit(
                        pair.label, cw, lh, T["caption"], T["footnote"], 1.2,
                        single_line=True,
                    ),
                    color="ink", weight=W["label"], align="center", line_height=1.2,
                    role="timeline-time",
                )
                if body_h > 1.0:
                    nh = (
                        min(body_h * 0.32, self.est(pair.note, cw, T["footnote"], 1.3) + 2,
                            max(0.0, body_h - self.d(8) - 1.0))
                        if pair.note else 0.0
                    )
                    vh = max(1.0, body_h - (nh + self.d(8) if nh > 0 else 0.0))
                    vtext, vs, va = self._fit_text_box(
                        pair.value, cw, vh, T["body"], T["footnote"], 1.35
                    )
                    block = va + (self.d(8) + nh if nh > 0 else 0.0)
                    top = body_top + max(0.0, (body_h - block) / 2.0)
                    if vtext and va > 0:
                        s.text(
                            lx, top, cw, va, vtext, font="body", size=vs, color="ink",
                            weight=W["body"], align="center", line_height=1.35,
                            role="timeline-body",
                        )
                    if pair.note and nh > 0:
                        s.text(
                            lx, top + va + self.d(8), cw, nh, pair.note, font="mono",
                            size=T["footnote"], color="muted", weight=W["body"],
                            align="center", line_height=1.3, role="timeline-note",
                        )
            return
        cols = 2 if (w >= self.d(720) and n >= 5) else 1
        per_col = -(-n // cols)
        usable_h = max(1.0, h - self.d(8))
        row_h = usable_h / per_col
        mark = min(T["caption"] * 1.8, row_h * 0.55)
        ns = min(T["caption"], max(T["footnote"], _round_int(mark * 0.5)))
        lane_w = w / cols
        lh = float(round(T["caption"] * 1.25))
        lane_gap = self.d(24) if cols > 1 else 0.0
        for col in range(cols):
            lane_x = x + col * lane_w
            indices = [i for i in range(n) if i // per_col == col]
            if not indices:
                continue
            rail_x = lane_x + mark / 2.0
            first_row = indices[0] % per_col
            last_row = indices[-1] % per_col
            first_cy = y + row_h * (first_row + 0.5)
            last_cy = y + row_h * (last_row + 0.5)
            s.shape(
                lane_x, y, mark + self.d(16), usable_h, fill="rule", role="timeline-band"
            )
            if last_cy > first_cy:
                s.vline(
                    rail_x, first_cy, last_cy - first_cy, "ink", max(2.0, lw),
                    role="timeline-rule",
                )
            tx = lane_x + mark + self.d(20)
            tw = max(60.0, lane_x + lane_w - lane_gap - tx)
            for i in indices:
                pair = pairs[i]
                row = i % per_col
                cy = y + row_h * (row + 0.5)
                first = i == 0
                s.shape(
                    rail_x - mark / 2.0, cy - mark / 2.0, mark, mark,
                    fill="accent" if first else "surface",
                    stroke="accent" if first else "ink", stroke_px=lw,
                    role="timeline-step-marker",
                )
                s.text(
                    rail_x - mark / 2.0, cy - mark / 2.0, mark, mark, f"{i + 1:02d}",
                    font="mono", size=ns,
                    color="on_accent" if first else "ink", weight=W["label"],
                    align="center", valign="middle", line_height=1.1, role="timeline-step",
                )
                gap = self.d(4)
                ltext, lsize, lheight = self._fit_text_box(
                    pair.label, tw, min(lh, row_h), T["caption"], T["footnote"], 1.2
                )
                rem = max(0.0, row_h - (lheight + gap if ltext else 0.0))
                ncap = (
                    min(row_h * 0.28, self.est(pair.note, tw, T["footnote"], 1.3) + 2)
                    if pair.note else 0.0
                )
                ntext, nh_used = "", 0.0
                if pair.note and rem > gap:
                    ntext, _, nh_used = self._fit_text_box(
                        pair.note, tw, min(ncap, rem - gap), T["footnote"], T["footnote"], 1.3
                    )
                vmax = max(0.0, rem - (gap + nh_used if ntext else 0.0))
                vtext, vs, va = self._fit_text_box(
                    pair.value, tw, vmax, T["body"], T["footnote"], 1.32
                )
                if not vtext and ntext:
                    ntext, nh_used = "", 0.0
                    vtext, vs, va = self._fit_text_box(
                        pair.value, tw, rem, T["body"], T["footnote"], 1.32
                    )
                block_h = min(
                    row_h, (lheight + gap if ltext else 0.0) + va
                    + (gap + nh_used if ntext else 0.0)
                )
                top = cy - block_h / 2.0
                if ltext:
                    s.text(tx, top, tw, lheight, ltext, font="mono", size=lsize,
                           color="ink", weight=W["label"], line_height=1.2,
                           role="timeline-time")
                if vtext and va > 0:
                    s.text(tx, top + (lheight + gap if ltext else 0.0), tw, va, vtext,
                           font="body", size=vs, color="ink", weight=W["body"],
                           line_height=1.32, role="timeline-body")
                if ntext and nh_used > 0:
                    s.text(tx, top + (lheight + gap if ltext else 0.0) + va + gap, tw,
                           nh_used, ntext, font="mono", size=T["footnote"], color="muted",
                           weight=W["body"], line_height=1.3, role="timeline-note")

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
            body_text = body
            if _wrapped_line_count(body, inner_w, float(body_size), 0.0) > 1:
                body_text = style._wrap_title_text(body, inner_w, body_size)
                if style.est(body_text, inner_w, body_size, 1.35) > value_h:
                    body_size = style.fit(
                        body, inner_w, value_h, style.type["body"],
                        style.type["footnote"], 1.35,
                    )
                    body_text = style._wrap_title_text(body, inner_w, body_size)
                    while (
                        body_size > style.type["footnote"]
                        and style.est(body_text, inner_w, body_size, 1.35) > value_h
                    ):
                        body_size = max(style.type["footnote"], body_size - 1)
                        body_text = style._wrap_title_text(body, inner_w, body_size)
            body_h_final = min(
                value_h, style.fit_height(body_text, inner_w, body_size, 1.35, max_h=value_h)
            )
            s.text(
                x + pad,
                value_top,
                inner_w,
                body_h_final,
                body_text,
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
        title_text, size = self._fit_cover_title(slide.title, title_w, max_title_h, 1.08)
        title_h = self.fit_height(title_text, title_w, size, 1.08, max_h=max_title_h)
        s.text(
            x,
            title_top,
            title_w,
            title_h,
            title_text,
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
        col_gap = self.ctx.layout_gap("column_gap_px")
        cols = 2 if n > 6 else 1
        centered = False
        if n == 4:
            half_w = (w - col_gap) / 2
            half_body = max(40.0, half_w - min(64.0, half_w * 0.14) - self.d(14))
            if all(
                _line_width_px(item, self.type["body"]) <= half_body * 1.1
                for item in element.items
            ):
                cols = 2
                centered = True
        rows = math.ceil(n / cols)
        col_w = (w - col_gap * (cols - 1)) / cols
        row_h = h / rows
        if row_h - self.d(8) < self.type["footnote"] * 1.4 + 2:
            self._single_bullet(s, element, x, y, w, h, "bullet", "middle" if centered else "top")
            return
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
                valign="middle" if centered else "top",
                role="bullet-number",
            )
            body_x = cx + num_w + self.d(14)
            body_w = max(40.0, col_w - num_w - self.d(14))
            body_h = max(1.0, row_h - self.d(8))
            item_text, b_size, _ = self._fit_text_box(
                item, body_w, body_h, self.type["body"], self.type["footnote"], 1.4
            )
            if item_text:
                s.text(
                    body_x, cy + self.d(4), body_w, body_h, item_text, font="body",
                    size=b_size, color="ink", weight=self.weights["body"],
                    line_height=1.4, valign="middle" if centered else "top", role="bullet",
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
        title_text, size = self._fit_cover_title(slide.title, title_w, max_h, 1.02)
        title_h = self.fit_height(title_text, title_w, size, 1.02, max_h=max_h)
        s.text(
            x,
            title_top,
            title_w,
            title_h,
            title_text,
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
            if cell_h - self.d(12) - _round_int(self.type["caption"] * 1.25) - self.d(8) < (
                self.type["footnote"] * 1.4 + 2
            ):
                self._single_bullet(s, element, x, y, w, h, "point")
                return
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
                item_text, b_size, _ = self._fit_text_box(
                    item, cell_w, body_h, max_px, self.type["footnote"], 1.4
                )
                if item_text:
                    s.text(
                        cx, body_top, cell_w, body_h, item_text, font="body",
                        size=b_size, color="ink", weight=self.weights["body"],
                        line_height=1.4, role="point",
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
        if cell_h - self.d(10) - _round_int(self.type["caption"] * 1.25) - self.d(6) < (
            self.type["footnote"] * 1.4 + 2
        ):
            self._single_bullet(s, element, x, y, w, h, "step")
            return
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
            item_text, b_size, _ = self._fit_text_box(
                item, cell_w, body_h, self.type["body"], self.type["footnote"], 1.4
            )
            if item_text:
                s.text(
                    cx, body_top, cell_w, body_h, item_text, font="body", size=b_size,
                    color="ink", weight=self.weights["body"], line_height=1.4, role="step",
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


def _field_value(obj: Any, key: str, default: Any = None) -> Any:
    if isinstance(obj, Mapping):
        return obj.get(key, default)
    return getattr(obj, key, default)


def _extract_brand_payload(brand_tokens: Any) -> dict[str, Any] | None:
    if brand_tokens is None:
        return None
    origin_raw = _field_value(brand_tokens, "origin")
    tokens_field = _field_value(brand_tokens, "tokens")
    metadata_raw = _field_value(brand_tokens, "metadata")
    if origin_raw is not None or tokens_field is not None:
        if origin_raw is None and _field_value(brand_tokens, "style_id") is not None:
            return None
        if origin_raw is not None and str(origin_raw) not in BRAND_ORIGINS:
            return None
        source = tokens_field if tokens_field is not None else brand_tokens
        origin = str(origin_raw) if origin_raw is not None else None
    else:
        source = brand_tokens
        origin = None
    palette_raw = _field_value(source, "palette")
    fonts_raw = _field_value(source, "fonts")
    canvas_width = _field_value(source, "canvas_width_in")
    canvas_height = _field_value(source, "canvas_height_in")
    if canvas_width is None or canvas_height is None:
        canvas_raw = _field_value(source, "canvas")
        if isinstance(canvas_raw, Mapping):
            if canvas_width is None:
                canvas_width = canvas_raw.get("width_in", canvas_raw.get("width"))
            if canvas_height is None:
                canvas_height = canvas_raw.get("height_in", canvas_raw.get("height"))
    if not isinstance(palette_raw, Mapping) and not isinstance(fonts_raw, Mapping):
        raise DesignValidationError(
            "brand_tokens 必须包含 palette 或 fonts 映射", field="brand_tokens"
        )
    metadata: dict[str, Any] = {}
    raw_meta: Any = metadata_raw
    if raw_meta is not None and hasattr(raw_meta, "to_dict"):
        raw_meta = raw_meta.to_dict()
    if isinstance(raw_meta, Mapping):
        for key in (
            "source_kind",
            "brand_detected",
            "theme_name",
            "slide_count",
            "master_count",
            "layout_count",
        ):
            value = raw_meta.get(key)
            if value is None:
                continue
            metadata[key] = (
                _sanitize_report_fragment(value, 200)
                if isinstance(value, str)
                else value
            )
    master_raw = raw_meta.get("master") if isinstance(raw_meta, Mapping) else None
    if master_raw is None:
        master_raw = _field_value(brand_tokens, "master")
    return {
        "origin": origin,
        "palette": palette_raw if isinstance(palette_raw, Mapping) else None,
        "fonts": fonts_raw if isinstance(fonts_raw, Mapping) else None,
        "canvas_width_in": canvas_width,
        "canvas_height_in": canvas_height,
        "metadata": metadata,
        "master": master_raw if isinstance(master_raw, Mapping) else None,
    }


def _normalize_brand_palette(
    raw: Any, field_name: str, *, strict_keys: bool = True
) -> dict[str, str]:
    if not isinstance(raw, Mapping):
        raise DesignValidationError("色板必须是映射", field=field_name)
    result: dict[str, str] = {}
    for key, value in raw.items():
        if not isinstance(key, str) or (strict_keys and key not in PALETTE_KEYS):
            raise DesignValidationError(
                f"未知 palette token {key!r}", field=f"{field_name}.{key}"
            )
        if not isinstance(value, str):
            raise DesignValidationError("颜色必须是十六进制字符串", field=f"{field_name}.{key}")
        result[key] = normalize_hex_color(value, f"{field_name}.{key}")
    return result


def _validate_brand_fonts(raw: Any, field_name: str) -> dict[str, Any]:
    if not isinstance(raw, Mapping):
        raise DesignValidationError("字体覆盖必须是映射", field=field_name)
    result: dict[str, Any] = {}
    for key, value in raw.items():
        if key not in _BRAND_FONT_ROLES:
            raise DesignValidationError(
                f"未知字体角色 {key!r}，可选 {_BRAND_FONT_ROLES}", field=f"{field_name}.{key}"
            )
        if isinstance(value, str):
            text = ensure_str(value, f"{field_name}.{key}").strip()
            if not text:
                raise DesignValidationError("字体名不能为空", field=f"{field_name}.{key}")
            result[key] = [text]
        elif isinstance(value, (list, tuple)):
            names = [
                ensure_str(item, f"{field_name}.{key}[{idx}]").strip()
                for idx, item in enumerate(value)
            ]
            if not names or any(not item for item in names):
                raise DesignValidationError("字体列表不得为空", field=f"{field_name}.{key}")
            result[key] = names
        else:
            raise DesignValidationError(
                "字体值必须是字符串或字符串数组", field=f"{field_name}.{key}"
            )
    return result


def _validate_override_canvas_policy(width: float, height: float) -> None:
    ratio = width / height
    if (
        abs(ratio - _BRAND_CANVAS_ASPECT) / _BRAND_CANVAS_ASPECT
        > _BRAND_CANVAS_ASPECT_TOLERANCE
    ):
        raise DesignValidationError(
            "overrides 画布宽高比必须为 16:9（±0.5%）", field="overrides.canvas"
        )
    if width + 1e-9 < _BRAND_CANVAS_MIN_WIDTH_IN:
        raise DesignValidationError(
            f"overrides 画布宽度不得小于 {_BRAND_CANVAS_MIN_WIDTH_IN:g}in",
            field="overrides.canvas",
        )
    if width > _BRAND_CANVAS_MAX_WIDTH_IN + 1e-9:
        raise DesignValidationError(
            f"overrides 画布宽度不得大于 {_BRAND_CANVAS_MAX_WIDTH_IN:g}in",
            field="overrides.canvas",
        )


def _extract_brand_overrides(
    overrides: Any,
) -> tuple[dict[str, str] | None, dict[str, Any] | None, tuple[float, float] | None]:
    if overrides is None:
        return None, None, None
    if not isinstance(overrides, Mapping):
        raise DesignValidationError("overrides 必须是映射", field="overrides")
    if not overrides:
        return None, None, None
    keys = set(overrides)
    if keys <= set(PALETTE_KEYS):
        return _normalize_brand_palette(overrides, "overrides"), None, None
    allowed = {"palette", "fonts", "canvas", "canvas_width_in", "canvas_height_in"}
    unknown = sorted(str(key) for key in keys - allowed)
    if unknown:
        raise DesignValidationError(
            f"overrides 存在未知字段：{', '.join(unknown)}", field="overrides"
        )
    palette = (
        _normalize_brand_palette(overrides["palette"], "overrides.palette")
        if "palette" in overrides
        else None
    )
    fonts = (
        _validate_brand_fonts(overrides["fonts"], "overrides.fonts")
        if "fonts" in overrides
        else None
    )
    width = overrides.get("canvas_width_in")
    height = overrides.get("canvas_height_in")
    if "canvas" in overrides:
        canvas_raw = overrides["canvas"]
        if not isinstance(canvas_raw, Mapping) or set(canvas_raw) != {"width_in", "height_in"}:
            raise DesignValidationError(
                "overrides.canvas 必须且只能包含 width_in/height_in", field="overrides.canvas"
            )
        width = canvas_raw["width_in"]
        height = canvas_raw["height_in"]
    canvas: tuple[float, float] | None = None
    if width is not None or height is not None:
        if width is None or height is None:
            raise DesignValidationError(
                "overrides 画布需同时提供 width_in 与 height_in", field="overrides.canvas"
            )
        if isinstance(width, bool) or isinstance(height, bool):
            raise DesignValidationError("画布尺寸必须是数值", field="overrides.canvas")
        try:
            w_val = float(width)
            h_val = float(height)
        except (TypeError, ValueError):
            raise DesignValidationError(
                "画布尺寸必须是数值", field="overrides.canvas"
            ) from None
        if not (math.isfinite(w_val) and math.isfinite(h_val)) or not (
            1.0 <= w_val <= 100.0 and 1.0 <= h_val <= 100.0
        ):
            raise DesignValidationError(
                "画布尺寸必须在 1..100 英寸安全范围", field="overrides.canvas"
            )
        _validate_override_canvas_policy(w_val, h_val)
        canvas = (w_val, h_val)
    return palette, fonts, canvas


def _contrast_failures(palette: Mapping[str, str]) -> list[tuple[str, str, float, float]]:
    failures: list[tuple[str, str, float, float]] = []
    for foreground, background, minimum in _BRAND_CONTRAST_CHECKS:
        ratio = contrast_ratio(palette[foreground], palette[background])
        if ratio + 1e-9 < minimum:
            failures.append((foreground, background, minimum, ratio))
    return failures


def _describe_contrast_failures(
    failures: Sequence[tuple[str, str, float, float]], limit: int = 3
) -> str:
    parts = [
        f"{fg}/{bg} {ratio:.2f}<{minimum:.1f}"
        for fg, bg, minimum, ratio in failures[:limit]
    ]
    if len(failures) > limit:
        parts.append(f"等 {len(failures)} 项")
    return "；".join(parts)


def _repair_palette(
    candidate: Mapping[str, str], base: Mapping[str, str]
) -> tuple[dict[str, str] | None, tuple[str, ...]]:
    repaired = dict(candidate)
    replaced: list[str] = []
    seen = {tuple(sorted(repaired.items()))}
    secondary_bg = {"surface", "panel", "rule", "accent_alt"}
    for _ in range(len(_BRAND_CONTRAST_CHECKS) * 2 + 2):
        failures = _contrast_failures(repaired)
        if not failures:
            return repaired, tuple(replaced)
        foreground, background, minimum, _ratio = failures[0]
        options: list[tuple[str, str]] = []
        if foreground == "background" and background in secondary_bg:
            if repaired[background] != base[background]:
                options.append((background, base[background]))
        if (
            foreground == "on_accent"
            and background in secondary_bg
            and repaired[background] != base[background]
        ):
            options.append((background, base[background]))
        if repaired[foreground] != base[foreground]:
            options.append((foreground, base[foreground]))
        if foreground == "on_accent":
            for color in ("FFFFFF", "000000"):
                if (
                    color != repaired[foreground]
                    and contrast_ratio(color, repaired[background]) + 1e-9 >= minimum
                ):
                    options.append((foreground, color))
        if background in secondary_bg and repaired[background] != base[background]:
            if (background, base[background]) not in options:
                options.append((background, base[background]))
        if not options:
            return None, ()
        chosen: tuple[str, str] | None = None
        for token, value in options:
            trial = dict(repaired)
            trial[token] = value
            if contrast_ratio(trial[foreground], trial[background]) + 1e-9 >= minimum:
                chosen = (token, value)
                break
        if chosen is None:
            best_ratio = -1.0
            best_option: tuple[str, str] | None = None
            for token, value in options:
                trial = dict(repaired)
                trial[token] = value
                ratio = contrast_ratio(trial[foreground], trial[background])
                if ratio > best_ratio:
                    best_ratio = ratio
                    best_option = (token, value)
            chosen = best_option
        if chosen is None:
            return None, ()
        repaired[chosen[0]] = chosen[1]
        if chosen[0] not in replaced:
            replaced.append(chosen[0])
        state = tuple(sorted(repaired.items()))
        if state in seen:
            return None, ()
        seen.add(state)
    return None, ()


def _canonical_allowed_font(name: str, allowed: Sequence[str]) -> str | None:
    if not _is_font_name_allowed(name):
        return None
    target = normalize_font_name(name)
    for alias in allowed:
        if _is_font_name_allowed(alias) and normalize_font_name(alias) == target:
            return alias
    for alias in _YAH_ALLOWED_FONTS:
        if normalize_font_name(alias) == target:
            return alias
    return None


def _is_font_name_allowed(name: str) -> bool:
    if not isinstance(name, str):
        return False
    text = name.strip()
    if not text or any(ord(ch) < 0x20 or ord(ch) == 0x7F for ch in text):
        return False
    return is_font_family_allowed(text)


def _is_generic_family(name: str) -> bool:
    return name in {"serif", "sans-serif", "monospace", "system-ui"}


def _brand_font_stack(
    role: str,
    requested: Sequence[str],
    fallbacks: Sequence[str],
    allowed: Sequence[str],
    base_stack: Sequence[str],
    warnings: list[str],
) -> tuple[tuple[str, ...] | None, str]:
    primary = requested[0].strip() if requested else ""
    if not primary:
        return None, ""
    canonical = _canonical_allowed_font(primary, allowed)
    if canonical is None:
        safe_primary = _sanitize_report_fragment(primary, 120)
        warnings.append(
            f"品牌字体 {safe_primary} 不在允许字体清单（Microsoft YaHei 体系），"
            f"角色 {role} 回退内置风格字体栈"
        )
        return None, safe_primary
    stack: list[str] = [canonical]
    for name in requested[1:]:
        extra = _canonical_allowed_font(name, allowed)
        if extra is not None and extra not in stack:
            stack.append(extra)
    for name in fallbacks:
        extra = _canonical_allowed_font(name, allowed)
        if extra is not None and extra not in stack:
            stack.append(extra)
    for name in base_stack:
        if _is_generic_family(name):
            continue
        if name not in stack:
            stack.append(name)
    generic = base_stack[-1] if base_stack and _is_generic_family(base_stack[-1]) else None
    if generic is None:
        generic = "monospace" if role == "mono" else "sans-serif"
    stack.append(generic)
    return tuple(stack), primary


def _resolve_brand_canvas(
    width_raw: Any,
    height_raw: Any,
    *,
    warnings: list[str],
    explicit: bool,
) -> tuple[float | None, float | None, bool, str | None]:
    if width_raw is None and height_raw is None:
        return None, None, False, "missing"
    if isinstance(width_raw, bool) or isinstance(height_raw, bool):
        if explicit:
            raise DesignValidationError("画布尺寸必须是数值", field="overrides.canvas")
        warnings.append("品牌 tokens 画布尺寸非法，未采用，回退默认画布")
        return None, None, False, "invalid"
    try:
        width = float(width_raw)
        height = float(height_raw)
    except (TypeError, ValueError):
        if explicit:
            raise DesignValidationError("画布尺寸必须是数值", field="overrides.canvas") from None
        warnings.append("品牌 tokens 画布尺寸非法，未采用，回退默认画布")
        return None, None, False, "invalid"
    if not (math.isfinite(width) and math.isfinite(height)) or not (
        1.0 <= width <= 100.0 and 1.0 <= height <= 100.0
    ):
        if explicit:
            raise DesignValidationError(
                "画布尺寸必须在 1..100 英寸安全范围", field="overrides.canvas"
            )
        warnings.append("品牌 tokens 画布尺寸超出安全范围，未采用，回退默认画布")
        return None, None, False, "invalid"
    ratio = width / height
    if abs(ratio - _BRAND_CANVAS_ASPECT) / _BRAND_CANVAS_ASPECT > _BRAND_CANVAS_ASPECT_TOLERANCE:
        warnings.append(
            f"品牌画布 {width:g}×{height:g}in 宽高比非 16:9，"
            "STYLE-002 固定 1920×1080 布局未采用，回退默认画布"
        )
        return width, height, False, "aspect_mismatch"
    if width + 1e-9 < _BRAND_CANVAS_MIN_WIDTH_IN:
        warnings.append(
            f"品牌画布 {width:g}×{height:g}in 小于安全下限 "
            f"{_BRAND_CANVAS_MIN_WIDTH_IN:g}in"
            "（投影级字号下限），未采用，回退默认画布"
        )
        return width, height, False, "too_small"
    if width > _BRAND_CANVAS_MAX_WIDTH_IN + 1e-9:
        warnings.append(
            f"品牌画布 {width:g}×{height:g}in 超出安全上限 "
            f"{_BRAND_CANVAS_MAX_WIDTH_IN:g}in，未采用，回退默认画布"
        )
        return width, height, False, "too_large"
    return width, height, True, None


def _hx(color: str) -> str:
    raw = color.strip()
    if not re.fullmatch(r"#?[0-9A-Fa-f]{6}", raw):
        raise DesignValidationError("颜色必须是 #RRGGBB", field="color")
    return "#" + normalize_hex_color(raw, "color")


def _validate_master_colors(master, palette, warnings) -> dict[str, Any]:
    out = normalize_master_blueprint(master)

    def fails(fg, bg) -> bool:
        return contrast_ratio(_hx(str(fg)), _hx(str(bg))) + 1e-9 < 4.5

    typo = out.get("typography") or {}
    text_colors = [palette["ink"], palette["muted"], *typo.values()]

    def bg_ok(bg) -> bool:
        return not any(fails(c, bg) for c in text_colors)

    if out.get("background") and not bg_ok(out["background"]):
        out["background"] = None
        warnings.append("背景对比度不足，回退")
    for role, entry in out.get("roles", {}).items():
        if entry.get("background") and not bg_ok(entry["background"]):
            entry.pop("background")
            warnings.append(f"版式 {role} 对比度不足，回退")
    base_bg = out.get("background") or palette["background"]
    effective_bgs = [base_bg] + [
        entry.get("background") or base_bg for entry in out.get("roles", {}).values()
    ]
    for key in list(typo):
        if any(fails(typo[key], bg) for bg in effective_bgs):
            typo.pop(key)
            warnings.append(f"字色 {key} 对比度不足，回退")
    out["typography"] = typo
    return out


def _apply_master_inheritance(layouts, ctx) -> None:
    master = ctx.brand.master
    if not master or not (
        master.get("background") or master.get("logo")
        or master.get("typography") or master.get("roles")
    ):
        return
    typo = master.get("typography", {})
    for cv in layouts:
        entry = master.get("roles", {}).get(cv.bridge_role, {})
        bg = entry.get("background") or master.get("background")
        if bg:
            created = cv.shape(0, 0, HTML_DECK_WIDTH_PX, HTML_DECK_HEIGHT_PX,
                               fill=_hx(str(bg)), role="brand-background")
            if created is not None:
                cv.shapes.remove(created)
                cv.shapes.insert(0, created)
        eff = _hx(str(bg if bg else ctx.palette["background"]))
        logo = entry.get("logo") or master.get("logo")
        if isinstance(logo, Mapping):
            x = float(logo["x"]) * HTML_DECK_WIDTH_PX
            y = float(logo["y"]) * HTML_DECK_HEIGHT_PX
            w = float(logo["w"]) * HTML_DECK_WIDTH_PX
            h = float(logo["h"]) * HTML_DECK_HEIGHT_PX
            if logo.get("kind") == "placeholder":
                cv.shape(x, y, w, h, stroke=ctx.palette["rule"], stroke_px=2.0,
                         radius_px=8.0, role="brand-logo-placeholder", kind_hint="rounded_rect")
            else:
                kind = str(logo.get("shape_kind", "rect"))
                fill = _hx(str(logo["fill"])) if logo.get("fill") else None
                line = _hx(str(logo["line"])) if logo.get("line") else None
                pt = float(logo.get("line_width_pt", 0.0))
                if line and pt <= 0:
                    pt = 0.75
                width = pt * ctx.px_per_pt
                dashed = bool(logo.get("dashed"))
                if kind == "line":
                    cv.line(x, y, x + w, y + h, line or fill or ctx.palette["rule"],
                            max(1.0, width), dashed=dashed, role="brand-logo-line")
                else:
                    factor = 0.5 if kind == "circle" else (0.12 if kind == "rounded_rect" else 0.0)
                    cv.shape(x, y, w, h, fill=fill, stroke=line, stroke_px=max(0.0, width),
                             dashed=dashed, radius_px=min(w, h) * factor,
                             role="brand-logo", kind_hint=kind)
        out = []
        for t in cv.texts:
            color = t.color
            lit = None
            if t.role == "title":
                lit = typo.get("title")
            elif color in ("ink", "muted"):
                lit = typo.get("body")
            elif color in ("accent", "accent_alt"):
                lit = typo.get("emphasis")
            if lit and contrast_ratio(_hx(str(lit)), eff) + 1e-9 >= 4.5:
                color = _hx(str(lit))
            out.append(t if color == t.color else replace(t, color=color))
        cv.texts = out


def _resolve_brand_style(
    style_id: str,
    template: HtmlTemplate,
    stylepack: StylePack,
    brand_tokens: Any,
    overrides: Any,
) -> BrandInjection:
    base_palette = {
        key: normalize_hex_color(stylepack.tokens.palette[key], f"palette.{key}")
        for key in PALETTE_KEYS
    }
    base_fonts = {role: tuple(template.fonts[role]) for role in _BRAND_FONT_ROLES}
    payload = _extract_brand_payload(brand_tokens)
    override_palette, override_fonts, override_canvas = _extract_brand_overrides(overrides)
    warnings: list[str] = []

    payload_palette = None
    payload_fonts: Mapping[str, Any] | None = None
    payload_canvas: tuple[Any, Any] = (None, None)
    metadata: dict[str, Any] = {}
    origin: str | None = None
    if payload is not None:
        origin = payload["origin"]
        metadata = dict(payload["metadata"])
        if payload["palette"] is not None:
            payload_palette = _normalize_brand_palette(payload["palette"], "brand_tokens.palette")
        if payload["fonts"] is not None:
            payload_fonts = payload["fonts"]
        payload_canvas = (payload["canvas_width_in"], payload["canvas_height_in"])

    has_override = bool(override_palette or override_fonts or override_canvas)
    applied = payload is not None or has_override
    if origin is None and applied:
        origin = "overrides" if payload is None else "brand_tokens"

    palette = dict(base_palette)
    palette_source = "stylepack"
    palette_replaced: tuple[str, ...] = ()
    candidate_palette: dict[str, str] | None = None
    if payload is not None and payload_palette is None:
        warnings.append("品牌 tokens 未提供色板，保留内置风格默认色板")
    if payload_palette is not None:
        missing = [key for key in PALETTE_KEYS if key not in payload_palette]
        if missing:
            warnings.append(
                "品牌色板缺少 token：" + ", ".join(missing) + "，已回退内置风格默认值"
            )
        candidate_palette = dict(base_palette)
        candidate_palette.update(payload_palette)
        palette_source = "brand"
    if override_palette is not None:
        if candidate_palette is None:
            candidate_palette = dict(base_palette)
        candidate_palette.update(override_palette)
        palette_source = "overrides"
    if candidate_palette is not None:
        failures = _contrast_failures(candidate_palette)
        if not failures:
            palette = candidate_palette
        else:
            repaired, replaced = _repair_palette(candidate_palette, base_palette)
            if repaired is not None:
                palette = repaired
                palette_replaced = replaced
                palette_source = f"{palette_source}_repaired"
                warnings.append(
                    "注入色板 WCAG 对比度不足（"
                    + _describe_contrast_failures(failures)
                    + "），已按安全规则回退修正 token："
                    + (", ".join(replaced) if replaced else "无")
                    + f"（内置风格 {style_id} 安全值），最终色板满足 WCAG 对比度"
                )
            else:
                palette = dict(base_palette)
                palette_source = "safe_fallback"
                warnings.append(
                    "注入色板 WCAG 对比度不足（"
                    + _describe_contrast_failures(failures)
                    + f"），已整体回退内置风格 {style_id} 安全色板"
                )

    requested_fonts: dict[str, list[str]] = {}
    if payload_fonts is not None:
        missing_roles = [
            role
            for role in _BRAND_FONT_ROLES
            if not isinstance(payload_fonts.get(role), (str, list, tuple))
            or not str(payload_fonts.get(role, "")).strip()
        ]
        if missing_roles:
            warnings.append(
                "品牌字体缺少角色：" + ", ".join(missing_roles) + "，对应角色回退内置风格字体栈"
            )
        for role in _BRAND_FONT_ROLES:
            raw_role = payload_fonts.get(role)
            if isinstance(raw_role, str) and raw_role.strip():
                requested_fonts[role] = [raw_role.strip()]
            elif isinstance(raw_role, (list, tuple)):
                names = [
                    item.strip()
                    for item in raw_role
                    if isinstance(item, str) and item.strip()
                ]
                if names:
                    requested_fonts[role] = names
        allowed_raw = payload_fonts.get("allowed")
    elif override_fonts is None and payload is not None:
        warnings.append("品牌 tokens 未提供字体家族，保留内置风格字体栈")
        allowed_raw = None
    else:
        allowed_raw = None
    if payload_fonts is not None:
        allowed_values = (
            allowed_raw if isinstance(allowed_raw, (list, tuple)) else _YAH_ALLOWED_FONTS
        )
        allowed_list = [
            item.strip()
            for item in allowed_values
            if isinstance(item, str) and item.strip()
        ]
        fallbacks_raw = payload_fonts.get("fallbacks")
        fallbacks_values = (
            fallbacks_raw if isinstance(fallbacks_raw, (list, tuple)) else []
        )
        fallbacks_list = [
            item.strip()
            for item in fallbacks_values
            if isinstance(item, str) and item.strip()
        ]
        strategy_raw = payload_fonts.get("strategy")
        font_strategy = (
            redact_report_text(str(strategy_raw)) if isinstance(strategy_raw, str) else ""
        )
    else:
        allowed_list = list(_YAH_ALLOWED_FONTS)
        fallbacks_list = []
        font_strategy = ""
    if override_fonts is not None:
        requested_fonts.update(override_fonts)

    fonts = dict(base_fonts)
    font_families = {role: base_fonts[role][0] for role in _BRAND_FONT_ROLES}
    applied_roles = 0
    fallback_roles = 0
    if requested_fonts:
        for role in _BRAND_FONT_ROLES:
            requested = requested_fonts.get(role)
            if not requested:
                continue
            stack, _primary = _brand_font_stack(
                role,
                requested,
                fallbacks_list,
                allowed_list,
                base_fonts[role],
                warnings,
            )
            if stack is not None:
                fonts[role] = stack
                font_families[role] = stack[0]
                applied_roles += 1
            else:
                fallback_roles += 1
    if not requested_fonts:
        font_source = "stylepack"
    elif applied_roles == 0:
        font_source = "stylepack_fallback"
    elif fallback_roles:
        font_source = "brand_partial"
    else:
        font_source = "brand"

    canvas_width: float | None
    canvas_height: float | None
    canvas_applied: bool
    canvas_reason: str | None
    if override_canvas is not None:
        canvas_width = float(override_canvas[0])
        canvas_height = float(override_canvas[1])
        canvas_applied = True
        canvas_reason = None
    elif payload_canvas != (None, None):
        canvas_width, canvas_height, canvas_applied, canvas_reason = _resolve_brand_canvas(
            payload_canvas[0], payload_canvas[1], warnings=warnings, explicit=False
        )
    else:
        canvas_width, canvas_height = None, None
        canvas_applied = False
        canvas_reason = "missing" if payload is not None else None
        if payload is not None and override_canvas is None:
            warnings.append("品牌 tokens 未提供画布尺寸，使用默认画布")

    master_raw = payload.get("master") if payload is not None else None
    has_master_content = isinstance(master_raw, Mapping) and bool(
        master_raw.get("background") or master_raw.get("logo")
        or master_raw.get("typography") or master_raw.get("roles")
    )
    allow_master = origin not in ("user_style", "preset_style")
    master = (
        normalize_master_blueprint(master_raw)
        if has_master_content and allow_master
        else {}
    )
    if master:
        master = _validate_master_colors(master, palette, warnings)
        limits = master.get("limitations") or []
        if "picture_logo_safe_degrade" in limits:
            warnings.append("Logo 图片未嵌入，占位降级")
        for code in ("background_image_unsupported", "background_gradient_unsupported",
                     "background_style_unsupported"):
            if code in limits:
                warnings.append(f"背景不支持（{code}）")
    deduped_warnings = tuple(
        dict.fromkeys(
            _sanitize_report_fragment(item) for item in warnings if item.strip()
        )
    )
    return BrandInjection(
        applied=applied,
        origin=origin,
        palette=palette,
        palette_source=palette_source,
        palette_replaced=palette_replaced,
        fonts=fonts,
        font_families=font_families,
        font_source=font_source,
        font_strategy=font_strategy,
        canvas_width_in=canvas_width,
        canvas_height_in=canvas_height,
        canvas_applied=canvas_applied,
        canvas_reason=canvas_reason,
        metadata=metadata,
        warnings=deduped_warnings,
        master=master,
    )


def _parse_effective_canvas(canvas: Any) -> tuple[float, float] | None:
    if canvas is None:
        return None
    if isinstance(canvas, Mapping):
        raw_width = canvas.get("width_in", canvas.get("width"))
        raw_height = canvas.get("height_in", canvas.get("height"))
    elif isinstance(canvas, (list, tuple)) and len(canvas) == 2:
        raw_width, raw_height = canvas[0], canvas[1]
    else:
        raise DesignValidationError(
            "canvas 必须是 (width_in, height_in) 或含 width_in/height_in 的映射",
            field="canvas",
        )
    if isinstance(raw_width, bool) or isinstance(raw_height, bool):
        raise DesignValidationError("canvas 尺寸必须是数值", field="canvas")
    if raw_width is None or raw_height is None:
        raise DesignValidationError("canvas 必须同时提供宽度与高度", field="canvas")
    try:
        width = float(raw_width)
        height = float(raw_height)
    except (TypeError, ValueError):
        raise DesignValidationError("canvas 尺寸必须是数值", field="canvas") from None
    if not (math.isfinite(width) and math.isfinite(height)) or not (
        1.0 <= width <= 100.0 and 1.0 <= height <= 100.0
    ):
        raise DesignValidationError(
            "canvas 尺寸必须在 1..100 英寸安全范围", field="canvas"
        )
    return width, height


def resolve_brand_injection(
    style_id: str,
    *,
    brand_tokens: Any = None,
    overrides: Any = None,
) -> BrandInjection:
    """解析模板/源稿品牌 tokens 并返回安全的注入计划（含回退与 warning）。"""
    if not isinstance(style_id, str) or not style_id.strip():
        raise DesignValidationError("style_id 必须是非空字符串", field="style_id")
    sid = style_id.strip()
    stylepack = get_stylepack(sid)
    template = load_html_template(sid)
    return _resolve_brand_style(sid, template, stylepack, brand_tokens, overrides)


def _fmt_px(value: float) -> str:
    text = f"{float(value):.2f}".rstrip("0").rstrip(".")
    return f"{text or '0'}px"


def _fmt_inches(value: float) -> str:
    text = f"{float(value):.3f}".rstrip("0").rstrip(".")
    return text or "0"


def _css_string(value: str) -> str:
    return value.replace("\\", "\\\\").replace('"', '\\"')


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
    if token.startswith("#"):
        if not re.fullmatch(r"#[0-9A-Fa-f]{6}", token):
            raise DesignValidationError("颜色必须是 #RRGGBB", field="color")
        return token
    if token not in PALETTE_KEYS:
        raise DesignValidationError(f"未知 palette token {token!r}", field="color")
    return f"var(--color-{token.replace('_', '-')})"


def _render_css(ctx: _Context) -> str:
    lines: list[str] = [":root {"]
    lines.append(f'  --pptf-style: "{ctx.style_id}";')
    lines.append(f'  --pptf-engine-version: "{HTML_TEMPLATE_ENGINE_VERSION}";')
    if ctx.brand.applied:
        brand_origin = _css_string(ctx.brand.origin or "")
        brand_palette = _css_string(ctx.brand.palette_source)
        lines.append(f'  --pptf-brand-origin: "{brand_origin}";')
        lines.append(f'  --pptf-brand-palette: "{brand_palette}";')
        if ctx.effective_canvas_in is not None:
            canvas_width, canvas_height = ctx.effective_canvas_in
            lines.append(
                f"  --pptf-brand-canvas-width: {_fmt_inches(canvas_width)}in;"
            )
            lines.append(
                f"  --pptf-brand-canvas-height: {_fmt_inches(canvas_height)}in;"
            )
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
        dx = line.x2 - line.x1
        dy = line.y2 - line.y1
        length = math.hypot(dx, dy)
        angle = math.degrees(math.atan2(dy, dx))
        orientation = "diagonal"
        styles = (
            f"left:{_fmt_px(line.x1)};top:{_fmt_px(line.y1 - line.width_px / 2.0)};"
            f"width:{_fmt_px(length)};height:{_fmt_px(line.width_px)};"
            f"transform:rotate({angle:.3f}deg);transform-origin:0 0;"
            f"border-top:{_fmt_px(line.width_px)} {border_style} {color};"
        )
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
    ]
    if text.reason:
        attrs.append(f'data-pptf-reason="{_html.escape(text.reason, quote=True)}"')
    attrs.append(f'style="{";".join(styles)};"')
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


def _brand_data_attrs(ctx: _Context) -> str:
    if not ctx.brand.applied:
        return ""
    attrs: list[str] = []
    if ctx.brand.origin:
        attrs.append(
            f'data-pptf-brand-origin="{_html.escape(ctx.brand.origin, quote=True)}"'
        )
    attrs.append(
        f'data-pptf-brand-palette="{_html.escape(ctx.brand.palette_source, quote=True)}"'
    )
    if ctx.effective_canvas_in is not None:
        canvas_width, canvas_height = ctx.effective_canvas_in
        attrs.append(
            f'data-pptf-canvas-width-in="{_fmt_inches(canvas_width)}"'
        )
        attrs.append(
            f'data-pptf-canvas-height-in="{_fmt_inches(canvas_height)}"'
        )
    return " " + " ".join(attrs) if attrs else ""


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
    brand_attrs = _brand_data_attrs(ctx)
    head = (
        "<!doctype html>\n"
        f'<html lang="zh-CN" data-pptf-style="{ctx.style_id}"'
        f' data-pptf-style-version="{_html.escape(style_version, quote=True)}"'
        f' data-pptf-template-version="{_html.escape(template_version, quote=True)}"'
        f' data-pptf-engine-version="{HTML_TEMPLATE_ENGINE_VERSION}"'
        f' data-pptf-schema="{HTML_DECK_SCHEMA_VERSION}"{brand_attrs}>\n'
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
        f' data-pptf-template-version="{_html.escape(template_version, quote=True)}"'
        f"{brand_attrs}>\n"
    )
    return head + slides_html + "\n</main>\n</body>\n</html>\n"


def _build_layouts(
    outline: DeckOutline,
    style_id: str,
    *,
    density: str,
    cover_density: str,
    brand_tokens: Any = None,
    overrides: Any = None,
    canvas: Any = None,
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
    ctx = _build_context(
        sid,
        template,
        density=density_value,
        cover_density=cover_value,
        brand_tokens=brand_tokens,
        overrides=overrides,
        canvas=canvas,
    )
    renderer = renderer_cls(ctx, outline)
    total = len(outline.slides)
    layouts = [
        renderer.render_slide(slide, index, total) for index, slide in enumerate(outline.slides)
    ]
    _apply_master_inheritance(layouts, ctx)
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
    brand: dict[str, Any] | None = None

    def to_dict(self) -> dict[str, Any]:
        """脱敏元数据摘要（不包含 HTML 正文与任何本地绝对路径）。"""
        payload: dict[str, Any] = {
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
        if self.brand is not None:
            payload["brand"] = self.brand
        return payload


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
    brand_tokens: Any = None,
    overrides: Any = None,
    canvas: Any = None,
) -> HtmlDeck:
    """渲染 1920×1080 确定性 standalone HTML deck。

    - ``style_id`` 未知抛 ``StylePackNotFoundError``；
    - ``outline`` 非法抛 ``DesignValidationError``；
    - 可选 ``out_path`` 原子写入 UTF-8 HTML（不写时间戳，不联网）；
    - 可选 ``brand_tokens``（DesignSource/TemplateTokens/映射）与 ``overrides``
      将模板/源稿品牌色板/字体/画布注入 CSS 变量与 layout，保留所选风格版式语法，
      WCAG 对比度不足时安全修正或回退并在 ``HtmlDeck.brand`` 记录 warning；
    - 可选 ``canvas=(width_in, height_in)`` 指定 effective 输出画布（如显式 --canvas
      覆盖品牌画布时），CSS/``data-pptf-canvas-*`` 仅输出 effective 尺寸。
    """
    cover_value = density if cover_density is None else cover_density
    ctx, layouts = _build_layouts(
        outline,
        style_id,
        density=density,
        cover_density=cover_value,
        brand_tokens=brand_tokens,
        overrides=overrides,
        canvas=canvas,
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
        brand=ctx.brand.to_dict() if ctx.brand.applied else None,
    )


def _canvas_to_snapshot_page(canvas: _SlideCanvas, ctx: _Context) -> dict[str, Any]:
    def hex_color(token: str) -> str:
        return token.upper() if token.startswith("#") else ctx.palette[token].upper()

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
                "kind": (
                    shape.kind_hint
                    if shape.kind_hint in ("rect", "rounded_rect", "circle", "pill")
                    else "rect"
                ),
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
    brand_tokens: Any = None,
    overrides: Any = None,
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
        brand_tokens=brand_tokens,
        overrides=overrides,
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
    "BRAND_ORIGINS",
    "BrandInjection",
    "ChartSeries",
    "SlideElement",
    "SlideSpec",
    "outline_to_snapshot",
    "render_html_deck",
    "resolve_brand_injection",
    "validate_outline_data",
]
