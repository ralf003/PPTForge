"""AESTH-005a core bridge (Part 1): deterministic offline conversion from a
structured DOM snapshot JSON / mapping or NativeDeckBlueprint into
:class:`NativeDeckBlueprint` and then native editable PPTX via
``SlideForgeNativeAdapter.build``.

Live HTML DOM extraction (system Playwright + Chrome / injected extractor,
sandbox/network/script isolation and CLI ``.html`` entry) is delivered in
AESTH-005b (Part 2, stacked on this branch); passing ``.html`` here raises an
explicit ``html_extraction_not_available`` error.

Public API:
- :class:`HtmlToNativeError`
- :class:`HtmlNativeResult`
- :func:`snapshot_to_blueprint`
- :func:`convert_html_to_native`
"""

from __future__ import annotations

import copy
import ctypes
import errno
import hashlib
import json
import math
import os
import re
import shutil
import sys
import tempfile
from collections.abc import Mapping, Sequence
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any, Literal, cast

from PIL import Image, ImageFont, UnidentifiedImageError

from pptforge.adapters import blueprint as _blueprint_module
from pptforge.adapters.blueprint import (
    NativeDeckBlueprint,
    NativeImage,
    NativeLine,
    NativePageBlueprint,
    NativeRect,
    NativeShape,
    NativeTextBlock,
)
from pptforge.adapters.contract import GatePolicy as AdapterGatePolicy
from pptforge.adapters.errors import (
    AdapterInputError,
    AdapterOutputError,
    AdapterQualityError,
    BlueprintValidationError,
)
from pptforge.adapters.slideforge_native import SlideForgeNativeAdapter
from pptforge.design.editability import GatePolicy as EditabilityGatePolicy
from pptforge.design.editability import evaluate_editability
from pptforge.design.validation import redact_report_text
from pptforge.models import ROLES
from pptforge.theme import FONT_FAMILY

SNAPSHOT_SCHEMA_VERSION = 1
CONVERSION_REPORT_SCHEMA_VERSION = 1
DEFAULT_CANVAS = "standard"
CANVAS_STANDARD_IN: tuple[float, float] = (13.333, 7.5)
CANVAS_WIDE_IN: tuple[float, float] = (20.0, 11.25)
DEFAULT_MIN_FONT_PT = 13.0
DEFAULT_MAX_FONT_PT = 200.0

_NATIVE_TEXT_FIELDS = frozenset(
    getattr(NativeTextBlock, "__dataclass_fields__", {}).keys()
)
_NATIVE_TEXT_RUN_CLS: Any = getattr(_blueprint_module, "NativeTextRun", None)
_NATIVE_RUN_FIELDS = (
    frozenset(getattr(_NATIVE_TEXT_RUN_CLS, "__dataclass_fields__", {}).keys())
    if _NATIVE_TEXT_RUN_CLS is not None
    else frozenset()
)
_RICH_TEXT_SUPPORTED = bool(
    _NATIVE_TEXT_RUN_CLS is not None
    and {"font_family", "italic", "runs", "char_spacing_pt"} <= _NATIVE_TEXT_FIELDS
    and {"italic", "font_family", "font_size_pt", "char_spacing_pt"}
    <= _NATIVE_RUN_FIELDS
)

_PT_PER_IN = 72.0
_ASPECT_TOLERANCE = 0.005
_EDGE_PX = 1.0
_OVERLAP_LIMIT_IN2 = 0.08
_SAFE_IMAGE_FORMATS: dict[str, str] = {
    "PNG": "png",
    "JPEG": "jpg",
    "GIF": "gif",
    "BMP": "bmp",
    "TIFF": "tiff",
}
_CANVAS_STANDARD_ALIASES = {"standard", "default", "std"}
_CANVAS_WIDE_ALIASES = {"wide", "large", "large20", "wide20"}
_FITS = ("contain", "stretch", "cover")
_ALIGNS = ("left", "center", "right")
_VALIGNS = ("top", "middle", "bottom")
_SHAPE_KINDS = ("rect", "rounded_rect", "pill", "circle")
_ROLES = tuple(ROLES)

_HEX3_RE = re.compile(r"^#?([0-9A-Fa-f]{3})$")
_HEX6_RE = re.compile(r"^#?([0-9A-Fa-f]{6})$")
_DRIVE_RE = re.compile(r"^[A-Za-z]:")
_CANVAS_SIZE_RE = re.compile(
    r"^\s*(\d+(?:\.\d+)?)\s*[xX×]\s*(\d+(?:\.\d+)?)\s*$"
)
_WRAP_TOKEN_RE = re.compile(r"[A-Za-z0-9_\-./:%@#+]+|\s+|[^\sA-Za-z0-9_\-./:%@#+]")

_FONT_CACHE: dict[bool, Any] = {}
_FONT_PATHS: dict[bool, tuple[Path, ...]] = {}
_RENAMEAT2: Any = None
_AT_FDCWD = -100
_RENAME_NOREPLACE = 1


class HtmlToNativeError(ValueError):
    """Explicit HTML-to-native bridge error (input, extraction, build, output)."""

    def __init__(
        self,
        message: str,
        *,
        code: str = "html_to_native_error",
        issues: Sequence[str] | None = None,
    ) -> None:
        self.code = code
        self.message = message
        self.issues = [str(item) for item in (issues or [])]
        super().__init__(f"{code}: {message}")


@dataclass
class _EditabilitySummary:
    ok: bool
    issues: list[str]
    native_object_ratio: float
    min_font_pt: float | None
    mode: str = "design_gate"


@dataclass(frozen=True)
class CanvasSpec:
    """Resolved mapping from snapshot source pixels to PPTX inches/points."""

    mode: str
    width_in: float
    height_in: float
    source_width_px: float
    source_height_px: float
    px_per_inch: float
    pt_per_px: float

    def to_report(self) -> dict[str, Any]:
        return {
            "mode": self.mode,
            "width_in": round(self.width_in, 4),
            "height_in": round(self.height_in, 4),
            "source_width_px": round(self.source_width_px, 4),
            "source_height_px": round(self.source_height_px, 4),
            "px_per_inch": round(self.px_per_inch, 6),
            "pt_per_px": round(self.pt_per_px, 6),
            "units": "inches",
        }


@dataclass
class HtmlNativeResult:
    """Result of a successful HTML/snapshot/blueprint → native PPTX conversion."""

    blueprint: NativeDeckBlueprint
    report: dict[str, Any]
    pptx_path: Path
    out_dir: Path | None = None
    editable_map_path: Path | None = None
    adapter_report_path: Path | None = None
    conversion_report_path: Path | None = None
    blueprint_path: Path | None = None
    adapter_report: dict[str, Any] | None = None


# ---------------------------------------------------------------------------
# Snapshot input contract
# ---------------------------------------------------------------------------


@dataclass(frozen=True)
class _RectPx:
    x: float
    y: float
    w: float
    h: float


@dataclass(frozen=True)
class _ShapeSpec:
    rect: _RectPx
    fill: str | None
    line_color: str | None
    line_width_px: float
    dashed: bool
    radius_px: float
    kind: str | None
    shadow: bool
    source_ref: str | None


@dataclass(frozen=True)
class _LineSpec:
    x1: float
    y1: float
    x2: float
    y2: float
    color: str
    width_px: float
    dashed: bool
    source_ref: str | None


@dataclass(frozen=True)
class _TextRunSpec:
    text: str
    bold: bool | None = None
    italic: bool | None = None
    color: str | None = None
    font_size_px: float | None = None
    font_family: str | None = None
    letter_spacing_px: float | None = None


@dataclass(frozen=True)
class _TextBlockSpec:
    text: str
    rect: _RectPx
    font_size_px: float
    color: str
    bold: bool
    font_family: str | None
    align: str
    valign: str
    line_height: float
    pre: bool
    source_ref: str | None
    italic: bool = False
    letter_spacing_px: float | None = None
    runs: tuple[_TextRunSpec, ...] = ()


@dataclass(frozen=True)
class _ImageSpec:
    path: str
    rect: _RectPx
    fit: str
    alt: str
    raster_scale: float | None
    source_ref: str | None


@dataclass(frozen=True)
class _PageSpec:
    role: str
    background: str
    notes: str
    shapes: tuple[_ShapeSpec, ...]
    lines: tuple[_LineSpec, ...]
    text_blocks: tuple[_TextBlockSpec, ...]
    images: tuple[_ImageSpec, ...]


@dataclass(frozen=True)
class _SnapshotDeck:
    width_px: float
    height_px: float
    title: str
    author: str | None
    pages: tuple[_PageSpec, ...]


def _fail(code: str, message: str, issues: Sequence[str] | None = None) -> HtmlToNativeError:
    return HtmlToNativeError(message, code=code, issues=issues)


def _is_number(value: Any) -> bool:
    return isinstance(value, (int, float)) and not isinstance(value, bool)


def _require_mapping(value: Any, context: str) -> Mapping[str, Any]:
    if not isinstance(value, Mapping) or not all(isinstance(key, str) for key in value):
        raise _fail("invalid_snapshot", f"{context} 必须是 JSON 对象")
    return value


def _reject_unknown(mapping: Mapping[str, Any], allowed: set[str], context: str) -> None:
    unknown = sorted(set(mapping) - allowed)
    if unknown:
        raise _fail("invalid_snapshot", f"{context} 存在未知字段：{', '.join(unknown)}")


def _required(mapping: Mapping[str, Any], key: str, context: str) -> Any:
    if key not in mapping:
        raise _fail("invalid_snapshot", f"{context} 缺少必填字段 {key!r}")
    return mapping[key]


def _as_str(value: Any, context: str, *, allow_empty: bool = False) -> str:
    if not isinstance(value, str):
        raise _fail("invalid_snapshot", f"{context} 必须是字符串")
    if not allow_empty and not value.strip():
        raise _fail("invalid_snapshot", f"{context} 不能为空白")
    return value


def _as_float(
    value: Any,
    context: str,
    *,
    minimum: float | None = None,
    maximum: float | None = None,
    exclusive_minimum: float | None = None,
) -> float:
    if not _is_number(value):
        raise _fail("invalid_snapshot", f"{context} 必须是数值")
    number = float(value)
    if not math.isfinite(number):
        raise _fail("invalid_snapshot", f"{context} 必须为有限数")
    if minimum is not None and number < minimum:
        raise _fail("invalid_snapshot", f"{context} 不能小于 {minimum:g}，收到 {number:g}")
    if maximum is not None and number > maximum:
        raise _fail("invalid_snapshot", f"{context} 不能大于 {maximum:g}，收到 {number:g}")
    if exclusive_minimum is not None and number <= exclusive_minimum:
        raise _fail(
            "invalid_snapshot",
            f"{context} 必须大于 {exclusive_minimum:g}，收到 {number:g}",
        )
    return number


def _as_bool(value: Any, context: str, *, default: bool = False) -> bool:
    if value is None:
        return default
    if not isinstance(value, bool):
        raise _fail("invalid_snapshot", f"{context} 必须是布尔值")
    return value


def _normalize_color(
    value: Any,
    context: str,
    *,
    allow_none: bool = False,
    code: str = "invalid_snapshot",
) -> str | None:
    if value is None and allow_none:
        return None
    if not isinstance(value, str):
        raise _fail(code, f"{context} 必须是 #RRGGBB 颜色字符串或 null")
    raw = value.strip()
    match6 = _HEX6_RE.match(raw)
    if match6:
        return "#" + match6.group(1).upper()
    match3 = _HEX3_RE.match(raw)
    if match3:
        expanded = "".join(ch * 2 for ch in match3.group(1).upper())
        return "#" + expanded
    raise _fail(code, f"{context} 不是合法颜色：{raw!r}")


def _as_list(value: Any, context: str) -> list[Any]:
    if isinstance(value, (str, bytes, bytearray)) or not isinstance(value, (list, tuple)):
        raise _fail("invalid_snapshot", f"{context} 必须是数组")
    return list(value)


def _parse_rect(value: Any, context: str) -> _RectPx:
    mapping = _require_mapping(value, context)
    _reject_unknown(mapping, {"x", "y", "w", "h"}, context)
    x = _as_float(_required(mapping, "x", context), f"{context}.x")
    y = _as_float(_required(mapping, "y", context), f"{context}.y")
    w = _as_float(_required(mapping, "w", context), f"{context}.w", exclusive_minimum=0.0)
    h = _as_float(_required(mapping, "h", context), f"{context}.h", exclusive_minimum=0.0)
    return _RectPx(x=x, y=y, w=w, h=h)


def _optional_source_ref(mapping: Mapping[str, Any], context: str) -> str | None:
    value = mapping.get("source_ref")
    if value is None:
        return None
    if not isinstance(value, str) or not value.strip():
        raise _fail("invalid_snapshot", f"{context}.source_ref 必须是非空字符串或 null")
    return value


def _parse_shape_spec(value: Any, context: str) -> _ShapeSpec:
    mapping = _require_mapping(value, context)
    allowed = {
        "rect",
        "fill",
        "line_color",
        "line_width_px",
        "dashed",
        "radius_px",
        "kind",
        "shadow",
        "source_ref",
    }
    _reject_unknown(mapping, allowed, context)
    rect = _parse_rect(_required(mapping, "rect", context), f"{context}.rect")
    fill = _normalize_color(mapping.get("fill"), f"{context}.fill", allow_none=True)
    line_color = _normalize_color(
        mapping.get("line_color"), f"{context}.line_color", allow_none=True
    )
    raw_width = mapping.get("line_width_px")
    line_width_px = (
        _as_float(raw_width, f"{context}.line_width_px", minimum=0.0)
        if raw_width is not None
        else 1.0
    )
    dashed = _as_bool(mapping.get("dashed"), f"{context}.dashed")
    raw_radius = mapping.get("radius_px")
    radius_px = (
        _as_float(raw_radius, f"{context}.radius_px", minimum=0.0)
        if raw_radius is not None
        else 0.0
    )
    kind_value = mapping.get("kind")
    kind: str | None = None
    if kind_value is not None:
        if not isinstance(kind_value, str) or kind_value not in _SHAPE_KINDS:
            raise _fail(
                "invalid_snapshot",
                f"{context}.kind 必须是 {_SHAPE_KINDS} 之一，收到 {kind_value!r}",
            )
        kind = kind_value
    shadow = _as_bool(mapping.get("shadow"), f"{context}.shadow")
    return _ShapeSpec(
        rect=rect,
        fill=fill,
        line_color=line_color,
        line_width_px=line_width_px,
        dashed=dashed,
        radius_px=radius_px,
        kind=kind,
        shadow=shadow,
        source_ref=_optional_source_ref(mapping, context),
    )


def _parse_line_spec(value: Any, context: str) -> _LineSpec:
    mapping = _require_mapping(value, context)
    allowed = {"x1", "y1", "x2", "y2", "color", "width_px", "dashed", "source_ref"}
    _reject_unknown(mapping, allowed, context)
    x1 = _as_float(_required(mapping, "x1", context), f"{context}.x1")
    y1 = _as_float(_required(mapping, "y1", context), f"{context}.y1")
    x2 = _as_float(_required(mapping, "x2", context), f"{context}.x2")
    y2 = _as_float(_required(mapping, "y2", context), f"{context}.y2")
    color = _normalize_color(mapping.get("color", "#000000"), f"{context}.color")
    assert color is not None
    raw_width = mapping.get("width_px")
    width_px = (
        _as_float(raw_width, f"{context}.width_px", minimum=0.0)
        if raw_width is not None
        else 1.0
    )
    if width_px <= 0:
        width_px = 1.0
    dashed = _as_bool(mapping.get("dashed"), f"{context}.dashed")
    return _LineSpec(
        x1=x1,
        y1=y1,
        x2=x2,
        y2=y2,
        color=color,
        width_px=width_px,
        dashed=dashed,
        source_ref=_optional_source_ref(mapping, context),
    )


def _normalize_align(value: Any, context: str) -> str:
    if value is None:
        return "left"
    if not isinstance(value, str):
        raise _fail("invalid_snapshot", f"{context} 必须是字符串")
    raw = value.strip().lower()
    if raw in ("left", "start"):
        return "left"
    if raw in ("center", "centre"):
        return "center"
    if raw in ("right", "end"):
        return "right"
    if raw == "justify":
        return "left"
    raise _fail("invalid_snapshot", f"{context} 必须是 left/center/right，收到 {value!r}")


def _normalize_valign(value: Any, context: str) -> str:
    if value is None:
        return "top"
    if not isinstance(value, str):
        raise _fail("invalid_snapshot", f"{context} 必须是字符串")
    raw = value.strip().lower()
    if raw in ("top", "start"):
        return "top"
    if raw in ("middle", "center", "centre"):
        return "middle"
    if raw in ("bottom", "end"):
        return "bottom"
    raise _fail("invalid_snapshot", f"{context} 必须是 top/middle/bottom，收到 {value!r}")


def _parse_text_run(value: Any, context: str) -> _TextRunSpec:
    mapping = _require_mapping(value, context)
    allowed = {
        "text",
        "bold",
        "italic",
        "color",
        "font_family",
        "font_size_px",
        "font_weight",
        "letter_spacing_px",
    }
    _reject_unknown(mapping, allowed, context)
    raw_text = _required(mapping, "text", context)
    if not isinstance(raw_text, str) or raw_text == "":
        raise _fail("invalid_snapshot", f"{context}.text 必须是非空字符串")
    raw_bold = mapping.get("bold")
    bold: bool | None = None
    if raw_bold is not None:
        bold = _as_bool(raw_bold, f"{context}.bold")
    raw_weight = mapping.get("font_weight")
    if raw_weight is not None:
        weight = _as_float(
            raw_weight, f"{context}.font_weight", minimum=1.0, maximum=1000.0
        )
        if bold is None:
            bold = weight >= 600.0
    raw_italic = mapping.get("italic")
    italic: bool | None = None
    if raw_italic is not None:
        italic = _as_bool(raw_italic, f"{context}.italic")
    color = (
        _normalize_color(mapping.get("color"), f"{context}.color", allow_none=True)
        if mapping.get("color") is not None
        else None
    )
    font_family: str | None = None
    if mapping.get("font_family") is not None:
        font_family = _as_str(mapping["font_family"], f"{context}.font_family")
    raw_size = mapping.get("font_size_px")
    font_size_px: float | None = None
    if raw_size is not None:
        font_size_px = _as_float(
            raw_size,
            f"{context}.font_size_px",
            exclusive_minimum=0.0,
            maximum=5000.0,
        )
    raw_spacing = mapping.get("letter_spacing_px")
    letter_spacing_px: float | None = None
    if raw_spacing is not None:
        letter_spacing_px = _as_float(
            raw_spacing,
            f"{context}.letter_spacing_px",
            minimum=-1000.0,
            maximum=1000.0,
        )
    return _TextRunSpec(
        text=raw_text,
        bold=bold,
        italic=italic,
        color=color,
        font_size_px=font_size_px,
        font_family=font_family,
        letter_spacing_px=letter_spacing_px,
    )


def _parse_text_spec(value: Any, context: str) -> _TextBlockSpec:
    mapping = _require_mapping(value, context)
    allowed = {
        "text",
        "rect",
        "font_size_px",
        "color",
        "bold",
        "font_weight",
        "font_family",
        "align",
        "valign",
        "line_height",
        "pre",
        "source_ref",
        "italic",
        "letter_spacing_px",
        "runs",
    }
    _reject_unknown(mapping, allowed, context)
    text = _as_str(_required(mapping, "text", context), f"{context}.text", allow_empty=True)
    rect = _parse_rect(_required(mapping, "rect", context), f"{context}.rect")
    font_size_px = _as_float(
        _required(mapping, "font_size_px", context),
        f"{context}.font_size_px",
        exclusive_minimum=0.0,
        maximum=5000.0,
    )
    color = _normalize_color(mapping.get("color", "#000000"), f"{context}.color")
    assert color is not None
    bold = _as_bool(mapping.get("bold"), f"{context}.bold")
    raw_weight = mapping.get("font_weight")
    if raw_weight is not None:
        font_weight = _as_float(
            raw_weight, f"{context}.font_weight", minimum=1.0, maximum=1000.0
        )
        if font_weight >= 600.0:
            bold = True
    font_family: str | None = None
    if mapping.get("font_family") is not None:
        font_family = _as_str(mapping["font_family"], f"{context}.font_family")
    align = _normalize_align(mapping.get("align"), f"{context}.align")
    valign = _normalize_valign(mapping.get("valign"), f"{context}.valign")
    raw_line_height = mapping.get("line_height")
    line_height = (
        _as_float(raw_line_height, f"{context}.line_height", exclusive_minimum=0.0)
        if raw_line_height is not None
        else 1.2
    )
    pre = _as_bool(mapping.get("pre"), f"{context}.pre")
    italic = _as_bool(mapping.get("italic"), f"{context}.italic")
    raw_spacing = mapping.get("letter_spacing_px")
    letter_spacing_px: float | None = None
    if raw_spacing is not None:
        letter_spacing_px = _as_float(
            raw_spacing,
            f"{context}.letter_spacing_px",
            minimum=-1000.0,
            maximum=1000.0,
        )
    raw_runs = mapping.get("runs", [])
    runs = tuple(
        _parse_text_run(item, f"{context}.runs[{index}]")
        for index, item in enumerate(_as_list(raw_runs, f"{context}.runs"))
    )
    if runs:
        joined_runs = "".join(run.text for run in runs)
        if joined_runs != text:
            raise _fail(
                "invalid_snapshot",
                f"{context}.runs 拼接文本与 text 不一致",
            )
    return _TextBlockSpec(
        text=text,
        rect=rect,
        font_size_px=font_size_px,
        color=color,
        bold=bold,
        font_family=font_family,
        align=align,
        valign=valign,
        line_height=line_height,
        pre=pre,
        source_ref=_optional_source_ref(mapping, context),
        italic=italic,
        letter_spacing_px=letter_spacing_px,
        runs=runs,
    )


def _validate_relative_asset_path(raw: Any, context: str) -> str:
    if not isinstance(raw, str) or not raw.strip():
        raise _fail("invalid_snapshot", f"{context} 必须是非空相对路径字符串")
    value = raw.strip()
    if (
        value.startswith("/")
        or value.startswith("\\")
        or value.startswith("~")
        or _DRIVE_RE.match(value)
        or "\x00" in value
    ):
        raise _fail("invalid_snapshot", f"{context} 不能是绝对路径或用户目录路径")
    parts = [part for part in value.replace("\\", "/").split("/") if part]
    if not parts or any(part == ".." for part in parts):
        raise _fail("invalid_snapshot", f"{context} 不得包含 .. 或为空路径")
    return "/".join(parts)


def _parse_image_spec(value: Any, context: str) -> _ImageSpec:
    mapping = _require_mapping(value, context)
    allowed = {"path", "rect", "fit", "alt", "raster_scale", "source_ref"}
    _reject_unknown(mapping, allowed, context)
    path = _validate_relative_asset_path(
        _required(mapping, "path", context), f"{context}.path"
    )
    rect = _parse_rect(_required(mapping, "rect", context), f"{context}.rect")
    fit_value = mapping.get("fit", "contain")
    if not isinstance(fit_value, str) or fit_value not in _FITS:
        raise _fail(
            "invalid_snapshot",
            f"{context}.fit 必须是 {_FITS} 之一，收到 {fit_value!r}",
        )
    alt = _as_str(mapping.get("alt", ""), f"{context}.alt", allow_empty=True)
    raw_scale = mapping.get("raster_scale")
    raster_scale: float | None = None
    if raw_scale is not None:
        raster_scale = _as_float(
            raw_scale, f"{context}.raster_scale", minimum=1.0, maximum=8.0
        )
    return _ImageSpec(
        path=path,
        rect=rect,
        fit=fit_value,
        alt=alt,
        raster_scale=raster_scale,
        source_ref=_optional_source_ref(mapping, context),
    )


def _parse_page_spec(value: Any, index: int) -> _PageSpec:
    context = f"pages[{index}]"
    mapping = _require_mapping(value, context)
    allowed = {
        "role",
        "background",
        "notes",
        "shapes",
        "lines",
        "text_blocks",
        "blocks",
        "images",
    }
    _reject_unknown(mapping, allowed, context)
    if "text_blocks" in mapping and "blocks" in mapping:
        raise _fail("invalid_snapshot", f"{context} 同时提供了 text_blocks 与 blocks")
    role_raw = mapping.get("role")
    if role_raw is None:
        role = "cover" if index == 0 else "content"
    else:
        if not isinstance(role_raw, str) or role_raw not in _ROLES:
            raise _fail(
                "invalid_snapshot",
                f"{context}.role 必须是 {_ROLES} 之一，收到 {role_raw!r}",
            )
        role = role_raw
    background = _normalize_color(
        mapping.get("background", "#FFFFFF"), f"{context}.background"
    )
    assert background is not None
    notes = _as_str(mapping.get("notes", ""), f"{context}.notes", allow_empty=True)
    shapes_raw = _as_list(mapping.get("shapes", []), f"{context}.shapes")
    lines_raw = _as_list(mapping.get("lines", []), f"{context}.lines")
    text_key = "text_blocks" if "text_blocks" in mapping else "blocks"
    text_raw = _as_list(mapping.get(text_key, []), f"{context}.{text_key}")
    images_raw = _as_list(mapping.get("images", []), f"{context}.images")
    return _PageSpec(
        role=role,
        background=background,
        notes=notes,
        shapes=tuple(
            _parse_shape_spec(item, f"{context}.shapes[{i}]")
            for i, item in enumerate(shapes_raw)
        ),
        lines=tuple(
            _parse_line_spec(item, f"{context}.lines[{i}]")
            for i, item in enumerate(lines_raw)
        ),
        text_blocks=tuple(
            _parse_text_spec(item, f"{context}.{text_key}[{i}]")
            for i, item in enumerate(text_raw)
        ),
        images=tuple(
            _parse_image_spec(item, f"{context}.images[{i}]")
            for i, item in enumerate(images_raw)
        ),
    )


def _parse_snapshot(payload: Any) -> _SnapshotDeck:
    mapping = _require_mapping(payload, "snapshot")
    allowed = {
        "schema_version",
        "kind",
        "title",
        "author",
        "width_px",
        "height_px",
        "width",
        "height",
        "pages",
        "slides",
    }
    _reject_unknown(mapping, allowed, "snapshot")
    version = mapping.get("schema_version", SNAPSHOT_SCHEMA_VERSION)
    if isinstance(version, bool) or not isinstance(version, int):
        raise _fail("invalid_snapshot", "snapshot.schema_version 必须是整数")
    if version != SNAPSHOT_SCHEMA_VERSION:
        raise _fail(
            "invalid_snapshot",
            f"不支持的 snapshot.schema_version={version}（仅支持 {SNAPSHOT_SCHEMA_VERSION}）",
        )
    if mapping.get("kind", "dom_snapshot") != "dom_snapshot":
        raise _fail(
            "invalid_snapshot",
            f"snapshot.kind 必须是 dom_snapshot，收到 {mapping.get('kind')!r}",
        )
    title = mapping.get("title", "HTML 转换稿")
    if not isinstance(title, str) or not title.strip():
        raise _fail("invalid_snapshot", "snapshot.title 必须是非空字符串")
    author_raw = mapping.get("author")
    author = (
        _as_str(author_raw, "snapshot.author", allow_empty=True)
        if author_raw is not None
        else None
    )
    if "width_px" in mapping and "width" in mapping:
        raise _fail("invalid_snapshot", "snapshot 同时提供了 width_px 与 width")
    if "height_px" in mapping and "height" in mapping:
        raise _fail("invalid_snapshot", "snapshot 同时提供了 height_px 与 height")
    if "width_px" not in mapping and "width" not in mapping:
        raise _fail("invalid_snapshot", "snapshot 缺少必填字段 'width_px'")
    if "height_px" not in mapping and "height" not in mapping:
        raise _fail("invalid_snapshot", "snapshot 缺少必填字段 'height_px'")
    width_raw = mapping.get("width_px", mapping.get("width"))
    height_raw = mapping.get("height_px", mapping.get("height"))
    width_px = _as_float(
        width_raw, "snapshot.width_px", exclusive_minimum=0.0, maximum=50000.0
    )
    height_px = _as_float(
        height_raw, "snapshot.height_px", exclusive_minimum=0.0, maximum=50000.0
    )
    if "pages" in mapping and "slides" in mapping:
        raise _fail("invalid_snapshot", "snapshot 同时提供了 pages 与 slides")
    pages_key = "pages" if "pages" in mapping else "slides"
    if pages_key not in mapping:
        raise _fail("invalid_snapshot", "snapshot 缺少必填字段 'pages'")
    pages_raw = _as_list(mapping[pages_key], f"snapshot.{pages_key}")
    if not pages_raw:
        raise _fail("invalid_snapshot", "snapshot.pages 至少需要一页")
    pages = tuple(_parse_page_spec(item, i) for i, item in enumerate(pages_raw))
    if not any(
        any(bool(block.text.strip()) for block in page.text_blocks) for page in pages
    ):
        raise _fail("invalid_snapshot", "snapshot 至少需要一个非空可编辑文本块")
    return _SnapshotDeck(
        width_px=width_px,
        height_px=height_px,
        title=title,
        author=author,
        pages=pages,
    )


def _validate_font_bounds(min_font_pt: Any, max_font_pt: Any) -> tuple[float, float]:
    if not _is_number(min_font_pt) or not math.isfinite(float(min_font_pt)):
        raise _fail("invalid_font_policy", "min_font_pt 必须是有限数值")
    if not _is_number(max_font_pt) or not math.isfinite(float(max_font_pt)):
        raise _fail("invalid_font_policy", "max_font_pt 必须是有限数值")
    min_value = float(min_font_pt)
    max_value = float(max_font_pt)
    if min_value < DEFAULT_MIN_FONT_PT:
        raise _fail(
            "invalid_font_policy",
            f"min_font_pt 不能低于投影级下限 {DEFAULT_MIN_FONT_PT:g}pt",
        )
    if max_value > DEFAULT_MAX_FONT_PT:
        raise _fail(
            "invalid_font_policy",
            f"max_font_pt 不能高于适配器上限 {DEFAULT_MAX_FONT_PT:g}pt",
        )
    if max_value < min_value:
        raise _fail("invalid_font_policy", "max_font_pt 不能小于 min_font_pt")
    return min_value, max_value


def _validate_canvas_dims(width_in: float, height_in: float, context: str) -> tuple[float, float]:
    for name, value in (("width_in", width_in), ("height_in", height_in)):
        if not math.isfinite(value) or not (1.0 <= value <= 100.0):
            raise _fail(
                "invalid_canvas",
                f"{context}.{name}={value:g} 超出安全范围 1..100 英寸",
            )
    return width_in, height_in


def _canvas_mode_name(width: float, height: float) -> str:
    standard = abs(width - CANVAS_STANDARD_IN[0]) <= 1e-3
    standard = standard and abs(height - CANVAS_STANDARD_IN[1]) <= 1e-3
    if standard:
        return "standard"
    wide = abs(width - CANVAS_WIDE_IN[0]) <= 1e-3
    wide = wide and abs(height - CANVAS_WIDE_IN[1]) <= 1e-3
    if wide:
        return "wide"
    return "custom"


def _canvas_number(value: Any, context: str) -> float:
    if not _is_number(value) or not math.isfinite(float(value)):
        raise _fail("invalid_canvas", f"{context} 必须是有限数值")
    return float(value)


def _resolve_target_dims(canvas: Any) -> tuple[str, float, float]:
    if isinstance(canvas, str):
        raw = canvas.strip()
        lowered = raw.lower()
        if lowered in _CANVAS_STANDARD_ALIASES:
            width, height = CANVAS_STANDARD_IN
            return "standard", *_validate_canvas_dims(width, height, "canvas")
        if lowered in _CANVAS_WIDE_ALIASES:
            width, height = CANVAS_WIDE_IN
            return "wide", *_validate_canvas_dims(width, height, "canvas")
        match = _CANVAS_SIZE_RE.match(raw)
        if match:
            width = _canvas_number(float(match.group(1)), "canvas.width_in")
            height = _canvas_number(float(match.group(2)), "canvas.height_in")
            width, height = _validate_canvas_dims(width, height, "canvas")
            return _canvas_mode_name(width, height), width, height
        raise _fail(
            "invalid_canvas",
            "canvas 必须是 standard、wide/large、'WxH' 字符串或 (宽,高) 英寸数值",
        )
    if isinstance(canvas, Mapping):
        if set(canvas) != {"width_in", "height_in"}:
            raise _fail("invalid_canvas", "canvas 对象必须且只能包含 width_in/height_in")
        width = _canvas_number(canvas["width_in"], "canvas.width_in")
        height = _canvas_number(canvas["height_in"], "canvas.height_in")
        width, height = _validate_canvas_dims(width, height, "canvas")
        return _canvas_mode_name(width, height), width, height
    if isinstance(canvas, (list, tuple)) and len(canvas) == 2:
        width = _canvas_number(canvas[0], "canvas.width_in")
        height = _canvas_number(canvas[1], "canvas.height_in")
        width, height = _validate_canvas_dims(width, height, "canvas")
        return _canvas_mode_name(width, height), width, height
    raise _fail(
        "invalid_canvas",
        "canvas 必须是 standard、wide/large、'WxH'、{width_in,height_in} 或 (宽,高)",
    )


def _check_aspect(
    source_width: float,
    source_height: float,
    target_width: float,
    target_height: float,
    *,
    context: str,
) -> None:
    source_ratio = source_width / source_height
    target_ratio = target_width / target_height
    if abs(target_ratio - source_ratio) / source_ratio > _ASPECT_TOLERANCE:
        raise _fail(
            "canvas_aspect_mismatch",
            f"{context} 宽高比（{target_ratio:.4f}）与源比例（{source_ratio:.4f}）不一致；"
            "canvas 必须保持源页面宽高比",
        )


def _resolve_snapshot_canvas(
    canvas: Any,
    source_width_px: float,
    source_height_px: float,
) -> CanvasSpec:
    if canvas is None:
        canvas = DEFAULT_CANVAS
    mode, width_in, height_in = _resolve_target_dims(canvas)
    _check_aspect(
        source_width_px,
        source_height_px,
        width_in,
        height_in,
        context="目标画布",
    )
    px_per_inch = source_width_px / width_in
    height_ppi = source_height_px / height_in
    if abs(height_ppi - px_per_inch) / px_per_inch > _ASPECT_TOLERANCE:
        raise _fail("canvas_aspect_mismatch", "源页面宽高比与目标画布不一致")
    return CanvasSpec(
        mode=mode,
        width_in=width_in,
        height_in=height_in,
        source_width_px=source_width_px,
        source_height_px=source_height_px,
        px_per_inch=px_per_inch,
        pt_per_px=_PT_PER_IN / px_per_inch,
    )


def _hex_rgb(hex_color: str) -> tuple[int, int, int]:
    raw = hex_color.lstrip("#")
    return (int(raw[0:2], 16), int(raw[2:4], 16), int(raw[4:6], 16))


def _rgb_hex(r: float, g: float, b: float) -> str:
    channels = (max(0, min(255, round(v))) for v in (r, g, b))
    return "#" + "".join(f"{int(v):02X}" for v in channels)


def _relative_luminance(rgb: tuple[int, int, int]) -> float:
    def linearize(channel: int) -> float:
        value = channel / 255.0
        if value <= 0.03928:
            return value / 12.92
        return ((value + 0.055) / 1.055) ** 2.4

    r, g, b = (linearize(channel) for channel in rgb)
    return 0.2126 * r + 0.7152 * g + 0.0722 * b


def _contrast_ratio(color_a: str, color_b: str) -> float:
    lum_a = _relative_luminance(_hex_rgb(color_a))
    lum_b = _relative_luminance(_hex_rgb(color_b))
    high, low = max(lum_a, lum_b), min(lum_a, lum_b)
    return (high + 0.05) / (low + 0.05)


def _contrast_ramp(
    color: str,
    background: str,
    target: tuple[int, int, int],
    threshold: float,
) -> tuple[str, list[str]]:
    fg = _hex_rgb(color)
    candidates: list[str] = []
    for step in range(1, 21):
        ratio = step / 20.0
        candidates.append(
            _rgb_hex(
                *(fg[index] + (target[index] - fg[index]) * ratio for index in range(3))
            )
        )
    for candidate in candidates:
        if _contrast_ratio(candidate, background) >= threshold + 0.12:
            return candidate, candidates
    return candidates[-1], candidates


def _fix_contrast(color: str, background: str, pt: float, bold: bool) -> str:
    threshold = 3.0 if (pt >= 18.0 or (bold and pt >= 14.0)) else 4.5
    if _contrast_ratio(color, background) >= threshold + 0.12:
        return color
    white_candidate, _white_ramp = _contrast_ramp(
        color, background, (255, 255, 255), threshold
    )
    black_candidate, _black_ramp = _contrast_ramp(
        color, background, (0, 0, 0), threshold
    )
    white_final = _contrast_ratio(white_candidate, background)
    black_final = _contrast_ratio(black_candidate, background)
    # Pick the direction whose reachable candidate has the higher contrast; this
    # avoids the wrong white/black target on mid-luminance backgrounds (the
    # black/white crossover is ~0.179 relative luminance, not 0.45).
    if white_final >= black_final:
        return white_candidate
    return black_candidate


def _font_candidate_paths(bold: bool) -> tuple[Path, ...]:
    cached = _FONT_PATHS.get(bold)
    if cached is not None:
        return cached
    env_name = "PPTFORGE_MSYH_BOLD_FONT" if bold else "PPTFORGE_MSYH_FONT"
    candidates: list[Path] = []
    env_value = os.environ.get(env_name)
    if env_value:
        candidates.append(Path(env_value))
    file_names = ("msyhbd.ttc", "msyhbd.ttf") if bold else ("msyh.ttc", "msyh.ttf")
    dirs = (
        "/usr/share/fonts/wps_symbol_fonts",
        "/usr/share/fonts/truetype/msttcorefonts",
        "/usr/share/fonts/truetype/microsoft",
        "/usr/share/fonts/opentype/microsoft",
        "/usr/share/fonts/truetype/msyh",
        "/Library/Fonts",
        "/System/Library/Fonts",
    )
    for directory in dirs:
        for file_name in file_names:
            candidates.append(Path(directory) / file_name)
    result = tuple(candidates)
    _FONT_PATHS[bold] = result
    return result


def _load_yahei_font(bold: bool) -> Any:
    if bold in _FONT_CACHE:
        return _FONT_CACHE[bold]
    font: Any = None
    for path in _font_candidate_paths(bold):
        if not path.is_file():
            continue
        try:
            font = ImageFont.truetype(str(path), 100)
            break
        except OSError:
            continue
    _FONT_CACHE[bold] = font
    return font


def _em_width_px(text: str, font_size_px: float) -> float:
    em = sum(0.55 if ord(ch) < 128 else 1.0 for ch in text)
    return em * font_size_px


def _measure_text_px(text: str, font_size_px: float, bold: bool) -> float:
    if not text:
        return 0.0
    font = _load_yahei_font(bold)
    if font is not None:
        try:
            return float(font.getlength(text)) * font_size_px / 100.0
        except Exception:
            pass
    return _em_width_px(text, font_size_px)


def _join_lines_smart(lines: Sequence[str]) -> str:
    joined = ""
    for line in lines:
        if not joined:
            joined = line
            continue
        previous = joined[-1]
        first = line[:1]
        if previous.isascii() and previous.isalnum() and first.isascii() and first.isalnum():
            joined += " " + line
        else:
            joined += line
    return joined


def _wrap_text_px(
    text: str, font_size_px: float, bold: bool, max_width_px: float
) -> list[str]:
    tokens = _WRAP_TOKEN_RE.findall(text)
    lines: list[str] = []
    current = ""
    limit = max(8.0, max_width_px)

    def width(value: str) -> float:
        return _measure_text_px(value, font_size_px, bold)

    for token in tokens:
        if token.isspace():
            if current and not current.endswith(" "):
                current += " "
            continue
        candidate = current + token
        if not current.strip() or width(candidate) <= limit:
            current = candidate
            continue
        lines.append(current.rstrip())
        current = token
        while len(current) > 1 and width(current) > limit:
            cut = len(current) - 1
            while cut > 1 and width(current[:cut]) > limit:
                cut -= 1
            lines.append(current[:cut])
            current = current[cut:]
    if current.strip():
        lines.append(current.rstrip())
    return lines or [""]


@dataclass
class _PageDiagnostics:
    page: int
    role: str
    background: str
    styled_shapes: int = 0
    shapes: int = 0
    lines: int = 0
    text_blocks: int = 0
    images: int = 0
    clamped_min_font_blocks: int = 0
    clamped_max_font_blocks: int = 0
    reflowed_text_blocks: int = 0
    wrapped_text_blocks: int = 0
    overlap_moves: int = 0
    shrunk_for_overlap_blocks: int = 0
    shrunk_for_fit_blocks: int = 0
    contrast_adjusted_blocks: int = 0
    shadow_cleared: int = 0
    normalized_font_blocks: int = 0
    normalized_font_runs: int = 0
    passed_through_font_blocks: int = 0
    passed_through_font_runs: int = 0
    input_run_blocks: int = 0
    input_run_segments: int = 0
    italic_runs: int = 0
    letter_spacing_runs: int = 0
    contrast_adjusted_runs: int = 0
    font_families_used: list[str] = field(default_factory=list)
    notes_synthesized: bool = False
    notes_chars: int = 0

    def to_report(self) -> dict[str, Any]:
        return {
            "page": self.page,
            "role": self.role,
            "background": self.background,
            "shapes": self.shapes,
            "lines": self.lines,
            "text_blocks": self.text_blocks,
            "images": self.images,
            "clamped_min_font_blocks": self.clamped_min_font_blocks,
            "clamped_max_font_blocks": self.clamped_max_font_blocks,
            "reflowed_text_blocks": self.reflowed_text_blocks,
            "wrapped_text_blocks": self.wrapped_text_blocks,
            "overlap_moves": self.overlap_moves,
            "shrunk_for_overlap_blocks": self.shrunk_for_overlap_blocks,
            "shrunk_for_fit_blocks": self.shrunk_for_fit_blocks,
            "contrast_adjusted_blocks": self.contrast_adjusted_blocks,
            "shadow_cleared": self.shadow_cleared,
            "normalized_font_blocks": self.normalized_font_blocks,
            "normalized_font_runs": self.normalized_font_runs,
            "passed_through_font_blocks": self.passed_through_font_blocks,
            "passed_through_font_runs": self.passed_through_font_runs,
            "input_run_blocks": self.input_run_blocks,
            "input_run_segments": self.input_run_segments,
            "italic_runs": self.italic_runs,
            "letter_spacing_runs": self.letter_spacing_runs,
            "contrast_adjusted_runs": self.contrast_adjusted_runs,
            "font_families_used": list(self.font_families_used),
            "notes_synthesized": self.notes_synthesized,
            "notes_chars": self.notes_chars,
        }


@dataclass
class _ConversionOutcome:
    blueprint: NativeDeckBlueprint
    pages: list[_PageDiagnostics]
    warnings: list[str] = field(default_factory=list)
    skipped: list[dict[str, Any]] = field(default_factory=list)
    canvas_report: dict[str, Any] = field(default_factory=dict)
    font_policy: dict[str, Any] = field(default_factory=dict)
    raster_scales: dict[tuple[int, int], float] = field(default_factory=dict)


@dataclass
class _TextLayout:
    text: str
    lines: list[str]
    box_w: float
    box_h: float
    reflowed: bool
    wrapped: bool


@dataclass
class _PlacedText:
    spec: _TextBlockSpec
    pt: float
    layout: _TextLayout
    x: float
    y: float
    w: float
    h: float
    source_ref: str
    clamped_min: bool
    clamped_max: bool
    shrunk_for_overlap: bool = False


def _clamp(value: float, low: float, high: float) -> float:
    return max(low, min(high, value))


def _rect_inches(
    x: float,
    y: float,
    w: float,
    h: float,
    ppi: float,
    page_w_in: float,
    page_h_in: float,
) -> NativeRect:
    left = round(_clamp(x / ppi, 0.0, page_w_in), 4)
    top = round(_clamp(y / ppi, 0.0, page_h_in), 4)
    right = round(_clamp((x + w) / ppi, 0.0, page_w_in), 4)
    bottom = round(_clamp((y + h) / ppi, 0.0, page_h_in), 4)
    width = round(max(0.0001, right - left), 4)
    height = round(max(0.0001, bottom - top), 4)
    if left + width > page_w_in:
        width = round(max(0.0001, page_w_in - left), 4)
    if top + height > page_h_in:
        height = round(max(0.0001, page_h_in - top), 4)
    return NativeRect(x=left, y=top, w=width, h=height)


def _default_notes(
    page_no: int,
    role: str,
    text_blocks: int,
    shapes: int,
    lines: int,
    images: int,
) -> str:
    if images:
        method = "混合：正文/标题/形状/线条为原生；插画/图片为图片层（非整页截图）"
    else:
        method = "全原生：文字/形状/线条；无位图"
    return (
        f"来源：HTML/原生蓝图桥接｜页码：{page_no}｜页面角色：{role}｜重建方式：{method}"
        f"｜原生文本块：{text_blocks}｜形状：{shapes}｜线条：{lines}｜图片层：{images}"
        "｜内容口径见页面。"
    )


def _normalize_pt(
    font_size_px: float,
    ppi: float,
    min_pt: float,
    max_pt: float,
) -> tuple[float, bool, bool]:
    nominal = font_size_px * _PT_PER_IN / ppi
    if nominal < min_pt:
        return min_pt, True, False
    if nominal > max_pt:
        return max_pt, False, True
    return nominal, False, False


def _wrap_text_lines(
    src_lines: Sequence[str],
    font_size_px: float,
    bold: bool,
    wrap_w: float,
    *,
    reflow: bool,
) -> tuple[list[str], bool]:
    output: list[str] = []
    wrapped = False
    paragraph: list[str] = []

    def flush_paragraph() -> None:
        nonlocal paragraph, wrapped
        if not paragraph:
            return
        if reflow:
            joined = _join_lines_smart(paragraph)
            output.extend(_wrap_text_px(joined, font_size_px, bold, wrap_w))
            wrapped = True
        else:
            for line in paragraph:
                if _measure_text_px(line, font_size_px, bold) > wrap_w:
                    output.extend(_wrap_text_px(line, font_size_px, bold, wrap_w))
                    wrapped = True
                else:
                    output.append(line)
        paragraph = []

    for line in src_lines:
        if not line.strip():
            flush_paragraph()
            output.append("")
        else:
            paragraph.append(line)
    flush_paragraph()
    return output, wrapped


def _compute_layout(
    spec: _TextBlockSpec,
    pt: float,
    ppi: float,
    page_w: float,
    page_h: float,
    *,
    use_orig_h: bool = True,
    min_pt: float = DEFAULT_MIN_FONT_PT,
    max_pt: float = DEFAULT_MAX_FONT_PT,
) -> _TextLayout | None:
    raw_lines = [line.replace("\r", "") for line in spec.text.split("\n")]
    start = 0
    end = len(raw_lines)
    while start < end and not raw_lines[start].strip():
        start += 1
    while end > start and not raw_lines[end - 1].strip():
        end -= 1
    src_lines = raw_lines[start:end]
    if not src_lines:
        return None
    nominal_block_pt = spec.font_size_px * _PT_PER_IN / ppi
    scale_ratio = pt / nominal_block_pt if nominal_block_pt > 0 else 1.0
    run_sizes_pt: list[float] = []
    for run in spec.runs:
        if run.font_size_px is not None:
            run_sizes_pt.append(
                _clamp(run.font_size_px * _PT_PER_IN / ppi * scale_ratio, min_pt, max_pt)
            )
    effective_pt = max([pt, *run_sizes_pt]) if run_sizes_pt else pt
    fs_px = effective_pt * ppi / _PT_PER_IN
    bold = spec.bold
    measured = [_measure_text_px(line, fs_px, bold) for line in src_lines]
    ems = [_em_width_px(line, fs_px) for line in src_lines]
    m_max = max(measured) if measured else 0.0
    em_max = max(ems) if ems else 0.0
    orig_w = max(1.0, spec.rect.w)
    orig_h = max(1.0, spec.rect.h)
    max_box_w = max(1.0, page_w - 2.0 * _EDGE_PX)
    gate_pad = 0.10 * ppi
    # Padding scaled with the canvas coordinate system (96 px/in design units)
    # mirrors the conservative NATIVE-001 metrics so LibreOffice text does not
    # wrap differently than the PIL/YaHei measurement.
    unit = ppi / 96.0
    reflow = (not spec.pre) and len(src_lines) >= 2 and m_max > orig_w * 1.05
    single_wrap = (
        (not spec.pre)
        and len(src_lines) == 1
        and orig_w >= 60.0
        and m_max > orig_w * 1.5
    )
    if reflow or single_wrap:
        box_w = min(orig_w + 14.0 * unit, max_box_w)
        wrap_w = max(8.0, box_w - 16.0 * unit)
    else:
        desired = max(
            orig_w + 10.0 * unit,
            m_max * 1.07 + 30.0 * unit,
            em_max + 19.6 * unit,
        )
        box_w = min(desired, max_box_w)
        wrap_w = max(8.0, box_w - 10.0 * unit)
    wrapped = False
    if spec.pre:
        lines = src_lines
    elif reflow or single_wrap:
        lines, wrapped = _wrap_text_lines(
            src_lines, fs_px, bold, wrap_w, reflow=True
        )
    elif any(width + 8.0 * unit > box_w - 4.0 * unit for width in measured):
        lines, wrapped = _wrap_text_lines(
            src_lines, fs_px, bold, wrap_w, reflow=False
        )
    else:
        lines = src_lines
    if not lines:
        return None
    gate_inner = max(1.0, box_w - gate_pad)
    n_gate = 0
    for line in lines:
        em_width = _em_width_px(line, fs_px)
        n_gate += max(1, math.ceil(em_width / gate_inner - 1e-9))
    n_vis = len(lines)
    need_gate = n_gate * fs_px * 1.28
    need_vis = n_vis * fs_px * 1.30 + 6.0 * unit
    box_h = max(need_gate, need_vis)
    if use_orig_h:
        box_h = max(box_h, orig_h)
    text = "\n".join(lines)
    return _TextLayout(
        text=text,
        lines=lines,
        box_w=box_w,
        box_h=box_h,
        reflowed=reflow,
        wrapped=wrapped,
    )


def _position_box(
    spec: _TextBlockSpec,
    layout: _TextLayout,
    ppi: float,
    page_w: float,
    page_h: float,
) -> tuple[float, float, float, float]:
    max_w = max(1.0, page_w - 2.0 * _EDGE_PX)
    max_h = max(1.0, page_h - 2.0 * _EDGE_PX)
    w = min(layout.box_w, max_w)
    h = min(layout.box_h, max_h)
    orig = spec.rect
    frame_x = 0.02 * ppi
    frame_y = 0.01 * ppi
    if spec.align == "center":
        x = orig.x + orig.w / 2.0 - w / 2.0
    elif spec.align == "right":
        x = orig.x + orig.w - w + frame_x
    else:
        x = orig.x - frame_x
    if spec.valign == "middle":
        y = orig.y + orig.h / 2.0 - h / 2.0
    elif spec.valign == "bottom":
        y = orig.y + orig.h - h + frame_y
    else:
        y = orig.y - frame_y
    x = _clamp(x, _EDGE_PX, max(_EDGE_PX, page_w - _EDGE_PX - w))
    y = _clamp(y, _EDGE_PX, max(_EDGE_PX, page_h - _EDGE_PX - h))
    return x, y, w, h


def _relayout_placed(
    item: _PlacedText,
    new_pt: float,
    ppi: float,
    page_w: float,
    page_h: float,
) -> bool:
    layout = _compute_layout(
        item.spec, new_pt, ppi, page_w, page_h, use_orig_h=False
    )
    if layout is None:
        return False
    max_w = max(1.0, page_w - 2.0 * _EDGE_PX)
    max_h = max(1.0, page_h - 2.0 * _EDGE_PX)
    w = min(layout.box_w, max_w)
    h = min(layout.box_h, max_h)
    x = _clamp(item.x, _EDGE_PX, max(_EDGE_PX, page_w - _EDGE_PX - w))
    y = _clamp(item.y, _EDGE_PX, max(_EDGE_PX, page_h - _EDGE_PX - h))
    item.pt = new_pt
    item.layout = layout
    item.x = x
    item.y = y
    item.w = w
    item.h = h
    return True


def _fit_oversized_display_blocks(
    items: list[_PlacedText],
    ppi: float,
    page_w: float,
    page_h: float,
    min_pt: float,
) -> tuple[int, int]:
    """Fit oversized display text into the free vertical band around it.

    Large display blocks (font much larger than overlapping neighbours, e.g.
    hero numerals/headings) are repositioned into the vertical gap between the
    nearest horizontally-overlapping text above and below, shrinking only as
    much as needed to fit that band (never below ``min_pt``). This keeps
    body/caption text intact and avoids pushing dense pages off the canvas.
    """
    limit = _OVERLAP_LIMIT_IN2 * ppi * ppi
    gap = max(1.0, 0.02 * ppi)
    moves = 0
    shrunk_unique = 0

    def overlap_pair(a: _PlacedText, b: _PlacedText) -> tuple[float, float]:
        dx = min(a.x + a.w, b.x + b.w) - max(a.x, b.x)
        dy = min(a.y + a.h, b.y + b.h) - max(a.y, b.y)
        return dx, dy

    order = sorted(
        range(len(items)), key=lambda idx: (-items[idx].pt, items[idx].source_ref)
    )
    for idx in order:
        item = items[idx]
        if item.pt < 18.0:
            continue
        has_conflict = False
        for j, other in enumerate(items):
            if j == idx:
                continue
            dx, dy = overlap_pair(item, other)
            if (
                dx > 0
                and dy > 0
                and dx * dy > limit
                and item.pt >= other.pt * 1.4
            ):
                has_conflict = True
                break
        if not has_conflict:
            continue
        orig_w_px = item.spec.rect.w
        orig_h_px = item.spec.rect.h
        if item.pt >= 18.0 and item.w > orig_w_px * 1.25 and item.pt > min_pt + 0.01:
            layout = item.layout
            pt = item.pt
            shrunk_to_source = False
            while layout.box_h > orig_h_px and pt > min_pt + 0.01:
                new_pt = max(min_pt, round(pt * 0.94, 2))
                if new_pt >= pt:
                    new_pt = max(min_pt, pt - 0.5)
                if new_pt >= pt:
                    break
                next_layout = _compute_layout(
                    item.spec, new_pt, ppi, page_w, page_h, use_orig_h=False
                )
                if next_layout is None:
                    break
                pt = new_pt
                layout = next_layout
                shrunk_to_source = True
            if shrunk_to_source:
                width = min(layout.box_w, page_w - 2.0 * _EDGE_PX)
                height = min(layout.box_h, page_h - 2.0 * _EDGE_PX)
                item.pt = pt
                item.layout = layout
                item.x = _clamp(
                    item.x, _EDGE_PX, max(_EDGE_PX, page_w - _EDGE_PX - width)
                )
                item.y = _clamp(
                    item.y, _EDGE_PX, max(_EDGE_PX, page_h - _EDGE_PX - height)
                )
                item.w = width
                item.h = height
                moves += 1
                if not item.shrunk_for_overlap:
                    item.shrunk_for_overlap = True
                    shrunk_unique += 1
                still_conflict = False
                for j, other in enumerate(items):
                    if j == idx:
                        continue
                    dx, dy = overlap_pair(item, other)
                    if (
                        dx > 0
                        and dy > 0
                        and dx * dy > limit
                        and item.pt >= other.pt * 1.4
                    ):
                        still_conflict = True
                        break
                if not still_conflict:
                    continue
        item_center = item.y + item.h / 2.0
        above_bottoms: list[float] = []
        below_tops: list[float] = []
        for j, other in enumerate(items):
            if j == idx:
                continue
            dx, _ = overlap_pair(item, other)
            if dx <= 0.5:
                continue
            other_center = other.y + other.h / 2.0
            if other_center < item_center:
                above_bottoms.append(other.y + other.h)
            elif other_center > item_center:
                below_tops.append(other.y)
        band_top = (max(above_bottoms) + gap) if above_bottoms else _EDGE_PX
        band_bottom = (
            (min(below_tops) - gap) if below_tops else page_h - _EDGE_PX
        )
        if band_bottom <= band_top:
            continue
        available = band_bottom - band_top
        layout = item.layout
        pt = item.pt
        shrunk_here = False
        while layout.box_h > available and pt > min_pt + 0.01:
            new_pt = max(min_pt, round(pt * 0.94, 2))
            if new_pt >= pt:
                new_pt = max(min_pt, pt - 0.5)
            if new_pt >= pt:
                break
            next_layout = _compute_layout(
                item.spec, new_pt, ppi, page_w, page_h, use_orig_h=False
            )
            if next_layout is None:
                break
            pt = new_pt
            layout = next_layout
            shrunk_here = True
        if layout.box_h > available:
            alt_layout = _compute_layout(
                item.spec, pt, ppi, page_w, page_h, use_orig_h=False
            )
            if alt_layout is not None and alt_layout.box_h <= available:
                layout = alt_layout
            else:
                continue
        width = min(layout.box_w, page_w - 2.0 * _EDGE_PX)
        height = min(layout.box_h, page_h - 2.0 * _EDGE_PX)
        x = _clamp(item.x, _EDGE_PX, max(_EDGE_PX, page_w - _EDGE_PX - width))
        y = _clamp(item.y, band_top, max(band_top, band_bottom - height))
        item.pt = pt
        item.layout = layout
        item.x = x
        item.y = y
        item.w = width
        item.h = height
        moves += 1
        if shrunk_here and not item.shrunk_for_overlap:
            item.shrunk_for_overlap = True
            shrunk_unique += 1
    return moves, shrunk_unique


def _resolve_text_overlaps(
    items: list[_PlacedText],
    ppi: float,
    page_w: float,
    page_h: float,
    min_pt: float,
) -> tuple[int, int]:
    limit = _OVERLAP_LIMIT_IN2 * ppi * ppi
    gap = max(1.0, 0.02 * ppi)
    moves = 0
    shrunk_unique = 0
    total_ops = 0

    def pairs() -> list[tuple[int, int, float, float]]:
        found: list[tuple[int, int, float, float]] = []
        count = len(items)
        for i in range(count):
            a = items[i]
            for j in range(i + 1, count):
                b = items[j]
                dx = min(a.x + a.w, b.x + b.w) - max(a.x, b.x)
                dy = min(a.y + a.h, b.y + b.h) - max(a.y, b.y)
                if dx > 0 and dy > 0 and dx * dy > limit:
                    found.append((i, j, dx, dy))
        return found

    for _outer in range(40):
        for _pass in range(15):
            current = pairs()
            if not current:
                return moves, shrunk_unique
            any_move = False
            for i, j, _, _ in current:
                a = items[i]
                b = items[j]
                dx = min(a.x + a.w, b.x + b.w) - max(a.x, b.x)
                dy = min(a.y + a.h, b.y + b.h) - max(a.y, b.y)
                if dx <= 0 or dy <= 0 or dx * dy <= limit:
                    continue
                if a.y <= b.y:
                    upper, lower = a, b
                else:
                    upper, lower = b, a
                need = dy + gap
                need_x = dx + gap

                def overlap_score(
                    moving: _PlacedText, new_x: float, new_y: float
                ) -> float:
                    total = 0.0
                    for other in items:
                        if other is moving:
                            continue
                        ox = min(new_x + moving.w, other.x + other.w) - max(
                            new_x, other.x
                        )
                        oy = min(new_y + moving.h, other.y + other.h) - max(
                            new_y, other.y
                        )
                        if ox > 0 and oy > 0:
                            total += ox * oy
                    return total

                move_candidates: list[tuple[float, float, int, _PlacedText, float, float]] = []
                if upper.y - need >= _EDGE_PX:
                    new_y = max(upper.y - need, _EDGE_PX)
                    move_candidates.append(
                        (overlap_score(upper, upper.x, new_y), upper.pt, 1,
                         upper, upper.x, new_y)
                    )
                if lower.y + lower.h + need <= page_h - _EDGE_PX:
                    new_y = min(lower.y + need, page_h - _EDGE_PX - lower.h)
                    move_candidates.append(
                        (overlap_score(lower, lower.x, new_y), lower.pt, 0,
                         lower, lower.x, new_y)
                    )
                left, right = (a, b) if a.x <= b.x else (b, a)
                if left.x - need_x >= _EDGE_PX:
                    new_x = max(left.x - need_x, _EDGE_PX)
                    move_candidates.append(
                        (overlap_score(left, new_x, left.y), left.pt, 3,
                         left, new_x, left.y)
                    )
                if right.x + right.w + need_x <= page_w - _EDGE_PX:
                    new_x = min(right.x + need_x, page_w - _EDGE_PX - right.w)
                    move_candidates.append(
                        (overlap_score(right, new_x, right.y), right.pt, 2,
                         right, new_x, right.y)
                    )
                if move_candidates:
                    best = min(move_candidates, key=lambda c: (round(c[0], 4), c[1], c[2]))
                    _score, _pt, _tag, target, new_x, new_y = best
                    target.x = new_x
                    target.y = new_y
                    moves += 1
                    total_ops += 1
                    any_move = True
                else:
                    # No feasible move for this pair; leave it to shrink/residual pass.
                    pass
                if total_ops > 800:
                    break
            if not any_move or total_ops > 800:
                break
        current = pairs()
        if not current:
            break
        shrunk_this = False
        for i, j, _, _ in current:
            candidates = sorted(
                (items[i], items[j]), key=lambda it: (-it.pt, it.source_ref)
            )
            target = candidates[0]
            if target.pt > min_pt + 0.01:
                new_pt = max(min_pt, round(target.pt * 0.92, 2))
                if new_pt >= target.pt:
                    new_pt = max(min_pt, target.pt - 0.5)
                if _relayout_placed(target, new_pt, ppi, page_w, page_h):
                    if not target.shrunk_for_overlap:
                        target.shrunk_for_overlap = True
                        shrunk_unique += 1
                    shrunk_this = True
                    break
        if not shrunk_this:
            break
    return moves, shrunk_unique


def _effective_bg(
    shapes: Sequence[tuple[float, float, float, float, str | None]],
    page_bg: str,
    cx: float,
    cy: float,
) -> str:
    for x, y, w, h, fill in reversed(shapes):
        if fill is None:
            continue
        if x <= cx <= x + w and y <= cy <= y + h:
            return fill
    return page_bg


def _font_family_key(name: str) -> str:
    return re.sub(r"[\s\"']+", "", name).casefold()


_YAHEI_FAMILY_KEYS = frozenset(
    _font_family_key(item)
    for item in (
        "Microsoft YaHei",
        "Microsoft YaHei UI",
        "微软雅黑",
        "微软雅黑 UI",
    )
)


def _policy_allowed_families(policy: Any) -> tuple[str, ...]:
    allowed_fn = getattr(policy, "allowed_families", None)
    raw: Any = None
    if callable(allowed_fn):
        raw = allowed_fn()
    if raw is None:
        raw = getattr(policy, "allowed_font_families", None)
    if raw is None:
        raw = [getattr(policy, "require_font_family", FONT_FAMILY)]
    if isinstance(raw, str):
        raw = [raw]
    families: list[str] = []
    if isinstance(raw, (list, tuple, set, frozenset)):
        for item in raw:
            if isinstance(item, str) and item.strip():
                families.append(item.strip())
    if not families:
        families = [FONT_FAMILY]
    return tuple(families)


def _policy_font_settings(policy: Any) -> tuple[tuple[str, ...], str]:
    families = list(_policy_allowed_families(policy))
    lookup = {_font_family_key(item): item for item in families}
    fallback = families[0]
    required = getattr(policy, "require_font_family", FONT_FAMILY)
    if isinstance(required, str) and required.strip():
        key = _font_family_key(required)
        if key in lookup:
            fallback = lookup[key]
        elif key in _YAHEI_FAMILY_KEYS:
            for candidate_key, candidate_name in lookup.items():
                if candidate_key in _YAHEI_FAMILY_KEYS:
                    fallback = candidate_name
                    break
    return tuple(families), fallback


def _resolve_font_family(
    source_family: str | None,
    allowed_families: Sequence[str],
    fallback_family: str,
) -> tuple[str, bool]:
    if not source_family:
        return fallback_family, False
    lookup = {_font_family_key(item): item for item in allowed_families}
    key = _font_family_key(source_family)
    if key in lookup:
        return lookup[key], False
    if key in _YAHEI_FAMILY_KEYS:
        for candidate_key, candidate_name in lookup.items():
            if candidate_key in _YAHEI_FAMILY_KEYS:
                return candidate_name, False
    return fallback_family, True


def _letter_spacing_pt(
    letter_spacing_px: float | None,
    ppi: float,
    scale: float = 1.0,
) -> float | None:
    if letter_spacing_px is None:
        return None
    value = letter_spacing_px * _PT_PER_IN / ppi * scale
    return round(_clamp(value, -20.0, 200.0), 2)


def _remap_runs_to_text(
    runs: Sequence[_TextRunSpec],
    original_text: str,
    final_text: str,
) -> list[_TextRunSpec]:
    if not runs:
        return []
    if original_text == final_text:
        return list(runs)
    nonws: list[tuple[str, int]] = []
    for index, run in enumerate(runs):
        for ch in run.text:
            if not ch.isspace():
                nonws.append((ch, index))
    original_nonws = "".join(ch for ch, _ in nonws)
    final_nonws = "".join(ch for ch in final_text if not ch.isspace())
    if original_nonws != final_nonws:
        return []
    segments: list[tuple[str, int]] = []
    cursor = 0
    last_index = nonws[0][1] if nonws else 0
    for ch in final_text:
        if ch.isspace():
            if not segments and cursor < len(nonws):
                style_index = nonws[cursor][1]
            else:
                style_index = last_index
        else:
            if cursor >= len(nonws) or nonws[cursor][0] != ch:
                return []
            style_index = nonws[cursor][1]
            cursor += 1
            last_index = style_index
        if segments and segments[-1][1] == style_index:
            segments[-1] = (segments[-1][0] + ch, style_index)
        else:
            segments.append((ch, style_index))
    result: list[_TextRunSpec] = []
    for text_segment, style_index in segments:
        base = runs[style_index]
        result.append(
            _TextRunSpec(
                text=text_segment,
                bold=base.bold,
                italic=base.italic,
                color=base.color,
                font_size_px=base.font_size_px,
                font_family=base.font_family,
                letter_spacing_px=base.letter_spacing_px,
            )
        )
    if "".join(run.text for run in result) != final_text:
        return []
    return result


def _editability_policy_from_adapter(policy: Any) -> EditabilityGatePolicy:
    design_fields = frozenset(
        getattr(EditabilityGatePolicy, "__dataclass_fields__", {}).keys()
    )
    kwargs: dict[str, Any] = {}
    for name in (
        "min_native_object_ratio",
        "require_all_text_editable",
        "require_notes",
        "require_font_family",
        "require_ea_font",
        "min_font_pt",
        "forbid_svg_only_blip",
        "forbid_external_relationships",
        "max_picture_area_ratio",
        "allowed_font_families",
        "font_size_mode",
        "reading_min_font_pt",
    ):
        if name not in design_fields:
            continue
        if name == "allowed_font_families":
            kwargs[name] = tuple(_policy_allowed_families(policy))
            continue
        if not hasattr(policy, name):
            continue
        kwargs[name] = getattr(policy, name)
    try:
        return EditabilityGatePolicy(**kwargs)
    except Exception as exc:
        raise _fail(
            "invalid_policy",
            f"无法将适配器策略映射到可编辑语义门：{exc}",
        ) from exc


def _editability_policy_can_represent(policy: Any) -> bool:
    design_fields = frozenset(
        getattr(EditabilityGatePolicy, "__dataclass_fields__", {}).keys()
    )
    allowed = _policy_allowed_families(policy)
    required = getattr(policy, "require_font_family", FONT_FAMILY)
    required_key = _font_family_key(str(required))
    nondefault = [item for item in allowed if _font_family_key(str(item)) != required_key]
    if nondefault and "allowed_font_families" not in design_fields:
        return False
    mode = getattr(policy, "font_size_mode", "projection")
    if mode != "projection" and "font_size_mode" not in design_fields:
        return False
    if mode == "reading":
        if "reading_min_font_pt" not in design_fields:
            return False
    return True


def _editability_from_adapter_report(adapter_report: Mapping[str, Any]) -> _EditabilitySummary:
    gate_results = adapter_report.get("gate_results", {})
    if not isinstance(gate_results, Mapping):
        gate_results = {}
    ok = True
    issues: list[str] = []
    for key in ("semantic", "policy"):
        gate = gate_results.get(key)
        if not isinstance(gate, Mapping):
            continue
        if not bool(gate.get("ok", True)):
            ok = False
        raw_issues = gate.get("issues", [])
        if isinstance(raw_issues, Sequence) and not isinstance(
            raw_issues, (str, bytes, bytearray)
        ):
            for item in raw_issues:
                cleaned = redact_report_text(str(item))
                if cleaned not in issues:
                    issues.append(cleaned)
    min_font = adapter_report.get("min_font_pt")
    return _EditabilitySummary(
        ok=ok,
        issues=issues,
        native_object_ratio=float(adapter_report.get("native_object_ratio", 0.0) or 0.0),
        min_font_pt=float(min_font) if isinstance(min_font, (int, float)) else None,
        mode="adapter_semantic_fallback",
    )


def _optional_override(value: Any, name: str, *, allow_empty: bool = False) -> str | None:
    if value is None:
        return None
    if not isinstance(value, str):
        raise _fail("invalid_argument", f"{name} 必须是字符串或 null")
    if not allow_empty and not value.strip():
        raise _fail("invalid_argument", f"{name} 不能为空白字符串")
    return value


def _make_native_text_run(
    run_cls: Any,
    run_fields: frozenset[str],
    *,
    text: str,
    bold: bool | None,
    italic: bool | None,
    color: str | None,
    font_family: str | None,
    font_size_pt: float | None,
    char_spacing_pt: float | None,
) -> Any | None:
    if run_cls is None:
        return None
    kwargs: dict[str, Any] = {"text": text}
    optional = {
        "bold": bold,
        "italic": italic,
        "color": color,
        "font_family": font_family,
        "font_size_pt": font_size_pt,
        "char_spacing_pt": char_spacing_pt,
    }
    for key, value in optional.items():
        if key in run_fields:
            kwargs[key] = value
    try:
        return run_cls(**kwargs)
    except TypeError:
        return None


def _map_snapshot_page(
    page: _PageSpec,
    page_no: int,
    canvas: CanvasSpec,
    min_pt: float,
    max_pt: float,
    allowed_families: Sequence[str] = (FONT_FAMILY,),
    fallback_family: str = FONT_FAMILY,
) -> tuple[
    NativePageBlueprint,
    _PageDiagnostics,
    list[dict[str, Any]],
    dict[int, float],
]:
    ppi = canvas.px_per_inch
    page_w = canvas.source_width_px
    page_h = canvas.source_height_px
    width_in = canvas.width_in
    height_in = canvas.height_in
    diag = _PageDiagnostics(
        page=page_no,
        role=page.role,
        background=page.background,
    )
    skipped: list[dict[str, Any]] = []
    raster_scales: dict[int, float] = {}

    def skip(kind: str, ref: str, reason: str) -> None:
        skipped.append(
            {
                "page": page_no,
                "kind": kind,
                "source_ref": ref,
                "reason": reason,
            }
        )

    native_shapes: list[NativeShape] = []
    shape_geo: list[tuple[float, float, float, float, str | None]] = []
    for idx, shape_spec in enumerate(page.shapes):
        ref = shape_spec.source_ref or f"p{page_no:02d}.shape[{idx}]"
        left = _clamp(shape_spec.rect.x, 0.0, page_w)
        top = _clamp(shape_spec.rect.y, 0.0, page_h)
        right = _clamp(shape_spec.rect.x + shape_spec.rect.w, 0.0, page_w)
        bottom = _clamp(shape_spec.rect.y + shape_spec.rect.h, 0.0, page_h)
        width = right - left
        height = bottom - top
        if width < 0.5 or height < 0.5:
            skip("shape", ref, "位于页面外或尺寸退化")
            continue
        line_color = (
            shape_spec.line_color
            if (shape_spec.line_color and shape_spec.line_width_px > 0)
            else None
        )
        if shape_spec.fill is None and line_color is None:
            skip("shape", ref, "无可见填充或边线")
            continue
        if shape_spec.shadow:
            diag.shadow_cleared += 1
        kind: Literal["rect", "rounded_rect", "pill", "circle"]
        raw_kind = shape_spec.kind
        if raw_kind is not None:
            kind = cast(Literal["rect", "rounded_rect", "pill", "circle"], raw_kind)
        else:
            kind = "rect"
        radius_frac = 0.0
        tiny = min(width, height)
        if raw_kind is None:
            radius_px = min(shape_spec.radius_px, tiny / 2.0)
            if radius_px <= 0.01:
                kind = "rect"
            elif abs(width - height) <= 0.5 and radius_px >= tiny * 0.49:
                kind = "circle"
                radius_frac = 0.5
            elif radius_px >= tiny * 0.49:
                kind = "pill"
                radius_frac = 0.5
            else:
                kind = "rounded_rect"
                radius_frac = radius_px / tiny
        elif raw_kind == "rounded_rect":
            radius_frac = _clamp(shape_spec.radius_px / tiny, 0.0, 0.5)
        elif raw_kind in ("pill", "circle"):
            radius_frac = 0.5
        rect_in = _rect_inches(left, top, width, height, ppi, width_in, height_in)
        if rect_in.w <= 0.0005 or rect_in.h <= 0.0005:
            skip("shape", ref, "缩放后尺寸退化")
            continue
        line_width_pt = 1.0
        if line_color is not None:
            line_width_pt = _clamp(shape_spec.line_width_px * _PT_PER_IN / ppi, 0.25, 20.0)
        native_shapes.append(
            NativeShape(
                rect=rect_in,
                kind=kind,
                source_ref=ref,
                fill=shape_spec.fill,
                line_color=line_color,
                line_width_pt=round(line_width_pt, 2),
                dashed=shape_spec.dashed,
                radius=round(radius_frac, 4),
                shadow=False,
            )
        )
        shape_geo.append((left, top, width, height, shape_spec.fill))

    native_lines: list[NativeLine] = []
    for idx, line_spec in enumerate(page.lines):
        ref = line_spec.source_ref or f"p{page_no:02d}.line[{idx}]"
        x1_in = round(_clamp(line_spec.x1 / ppi, 0.0, width_in), 4)
        y1_in = round(_clamp(line_spec.y1 / ppi, 0.0, height_in), 4)
        x2_in = round(_clamp(line_spec.x2 / ppi, 0.0, width_in), 4)
        y2_in = round(_clamp(line_spec.y2 / ppi, 0.0, height_in), 4)
        if x1_in == x2_in and y1_in == y2_in:
            skip("line", ref, "线段长度为 0 或位于页面外")
            continue
        width_pt = _clamp(line_spec.width_px * _PT_PER_IN / ppi, 0.25, 20.0)
        native_lines.append(
            NativeLine(
                x1=x1_in,
                y1=y1_in,
                x2=x2_in,
                y2=y2_in,
                source_ref=ref,
                color=line_spec.color,
                width_pt=round(width_pt, 2),
                dashed=line_spec.dashed,
            )
        )

    placed_texts: list[_PlacedText] = []
    max_box_h = page_h - 2.0 * _EDGE_PX
    for idx, text_spec in enumerate(page.text_blocks):
        ref = text_spec.source_ref or f"p{page_no:02d}.text[{idx}]"
        if not text_spec.text.strip():
            skip("text", ref, "空白文本块")
            continue
        block_family, block_family_normalized = _resolve_font_family(
            text_spec.font_family, allowed_families, fallback_family
        )
        if text_spec.font_family is not None:
            if block_family_normalized:
                diag.normalized_font_blocks += 1
            else:
                diag.passed_through_font_blocks += 1
        if block_family not in diag.font_families_used:
            diag.font_families_used.append(block_family)
        pt, clamped_min, clamped_max = _normalize_pt(
            text_spec.font_size_px, ppi, min_pt, max_pt
        )
        if clamped_min:
            diag.clamped_min_font_blocks += 1
        if clamped_max:
            diag.clamped_max_font_blocks += 1
        layout = _compute_layout(
            text_spec,
            pt,
            ppi,
            page_w,
            page_h,
            use_orig_h=True,
            min_pt=min_pt,
            max_pt=max_pt,
        )
        if layout is None:
            skip("text", ref, "空白文本块")
            continue
        if layout.box_h > max_box_h:
            fit_shrunk_this = False
            while pt > min_pt + 0.01 and layout.box_h > max_box_h:
                new_pt = max(min_pt, round(pt * 0.92, 2))
                if new_pt >= pt:
                    new_pt = max(min_pt, pt - 0.5)
                if new_pt >= pt:
                    break
                next_layout = _compute_layout(
                    text_spec,
                    new_pt,
                    ppi,
                    page_w,
                    page_h,
                    use_orig_h=False,
                    min_pt=min_pt,
                    max_pt=max_pt,
                )
                if next_layout is None:
                    break
                pt = new_pt
                layout = next_layout
                fit_shrunk_this = True
            if fit_shrunk_this:
                diag.shrunk_for_fit_blocks += 1
        if layout.reflowed:
            diag.reflowed_text_blocks += 1
        if layout.wrapped:
            diag.wrapped_text_blocks += 1
        x, y, w, h = _position_box(text_spec, layout, ppi, page_w, page_h)
        placed_texts.append(
            _PlacedText(
                spec=text_spec,
                pt=pt,
                layout=layout,
                x=x,
                y=y,
                w=w,
                h=h,
                source_ref=ref,
                clamped_min=clamped_min,
                clamped_max=clamped_max,
            )
        )

    fit_moves, fit_shrunk = _fit_oversized_display_blocks(
        placed_texts, ppi, page_w, page_h, min_pt
    )
    moves, shrunk_count = _resolve_text_overlaps(
        placed_texts, ppi, page_w, page_h, min_pt
    )
    diag.overlap_moves = fit_moves + moves
    diag.shrunk_for_overlap_blocks = fit_shrunk + shrunk_count

    native_texts: list[NativeTextBlock] = []
    for item in placed_texts:
        rect_in = _rect_inches(item.x, item.y, item.w, item.h, ppi, width_in, height_in)
        if rect_in.w <= 0.0005 or rect_in.h <= 0.0005:
            skip("text", item.source_ref, "缩放后文本框退化")
            continue
        cx = item.x + item.w / 2.0
        cy = item.y + item.h / 2.0
        background = _effective_bg(shape_geo, page.background, cx, cy)
        color = _fix_contrast(item.spec.color, background, item.pt, item.spec.bold)
        if color != item.spec.color:
            diag.contrast_adjusted_blocks += 1
        line_spacing = _clamp(item.spec.line_height, 0.8, 1.25)
        block_family, _ = _resolve_font_family(
            item.spec.font_family, allowed_families, fallback_family
        )
        if block_family not in diag.font_families_used:
            diag.font_families_used.append(block_family)
        nominal_block_pt = item.spec.font_size_px * _PT_PER_IN / ppi
        font_scale = item.pt / nominal_block_pt if nominal_block_pt > 0 else 1.0
        block_spacing_pt = _letter_spacing_pt(
            item.spec.letter_spacing_px, ppi, font_scale
        )
        remapped_runs = _remap_runs_to_text(
            item.spec.runs, item.spec.text, item.layout.text
        )
        if item.spec.runs:
            diag.input_run_blocks += 1
            diag.input_run_segments += len(item.spec.runs)
        native_runs: list[Any] = []
        run_texts: list[str] = []
        for run_spec in remapped_runs:
            if not run_spec.text:
                continue
            run_family = block_family
            if run_spec.font_family is not None:
                run_family, run_family_normalized = _resolve_font_family(
                    run_spec.font_family, allowed_families, block_family
                )
                if run_family_normalized:
                    diag.normalized_font_runs += 1
                else:
                    diag.passed_through_font_runs += 1
                if run_family not in diag.font_families_used:
                    diag.font_families_used.append(run_family)
            run_size_pt: float | None = None
            if run_spec.font_size_px is not None:
                run_nominal = run_spec.font_size_px * _PT_PER_IN / ppi * font_scale
                run_size_pt = round(_clamp(run_nominal, min_pt, max_pt), 2)
            run_spacing_pt = _letter_spacing_pt(
                run_spec.letter_spacing_px, ppi, font_scale
            )
            run_bold = (
                run_spec.bold if run_spec.bold is not None else None
            )
            run_italic = (
                run_spec.italic if run_spec.italic is not None else None
            )
            run_color: str | None = None
            if run_spec.color is not None:
                run_color = _fix_contrast(
                    run_spec.color,
                    background,
                    run_size_pt if run_size_pt is not None else item.pt,
                    bool(run_bold if run_bold is not None else item.spec.bold),
                )
                if run_color != run_spec.color:
                    diag.contrast_adjusted_runs += 1
            effective_italic = (
                run_italic if run_italic is not None else item.spec.italic
            )
            if effective_italic:
                diag.italic_runs += 1
            effective_spacing = (
                run_spec.letter_spacing_px
                if run_spec.letter_spacing_px is not None
                else item.spec.letter_spacing_px
            )
            if effective_spacing not in (None, 0.0):
                diag.letter_spacing_runs += 1
            if _RICH_TEXT_SUPPORTED and _NATIVE_TEXT_RUN_CLS is not None:
                constructed = _make_native_text_run(
                    _NATIVE_TEXT_RUN_CLS,
                    _NATIVE_RUN_FIELDS,
                    text=run_spec.text,
                    bold=run_bold,
                    italic=run_italic,
                    color=run_color,
                    font_family=run_family,
                    font_size_pt=run_size_pt,
                    char_spacing_pt=run_spacing_pt,
                )
                if constructed is None:
                    native_runs = []
                    run_texts = []
                    break
                native_runs.append(constructed)
            run_texts.append(run_spec.text)
        if not remapped_runs:
            if item.spec.italic:
                diag.italic_runs += 1
            if item.spec.letter_spacing_px not in (None, 0.0):
                diag.letter_spacing_runs += 1
        if not _RICH_TEXT_SUPPORTED or "".join(run_texts) != item.layout.text:
            native_runs = []
        block_kwargs: dict[str, Any] = {
            "text": item.layout.text,
            "rect": rect_in,
            "source_ref": item.source_ref,
            "font_size_pt": round(item.pt, 2),
            "color": color,
            "bold": item.spec.bold,
            "align": item.spec.align,
            "valign": item.spec.valign,
            "line_spacing": round(line_spacing, 3),
        }
        if _RICH_TEXT_SUPPORTED and "font_family" in _NATIVE_TEXT_FIELDS:
            block_kwargs["font_family"] = block_family
        if _RICH_TEXT_SUPPORTED and "italic" in _NATIVE_TEXT_FIELDS:
            block_kwargs["italic"] = item.spec.italic
        if _RICH_TEXT_SUPPORTED and "char_spacing_pt" in _NATIVE_TEXT_FIELDS:
            block_kwargs["char_spacing_pt"] = block_spacing_pt
        if _RICH_TEXT_SUPPORTED and "runs" in _NATIVE_TEXT_FIELDS and native_runs:
            block_kwargs["runs"] = native_runs
        native_texts.append(NativeTextBlock(**block_kwargs))

    native_images: list[NativeImage] = []
    for idx, image_spec in enumerate(page.images):
        ref = image_spec.source_ref or f"p{page_no:02d}.image[{idx}]"
        left = _clamp(image_spec.rect.x, 0.0, page_w)
        top = _clamp(image_spec.rect.y, 0.0, page_h)
        right = _clamp(image_spec.rect.x + image_spec.rect.w, 0.0, page_w)
        bottom = _clamp(image_spec.rect.y + image_spec.rect.h, 0.0, page_h)
        width = right - left
        height = bottom - top
        if width < 0.5 or height < 0.5:
            skip("image", ref, "位于页面外或尺寸退化")
            continue
        area_ratio = (width * height) / max(1.0, page_w * page_h)
        if area_ratio >= 0.90:
            raise _fail(
                "full_page_raster_forbidden",
                f"第{page_no}页图片覆盖整页（{area_ratio:.0%}），禁止整页截图假原生；"
                "正文/标题/数据必须保留为原生文本，仅允许局部插图图层",
            )
        rect_in = _rect_inches(left, top, width, height, ppi, width_in, height_in)
        if rect_in.w <= 0.0005 or rect_in.h <= 0.0005:
            skip("image", ref, "缩放后尺寸退化")
            continue
        if image_spec.raster_scale is not None:
            raster_scales[len(native_images)] = image_spec.raster_scale
        native_images.append(
            NativeImage(
                path=image_spec.path,
                rect=rect_in,
                source_ref=ref,
                fit=image_spec.fit,  # type: ignore[arg-type]
                alt=image_spec.alt,
            )
        )

    if page.notes.strip():
        notes = page.notes
    else:
        notes = _default_notes(
            page_no,
            page.role,
            len(native_texts),
            len(native_shapes),
            len(native_lines),
            len(native_images),
        )
        diag.notes_synthesized = True
    diag.shapes = len(native_shapes)
    diag.lines = len(native_lines)
    diag.text_blocks = len(native_texts)
    diag.images = len(native_images)
    diag.notes_chars = len(notes.strip())
    page_bp = NativePageBlueprint(
        role=page.role,
        background=page.background,
        shapes=native_shapes,
        lines=native_lines,
        text_blocks=native_texts,
        images=native_images,
        notes=notes,
    )
    return page_bp, diag, skipped, raster_scales


def _aggregate_policy_counts(pages: Sequence[_PageDiagnostics]) -> dict[str, Any]:
    families = sorted({item for p in pages for item in p.font_families_used})
    return {
        "clamped_min_blocks": sum(p.clamped_min_font_blocks for p in pages),
        "clamped_max_blocks": sum(p.clamped_max_font_blocks for p in pages),
        "reflowed_blocks": sum(p.reflowed_text_blocks for p in pages),
        "wrapped_blocks": sum(p.wrapped_text_blocks for p in pages),
        "overlap_moves": sum(p.overlap_moves for p in pages),
        "shrunk_for_overlap_blocks": sum(p.shrunk_for_overlap_blocks for p in pages),
        "shrunk_for_fit_blocks": sum(p.shrunk_for_fit_blocks for p in pages),
        "contrast_adjusted_blocks": sum(p.contrast_adjusted_blocks for p in pages),
        "contrast_adjusted_runs": sum(p.contrast_adjusted_runs for p in pages),
        "shadow_cleared": sum(p.shadow_cleared for p in pages),
        "normalized_font_blocks": sum(p.normalized_font_blocks for p in pages),
        "normalized_font_runs": sum(p.normalized_font_runs for p in pages),
        "passed_through_font_blocks": sum(
            p.passed_through_font_blocks for p in pages
        ),
        "passed_through_font_runs": sum(p.passed_through_font_runs for p in pages),
        "input_run_blocks": sum(p.input_run_blocks for p in pages),
        "input_run_segments": sum(p.input_run_segments for p in pages),
        "italic_runs": sum(p.italic_runs for p in pages),
        "letter_spacing_runs": sum(p.letter_spacing_runs for p in pages),
        "font_families_output": families,
        "notes_synthesized_pages": sum(1 for p in pages if p.notes_synthesized),
    }


def _policy_warnings(
    counts: Mapping[str, Any], min_pt: float, max_pt: float
) -> list[str]:
    warnings: list[str] = []
    clamped_min = int(counts.get("clamped_min_blocks", 0))
    if clamped_min:
        warnings.append(
            f"共 {clamped_min} 个文本块字号低于 {min_pt:g}pt，已提升到下限（文本未丢失）"
        )
    clamped_max = int(counts.get("clamped_max_blocks", 0))
    if clamped_max:
        warnings.append(
            f"共 {clamped_max} 个文本块字号高于 {max_pt:g}pt，已封顶到上限"
        )
    reflowed = int(counts.get("reflowed_blocks", 0))
    if reflowed:
        warnings.append(f"共 {reflowed} 个文本块按字体度量与原列宽重排换行（文本未丢失）")
    wrapped = int(counts.get("wrapped_blocks", 0))
    if wrapped:
        warnings.append(f"共 {wrapped} 个文本块为避免溢出自动换行/重排（文本未丢失）")
    shrunk_overlap = int(counts.get("shrunk_for_overlap_blocks", 0))
    if shrunk_overlap:
        warnings.append(
            f"共 {shrunk_overlap} 个文本块为消除重叠自动缩小字号（文本未丢失）"
        )
    shrunk_fit = int(counts.get("shrunk_for_fit_blocks", 0))
    if shrunk_fit:
        warnings.append(f"共 {shrunk_fit} 个文本块为避免超出页面高度自动缩小字号")
    contrast = int(counts.get("contrast_adjusted_blocks", 0))
    if contrast:
        warnings.append(f"共 {contrast} 个文本块颜色按 WCAG 对比度自动修正")
    shadows = int(counts.get("shadow_cleared", 0))
    if shadows:
        warnings.append(f"已清除 {shadows} 个阴影（无阴影/清除主题样式规则）")
    fonts = int(counts.get("normalized_font_blocks", 0))
    font_runs = int(counts.get("normalized_font_runs", 0))
    if fonts or font_runs:
        warnings.append(
            "字体族按允许清单回退默认字体（涉及 "
            f"{fonts} 个文本块 / {font_runs} 个富文本 run）"
        )
    notes = int(counts.get("notes_synthesized_pages", 0))
    if notes:
        warnings.append(f"共 {notes} 页缺失备注，已写入确定性页面说明")
    return warnings


def _snapshot_to_outcome(
    snapshot: Mapping[str, Any],
    *,
    canvas: Any,
    title: str | None,
    author: str | None,
    min_font_pt: float,
    max_font_pt: float,
    allowed_families: Sequence[str] = (FONT_FAMILY,),
    fallback_family: str = FONT_FAMILY,
) -> _ConversionOutcome:
    deck_spec = _parse_snapshot(snapshot)
    min_value, max_value = _validate_font_bounds(min_font_pt, max_font_pt)
    canvas_spec = _resolve_snapshot_canvas(
        canvas, deck_spec.width_px, deck_spec.height_px
    )
    title_override = _optional_override(title, "title")
    author_override = _optional_override(author, "author", allow_empty=True)
    deck_title = title_override if title_override is not None else deck_spec.title
    deck_author = author_override if author_override is not None else deck_spec.author
    pages: list[NativePageBlueprint] = []
    diagnostics: list[_PageDiagnostics] = []
    skipped: list[dict[str, Any]] = []
    raster_scales: dict[tuple[int, int], float] = {}
    for page_index, page_spec in enumerate(deck_spec.pages, start=1):
        mapping_families = (
            tuple(allowed_families)
            if _RICH_TEXT_SUPPORTED
            else (fallback_family,)
        )
        page_bp, diag, page_skipped, page_raster = _map_snapshot_page(
            page_spec,
            page_index,
            canvas_spec,
            min_value,
            max_value,
            mapping_families,
            fallback_family,
        )
        pages.append(page_bp)
        diagnostics.append(diag)
        skipped.extend(page_skipped)
        for image_index, scale in page_raster.items():
            raster_scales[(page_index, image_index)] = scale
    blueprint = NativeDeckBlueprint(
        title=deck_title,
        pages=pages,
        author=deck_author,
        width_in=canvas_spec.width_in,
        height_in=canvas_spec.height_in,
        units="inches",
    )
    problems = blueprint.validate()
    if problems:
        raise _fail("invalid_blueprint", "生成的 NativeDeckBlueprint 校验失败", problems)
    counts = _aggregate_policy_counts(diagnostics)
    font_policy: dict[str, Any] = {
        "min_font_pt": min_value,
        "max_font_pt": max_value,
        "scale_pt_per_px": round(canvas_spec.pt_per_px, 6),
        "font_family_output": fallback_family,
        "allowed_font_families": list(allowed_families),
        "rich_text_supported": _RICH_TEXT_SUPPORTED,
        **counts,
    }
    return _ConversionOutcome(
        blueprint=blueprint,
        pages=diagnostics,
        warnings=_policy_warnings(counts, min_value, max_value),
        skipped=skipped,
        canvas_report=canvas_spec.to_report(),
        font_policy=font_policy,
        raster_scales=raster_scales,
    )


def snapshot_to_blueprint(
    snapshot: Mapping[str, Any],
    *,
    canvas: Any | None = None,
    title: str | None = None,
    author: str | None = None,
    min_font_pt: float = DEFAULT_MIN_FONT_PT,
    max_font_pt: float = DEFAULT_MAX_FONT_PT,
    allowed_font_families: Sequence[str] | None = None,
) -> NativeDeckBlueprint:
    """Convert a structured DOM snapshot mapping into a NativeDeckBlueprint.

    Pure deterministic mapping: 1920×1080 px source geometry maps to the
    target canvas (default 13.333×7.5in; ``canvas="wide"`` = 20×11.25in),
    font sizes are scaled by ``72 / px_per_inch`` and clamped to
    ``[min_font_pt, max_font_pt]``, overflow is wrapped/grown without dropping
    text, and shadows are cleared.
    """
    families: tuple[str, ...]
    if allowed_font_families is not None:
        families = tuple(
            item.strip()
            for item in allowed_font_families
            if isinstance(item, str) and item.strip()
        )
        if not families:
            families = (FONT_FAMILY,)
    else:
        families = (FONT_FAMILY,)
    fallback = families[0]
    for item in families:
        if _font_family_key(item) in _YAHEI_FAMILY_KEYS:
            fallback = item
            break
    return _snapshot_to_outcome(
        snapshot,
        canvas=canvas,
        title=title,
        author=author,
        min_font_pt=min_font_pt,
        max_font_pt=max_font_pt,
        allowed_families=families,
        fallback_family=fallback,
    ).blueprint


def _classify_mapping(payload: Mapping[str, Any]) -> str:
    kind = payload.get("kind")
    if kind == "dom_snapshot":
        return "snapshot"
    if kind == "native_blueprint":
        return "blueprint"
    if "width_px" in payload or "height_px" in payload:
        return "snapshot"
    if "width" in payload and "height" in payload and "width_in" not in payload:
        return "snapshot"
    if "width_in" in payload or "height_in" in payload or "units" in payload:
        return "blueprint"
    pages = payload.get("pages")
    if isinstance(pages, (list, tuple)) and pages:
        first = pages[0]
        if isinstance(first, Mapping):
            if any(
                key in first
                for key in ("title_box", "title_size_pt", "subtitle_size_pt")
            ):
                return "blueprint"
            blocks = first.get("text_blocks", [])
            if isinstance(blocks, (list, tuple)):
                for block in blocks:
                    if isinstance(block, Mapping) and "font_size_pt" in block:
                        return "blueprint"
    return "snapshot"


def _scale_font_value(
    value: float, factor: float, min_pt: float, max_pt: float
) -> tuple[float, bool, bool]:
    scaled = value * factor
    if scaled < min_pt:
        return min_pt, True, False
    if scaled > max_pt:
        return max_pt, False, True
    return round(scaled, 2), False, False


def _scale_rect_in_place(
    rect: NativeRect,
    sx: float,
    sy: float,
    limit_w: float,
    limit_h: float,
) -> None:
    left = round(_clamp(rect.x * sx, 0.0, limit_w), 4)
    top = round(_clamp(rect.y * sy, 0.0, limit_h), 4)
    right = round(_clamp((rect.x + rect.w) * sx, 0.0, limit_w), 4)
    bottom = round(_clamp((rect.y + rect.h) * sy, 0.0, limit_h), 4)
    width = round(max(0.0001, right - left), 4)
    height = round(max(0.0001, bottom - top), 4)
    if left + width > limit_w:
        width = round(max(0.0001, limit_w - left), 4)
    if top + height > limit_h:
        height = round(max(0.0001, limit_h - top), 4)
    rect.x = left
    rect.y = top
    rect.w = width
    rect.h = height


def _scale_line_in_place(
    line: NativeLine,
    sx: float,
    sy: float,
    limit_w: float,
    limit_h: float,
) -> None:
    x1 = round(_clamp(line.x1 * sx, 0.0, limit_w), 4)
    y1 = round(_clamp(line.y1 * sy, 0.0, limit_h), 4)
    x2 = round(_clamp(line.x2 * sx, 0.0, limit_w), 4)
    y2 = round(_clamp(line.y2 * sy, 0.0, limit_h), 4)
    if x1 == x2 and y1 == y2:
        if x2 < limit_w:
            x2 = round(min(limit_w, x2 + 0.0005), 4)
        else:
            x1 = round(max(0.0, x1 - 0.0005), 4)
    line.x1, line.y1, line.x2, line.y2 = x1, y1, x2, y2


def _blueprint_to_outcome(
    source_blueprint: NativeDeckBlueprint,
    *,
    canvas: Any | None,
    title: str | None,
    author: str | None,
    min_font_pt: float,
    max_font_pt: float,
) -> _ConversionOutcome:
    source_problems = source_blueprint.validate()
    if source_problems:
        raise _fail("invalid_blueprint", "输入 NativeDeckBlueprint 校验失败", source_problems)
    min_value, max_value = _validate_font_bounds(min_font_pt, max_font_pt)
    title_override = _optional_override(title, "title")
    author_override = _optional_override(author, "author", allow_empty=True)
    bp = copy.deepcopy(source_blueprint)
    source_w = float(bp.width_in)
    source_h = float(bp.height_in)
    source_units = bp.units
    warnings_extra: list[str] = []
    per_page_clamped_min: list[int] = [0] * len(bp.pages)
    per_page_clamped_max: list[int] = [0] * len(bp.pages)
    font_scale = 1.0
    if canvas is not None:
        if source_units != "inches":
            raise _fail(
                "invalid_blueprint",
                f"仅支持 units='inches' 的 NativeDeckBlueprint 按 canvas 重缩放；"
                f"当前 units={source_units!r}，请先转换单位或省略 canvas 保留原画布",
            )
        mode, target_w, target_h = _resolve_target_dims(canvas)
        _check_aspect(source_w, source_h, target_w, target_h, context="目标画布")
        sx = target_w / source_w
        sy = target_h / source_h
        font_scale = sx
        limit_w = target_w
        limit_h = target_h

        def scale_rect(rect: NativeRect | None) -> None:
            if rect is not None:
                _scale_rect_in_place(rect, sx, sy, limit_w, limit_h)

        def scale_font(value: float, page_index: int) -> float:
            new_value, clamped_min, clamped_max = _scale_font_value(
                value, font_scale, min_value, max_value
            )
            if clamped_min:
                per_page_clamped_min[page_index] += 1
            if clamped_max:
                per_page_clamped_max[page_index] += 1
            return new_value

        for page_index, page in enumerate(bp.pages):
            scale_rect(page.title_box)
            scale_rect(page.subtitle_box)
            page.title_size_pt = scale_font(page.title_size_pt, page_index)
            page.subtitle_size_pt = scale_font(page.subtitle_size_pt, page_index)
            for block in page.text_blocks:
                scale_rect(block.rect)
                block.font_size_pt = scale_font(block.font_size_pt, page_index)
                block_any = cast(Any, block)
                if getattr(block_any, "char_spacing_pt", None) is not None:
                    block_any.char_spacing_pt = round(
                        _clamp(float(block_any.char_spacing_pt) * sx, -20.0, 200.0), 2
                    )
                runs_attr = getattr(block_any, "runs", None)
                if isinstance(runs_attr, list):
                    for run in runs_attr:
                        run_size = getattr(run, "font_size_pt", None)
                        if run_size is not None:
                            run.font_size_pt = scale_font(float(run_size), page_index)
                        run_spacing = getattr(run, "char_spacing_pt", None)
                        if run_spacing is not None:
                            run.char_spacing_pt = round(
                                _clamp(float(run_spacing) * sx, -20.0, 200.0), 2
                            )
            for shape in page.shapes:
                scale_rect(shape.rect)
                shape.font_size_pt = scale_font(shape.font_size_pt, page_index)
            for line in page.lines:
                _scale_line_in_place(line, sx, sy, limit_w, limit_h)
            for table in page.tables:
                scale_rect(table.rect)
                table.font_size_pt = scale_font(table.font_size_pt, page_index)
                table.header_size_pt = scale_font(table.header_size_pt, page_index)
            for image in page.images:
                scale_rect(image.rect)
            for chart in page.charts:
                scale_rect(chart.rect)
        bp.width_in = target_w
        bp.height_in = target_h
        canvas_report = {
            "mode": mode,
            "width_in": round(target_w, 4),
            "height_in": round(target_h, 4),
            "source_width_px": None,
            "source_height_px": None,
            "px_per_inch": None,
            "pt_per_px": None,
            "source_width_in": round(source_w, 4),
            "source_height_in": round(source_h, 4),
            "units": bp.units,
        }
        warnings_extra.append(
            f"已按目标画布缩放几何与字号（{source_w:g}×{source_h:g}in → "
            f"{target_w:g}×{target_h:g}in）"
        )
    else:
        canvas_report = {
            "mode": "preserved",
            "width_in": round(source_w, 4),
            "height_in": round(source_h, 4),
            "source_width_px": None,
            "source_height_px": None,
            "px_per_inch": None,
            "pt_per_px": None,
            "units": bp.units,
        }
    if title_override is not None:
        bp.title = title_override
    if author_override is not None:
        bp.author = author_override
    diagnostics: list[_PageDiagnostics] = []
    skipped: list[dict[str, Any]] = []
    for page_index, page in enumerate(bp.pages, start=1):
        diag = _PageDiagnostics(
            page=page_index,
            role=page.role,
            background=page.background,
            shapes=len(page.shapes),
            lines=len(page.lines),
            text_blocks=len(page.text_blocks),
            images=len(page.images),
            clamped_min_font_blocks=per_page_clamped_min[page_index - 1],
            clamped_max_font_blocks=per_page_clamped_max[page_index - 1],
        )
        if not page.notes.strip():
            page.notes = _default_notes(
                page_index,
                page.role,
                len(page.text_blocks),
                len(page.shapes),
                len(page.lines),
                len(page.images),
            )
            diag.notes_synthesized = True
        diag.notes_chars = len(page.notes.strip())
        for block in page.text_blocks:
            block_any = cast(Any, block)
            family = getattr(block_any, "font_family", None) or FONT_FAMILY
            if family not in diag.font_families_used:
                diag.font_families_used.append(family)
            runs_attr = getattr(block_any, "runs", None)
            runs_list = runs_attr if isinstance(runs_attr, list) else []
            if runs_list:
                diag.input_run_blocks += 1
                diag.input_run_segments += len(runs_list)
                for run in runs_list:
                    run_family = getattr(run, "font_family", None)
                    if run_family and run_family not in diag.font_families_used:
                        diag.font_families_used.append(run_family)
                    run_italic = getattr(run, "italic", None)
                    if run_italic is True or (
                        run_italic is None and bool(getattr(block_any, "italic", False))
                    ):
                        diag.italic_runs += 1
                    if getattr(run, "char_spacing_pt", None) not in (None, 0, 0.0):
                        diag.letter_spacing_runs += 1
            else:
                if bool(getattr(block_any, "italic", False)):
                    diag.italic_runs += 1
                if getattr(block_any, "char_spacing_pt", None) not in (None, 0, 0.0):
                    diag.letter_spacing_runs += 1
        diagnostics.append(diag)
    problems = bp.validate()
    if problems:
        raise _fail("invalid_blueprint", "转换后的 NativeDeckBlueprint 校验失败", problems)
    counts = _aggregate_policy_counts(diagnostics)
    font_policy: dict[str, Any] = {
        "min_font_pt": min_value,
        "max_font_pt": max_value,
        "scale_pt_per_px": None,
        "font_scale": round(font_scale, 6),
        "font_family_output": FONT_FAMILY,
        "rich_text_supported": _RICH_TEXT_SUPPORTED,
        **counts,
    }
    warnings = _policy_warnings(counts, min_value, max_value) + warnings_extra
    return _ConversionOutcome(
        blueprint=bp,
        pages=diagnostics,
        warnings=warnings,
        skipped=skipped,
        canvas_report=canvas_report,
        font_policy=font_policy,
    )


def _sha256_file(path: Path) -> str:
    digest = hashlib.sha256()
    with path.open("rb") as handle:
        for chunk in iter(lambda: handle.read(1024 * 1024), b""):
            digest.update(chunk)
    return digest.hexdigest()


def _resolve_image_asset(raw_path: str, base_dir: Path) -> tuple[Path, str]:
    value = raw_path.strip()
    if (
        not value
        or value.startswith("/")
        or value.startswith("\\")
        or value.startswith("~")
        or _DRIVE_RE.match(value)
        or "\x00" in value
    ):
        raise _fail("invalid_image", "图片路径必须是 base_dir 内的相对路径")
    parts = [part for part in value.replace("\\", "/").split("/") if part]
    if not parts or any(part == ".." for part in parts):
        raise _fail("invalid_image", f"图片路径非法：{value}")
    base = base_dir.resolve()
    try:
        candidate = (base / value).resolve()
    except (OSError, ValueError) as exc:
        raise _fail("invalid_image", f"图片路径无效：{value}") from exc
    try:
        candidate.relative_to(base)
    except ValueError as exc:
        raise _fail("invalid_image", f"图片路径越出 base_dir：{value}") from exc
    if not candidate.is_file():
        raise _fail("invalid_image", f"图片文件不存在或不是普通文件：{value}")
    try:
        with Image.open(candidate) as image:
            image_format = (image.format or "").upper()
            image.verify()
    except (OSError, ValueError, UnidentifiedImageError) as exc:
        raise _fail("invalid_image", f"图片无法读取或格式不受支持：{value}") from exc
    ext = _SAFE_IMAGE_FORMATS.get(image_format)
    if ext is None:
        raise _fail(
            "invalid_image",
            f"图片格式不受支持（仅支持 PNG/JPEG/GIF/BMP/TIFF）：{value}",
        )
    return candidate, ext


def _stage_images(
    blueprint: NativeDeckBlueprint,
    *,
    base_dir: Path,
    work_root: Path,
    raster_scales: Mapping[tuple[int, int], float] | None = None,
) -> list[dict[str, Any]]:
    assets_dir = work_root / "assets"
    assets_dir.mkdir(parents=True, exist_ok=True)
    referenced: set[str] = set()
    layers: list[dict[str, Any]] = []
    copied: dict[Path, tuple[str, str]] = {}
    for page_no, page in enumerate(blueprint.pages, start=1):
        for image_index, image in enumerate(page.images):
            resolved, ext = _resolve_image_asset(image.path, base_dir)
            cached = copied.get(resolved)
            if cached is None:
                digest = _sha256_file(resolved)
                name = f"{digest[:16]}.{ext}"
                target = assets_dir / name
                if not target.exists():
                    shutil.copyfile(resolved, target)
                cached = (name, digest)
                copied[resolved] = cached
            name, _digest = cached
            image.path = f"assets/{name}"
            referenced.add(name)
            layer: dict[str, Any] = {
                "page": page_no,
                "index": image_index,
                "path": f"assets/{name}",
                "fit": image.fit,
                "alt": image.alt,
                "rect_in": {
                    "x": image.rect.x,
                    "y": image.rect.y,
                    "w": image.rect.w,
                    "h": image.rect.h,
                },
                "source_ref": image.source_ref,
                "native_editable": False,
            }
            if raster_scales and (page_no, image_index) in raster_scales:
                layer["raster_scale"] = raster_scales[(page_no, image_index)]
            layers.append(layer)
    for path in sorted(assets_dir.rglob("*"), reverse=True):
        if not (path.is_file() or path.is_symlink()):
            continue
        if path.name not in referenced:
            path.unlink()
    return layers


def _html_extraction_unavailable() -> HtmlToNativeError:
    return _fail(
        "html_extraction_not_available",
        "实时 HTML DOM 提取位于 AESTH-005b（Part 2）；Part 1 核心桥接支持 "
        "DOM snapshot JSON 与 NativeDeckBlueprint JSON/对象。请先抽取 snapshot，"
        "或在 Part 2 分支使用 .html 实时提取。",
    )


def _load_source(
    source: Any,
    base_dir: str | Path | None,
) -> tuple[str, Any, Path | None]:
    del base_dir
    if isinstance(source, NativeDeckBlueprint):
        return "blueprint", source, None
    if isinstance(source, Mapping):
        return _classify_mapping(source), source, None
    if isinstance(source, str):
        existing = Path(source)
        if not existing.exists() and "<" in source and ">" in source:
            raise _html_extraction_unavailable()
        path = existing
    elif isinstance(source, Path):
        path = source
    else:
        raise _fail(
            "invalid_input",
            f"不支持的输入类型：{type(source).__name__}（期望 snapshot JSON、"
            "NativeDeckBlueprint JSON 或 mapping）",
        )
    if not path.is_file():
        raise _fail("input_not_found", "输入文件不存在或不是普通文件")
    suffix = path.suffix.lower()
    if suffix in (".html", ".htm"):
        raise _html_extraction_unavailable()
    try:
        text = path.read_text(encoding="utf-8")
    except (OSError, UnicodeDecodeError) as exc:
        raise _fail("input_unreadable", "输入文件无法读取为 UTF-8 文本") from exc
    if suffix == ".json" or text.lstrip().startswith(("{", "[")):
        try:
            payload = json.loads(text)
        except json.JSONDecodeError as exc:
            raise _fail("invalid_json", f"输入 JSON 解析失败：{exc.msg}") from exc
        if not isinstance(payload, Mapping):
            raise _fail("invalid_input", "输入 JSON 根必须是对象")
        return _classify_mapping(payload), payload, path
    lowered = text.lower()
    if any(token in lowered for token in ("<html", "<!doctype html", "<body", "<section")):
        raise _html_extraction_unavailable()
    raise _fail(
        "unrecognized_input",
        "无法识别输入类型（支持 DOM snapshot JSON 或 NativeDeckBlueprint JSON）",
    )


def _resolve_adapter_policy(
    policy: AdapterGatePolicy | Mapping[str, Any] | None,
    min_font_pt: float,
) -> AdapterGatePolicy:
    if policy is None:
        return AdapterGatePolicy(min_font_pt=float(min_font_pt))
    if isinstance(policy, AdapterGatePolicy):
        return policy
    if isinstance(policy, Mapping):
        try:
            return AdapterGatePolicy.from_dict(dict(policy))
        except (TypeError, ValueError) as exc:
            raise _fail("invalid_policy", f"非法 GatePolicy：{exc}") from exc
    raise _fail(
        "invalid_policy",
        f"policy 必须是 GatePolicy、映射或 None，收到 {type(policy).__name__}",
    )


def _sanitize_report_value(value: Any, field: str = "report") -> Any:
    if isinstance(value, str):
        return redact_report_text(value)
    if value is None or isinstance(value, (bool, int)):
        return value
    if isinstance(value, float):
        if not math.isfinite(value):
            raise _fail("invalid_report", f"{field} 必须是有限数")
        return value
    if isinstance(value, (list, tuple)):
        return [
            _sanitize_report_value(item, f"{field}[{index}]")
            for index, item in enumerate(value)
        ]
    if isinstance(value, Mapping):
        cleaned: dict[str, Any] = {}
        for key, item in value.items():
            if not isinstance(key, str):
                raise _fail("invalid_report", f"{field} 键必须是字符串")
            cleaned[redact_report_text(key)] = _sanitize_report_value(
                item, f"{field}.{key}"
            )
        return cleaned
    raise _fail(
        "invalid_report", f"{field} 包含不支持的值类型：{type(value).__name__}"
    )


def _json_text(payload: Any) -> str:
    return json.dumps(payload, ensure_ascii=False, sort_keys=True, indent=2) + "\n"


def _build_conversion_report(
    outcome: _ConversionOutcome,
    *,
    image_layers: list[dict[str, Any]],
    adapter_report: Mapping[str, Any],
    editability: Any,
    source_kind: str,
    output_sha256: str,
) -> dict[str, Any]:
    page_rows = [page.to_report() for page in outcome.pages]
    gate_results = adapter_report.get("gate_results", {})
    gate_results = gate_results if isinstance(gate_results, Mapping) else {}
    static_gate = gate_results.get("static", {})
    ooxml_gate = gate_results.get("ooxml", {})
    semantic_gate = gate_results.get("semantic", {})
    policy_gate = gate_results.get("policy", {})
    static_ok = bool(static_gate.get("ok")) if isinstance(static_gate, Mapping) else False
    ooxml_ok = bool(ooxml_gate.get("ok")) if isinstance(ooxml_gate, Mapping) else False
    semantic_ok = (
        bool(semantic_gate.get("ok")) if isinstance(semantic_gate, Mapping) else False
    )
    policy_ok = bool(policy_gate.get("ok")) if isinstance(policy_gate, Mapping) else False
    adapter_warnings = [
        str(item) for item in adapter_report.get("warnings", []) if isinstance(item, str)
    ]
    warnings: list[str] = []
    for warning_item in [*outcome.warnings, *adapter_warnings]:
        if warning_item not in warnings:
            warnings.append(warning_item)
    skipped: list[dict[str, Any]] = []
    for skip_item in outcome.skipped:
        skipped.append(dict(skip_item))
    adapter_skipped = adapter_report.get("skipped", [])
    if isinstance(adapter_skipped, (list, tuple)):
        for adapter_skip in adapter_skipped:
            if isinstance(adapter_skip, Mapping):
                skipped.append(dict(adapter_skip))
    native_ratio = float(adapter_report.get("native_object_ratio", 0.0) or 0.0)
    editable_text_ratio = float(adapter_report.get("editable_text_ratio", 0.0) or 0.0)
    editable_text_chars = int(adapter_report.get("editable_text_chars", 0) or 0)
    text_editable = bool(editable_text_chars > 0 and editable_text_ratio >= 1.0)
    metrics_keys = (
        "slide_count",
        "native_object_count",
        "total_object_count",
        "native_object_ratio",
        "text_shape_count",
        "table_count",
        "editable_text_chars",
        "editable_text_ratio",
        "picture_count",
        "picture_area_ratio",
        "media_count",
        "notes_page_count",
        "notes_chars",
        "theme_style_refs",
        "external_relationships",
        "font_family",
        "font_runs",
        "fonts_missing_ea_cs",
        "fonts_compliant",
        "min_font_pt",
    )
    metrics = {
        key: adapter_report.get(key)
        for key in metrics_keys
        if key in adapter_report
    }
    totals = {
        "pages": len(outcome.pages),
        "shapes": sum(page.shapes for page in outcome.pages),
        "lines": sum(page.lines for page in outcome.pages),
        "text_blocks": sum(page.text_blocks for page in outcome.pages),
        "images": sum(page.images for page in outcome.pages),
        "native_object_count": adapter_report.get("native_object_count", 0),
        "total_object_count": adapter_report.get("total_object_count", 0),
        "native_object_ratio": native_ratio,
        "editable_text_chars": editable_text_chars,
        "editable_text_ratio": editable_text_ratio,
        "text_shape_count": adapter_report.get("text_shape_count", 0),
        "picture_count": adapter_report.get("picture_count", 0),
        "picture_area_ratio": adapter_report.get("picture_area_ratio", 0.0),
        "notes_page_count": adapter_report.get("notes_page_count", 0),
        "notes_chars": adapter_report.get("notes_chars", 0),
        "theme_style_refs": adapter_report.get("theme_style_refs", 0),
        "external_relationships": adapter_report.get("external_relationships", 0),
        "min_font_pt": adapter_report.get("min_font_pt"),
        "output_sha256": output_sha256,
    }
    report: dict[str, Any] = {
        "schema_version": CONVERSION_REPORT_SCHEMA_VERSION,
        "bridge": "html_native",
        "source": {"kind": source_kind},
        "canvas": dict(outcome.canvas_report),
        "font_policy": dict(outcome.font_policy),
        "native_ratio": native_ratio,
        "native_object_count": adapter_report.get("native_object_count", 0),
        "total_object_count": adapter_report.get("total_object_count", 0),
        "text_editable": text_editable,
        "editable_text_ratio": editable_text_ratio,
        "editable_text_chars": editable_text_chars,
        "image_layers": list(image_layers),
        "skipped": skipped,
        "warnings": warnings,
        "pages": page_rows,
        "totals": totals,
        "metrics": metrics,
        "gates": {
            "adapter_policy_ok": policy_ok,
            "static_ok": static_ok,
            "ooxml_ok": ooxml_ok,
            "semantic_ok": semantic_ok,
            "editability_ok": bool(getattr(editability, "ok", False)),
            "editability_mode": getattr(editability, "mode", "design_gate"),
            "editability_issues": list(getattr(editability, "issues", [])),
            "editability_native_object_ratio": getattr(
                editability, "native_object_ratio", None
            ),
            "editability_min_font_pt": getattr(editability, "min_font_pt", None),
        },
        "output_sha256": output_sha256,
    }
    cleaned = _sanitize_report_value(report, "conversion_report")
    assert isinstance(cleaned, dict)
    return cleaned


def _rewrite_adapter_report(report_path: Path) -> dict[str, Any]:
    try:
        payload = json.loads(report_path.read_text(encoding="utf-8"))
    except (OSError, json.JSONDecodeError) as exc:
        raise _fail("adapter_report_error", "无法读取适配器 report.json") from exc
    if not isinstance(payload, dict):
        raise _fail("adapter_report_error", "适配器 report.json 结构非法")
    payload["output_path"] = "deck.pptx"
    payload["editable_map_path"] = "editable_map.json"
    payload["report_path"] = "report.json"
    cleaned = _sanitize_report_value(payload, "adapter_report")
    assert isinstance(cleaned, dict)
    report_path.write_text(_json_text(cleaned), encoding="utf-8")
    return cleaned


def _sanitize_error_detail(text: str) -> str:
    cleaned = redact_report_text(text or "").replace("\r", " ").replace("\n", " ").strip()
    if len(cleaned) > 400:
        cleaned = cleaned[:400] + "..."
    return cleaned or "未知错误"


def _ensure_parent_dirs(parent: Path) -> list[Path]:
    missing: list[Path] = []
    cur = parent
    while not cur.exists():
        missing.append(cur)
        if cur.parent == cur:
            break
        cur = cur.parent
    if parent.exists() and not parent.is_dir():
        raise _fail("output_error", "输出父路径不是目录")
    created: list[Path] = []
    try:
        for directory in reversed(missing):
            try:
                directory.mkdir()
            except FileExistsError:
                if not directory.is_dir():
                    raise
                continue
            created.append(directory)
        if not parent.is_dir():
            raise OSError(errno.ENOTDIR, "parent is not a directory")
    except OSError as exc:
        for directory in reversed(created):
            try:
                directory.rmdir()
            except OSError:
                break
        raise _fail("output_error", "无法创建输出父目录") from exc
    return created


def _cleanup_empty_dirs(directories: Sequence[Path]) -> None:
    for directory in reversed(list(directories)):
        try:
            directory.rmdir()
        except OSError:
            break

def _validate_output_target(out_path: Path) -> bool:
    if str(out_path) == "" or out_path.name in ("", ".", ".."):
        raise _fail("invalid_output", "输出路径非法")
    if out_path.name.lower() == ".pptx":
        raise _fail("invalid_output", "输出文件名非法（缺少文件名主体）")
    if out_path == Path(out_path.anchor):
        raise _fail("invalid_output", "输出路径不能是根目录")
    try:
        if out_path.is_symlink() or out_path.exists():
            raise _fail("output_exists", "输出目标已存在，拒绝覆盖")
    except OSError as exc:
        raise _fail("output_error", "无法检查输出目标") from exc
    parent = out_path.parent
    if parent.exists() and not parent.is_dir():
        raise _fail("output_error", "输出父路径不是目录")
    return out_path.suffix.lower() == ".pptx"


def _load_renameat2() -> Any:
    global _RENAMEAT2
    if _RENAMEAT2 is not None:
        return _RENAMEAT2
    if not sys.platform.startswith("linux"):
        _RENAMEAT2 = False
        return False
    try:
        libc = ctypes.CDLL(None, use_errno=True)
        fn = libc.renameat2
        fn.argtypes = [
            ctypes.c_int,
            ctypes.c_char_p,
            ctypes.c_int,
            ctypes.c_char_p,
            ctypes.c_uint,
        ]
        fn.restype = ctypes.c_int
        _RENAMEAT2 = fn
    except Exception:
        _RENAMEAT2 = False
    return _RENAMEAT2


def _rename_noreplace(src: Path, dst: Path) -> None:
    fn = _load_renameat2()
    if fn:
        rc = fn(
            _AT_FDCWD,
            os.fsencode(str(src)),
            _AT_FDCWD,
            os.fsencode(str(dst)),
            _RENAME_NOREPLACE,
        )
        if rc == 0:
            return
        err = ctypes.get_errno()
        if err == errno.EEXIST:
            raise _fail("output_exists", "输出目标已存在，拒绝覆盖")
        if err not in (errno.ENOSYS, errno.EINVAL, errno.EOPNOTSUPP):
            raise _fail("output_error", f"输出原子发布失败：{os.strerror(err)}")
    try:
        os.mkdir(dst)
    except FileExistsError as exc:
        raise _fail("output_exists", "输出目标已存在，拒绝覆盖") from exc
    except OSError as exc:
        raise _fail("output_error", "无法创建输出目录") from exc
    moved: list[Path] = []
    try:
        for child in sorted(src.iterdir()):
            target = dst / child.name
            os.replace(child, target)
            moved.append(target)
        src.rmdir()
    except BaseException:
        for target in moved:
            try:
                os.replace(target, src / target.name)
            except OSError:
                pass
        try:
            dst.rmdir()
        except OSError:
            pass
        raise


def _commit_file_noreplace(src: Path, dst: Path) -> None:
    tmp_fd, tmp_name = tempfile.mkstemp(
        prefix=f".{dst.name}.", suffix=".tmp", dir=str(dst.parent)
    )
    os.close(tmp_fd)
    tmp_path = Path(tmp_name)
    try:
        shutil.copyfile(src, tmp_path)
        os.chmod(tmp_path, 0o644)
        try:
            os.link(tmp_path, dst)
        except FileExistsError as exc:
            raise _fail("output_exists", "输出文件已存在，拒绝覆盖") from exc
        except OSError as exc:
            if exc.errno not in (errno.EPERM, errno.EOPNOTSUPP, errno.EXDEV):
                raise _fail(
                    "output_error",
                    f"输出文件发布失败：{os.strerror(exc.errno or 0)}",
                ) from exc
            try:
                fd = os.open(dst, os.O_WRONLY | os.O_CREAT | os.O_EXCL, 0o644)
            except FileExistsError as exc2:
                raise _fail("output_exists", "输出文件已存在，拒绝覆盖") from exc2
            try:
                with os.fdopen(fd, "wb") as out_handle, tmp_path.open("rb") as in_handle:
                    shutil.copyfileobj(in_handle, out_handle)
            except BaseException:
                try:
                    dst.unlink()
                except OSError:
                    pass
                raise
    finally:
        try:
            tmp_path.unlink()
        except OSError:
            pass


def _parse_blueprint_payload(payload: Any) -> NativeDeckBlueprint:
    try:
        return NativeDeckBlueprint.from_dict(payload)
    except (BlueprintValidationError, AdapterInputError, ValueError) as exc:
        raise _fail(
            "invalid_blueprint",
            f"输入 NativeDeckBlueprint 校验失败：{redact_report_text(str(exc))}",
        ) from exc


def _clean_adapter_report_for_memory(
    adapter_report: Mapping[str, Any] | None, output_name: str
) -> dict[str, Any] | None:
    if adapter_report is None:
        return None
    cleaned_input = dict(adapter_report)
    cleaned_input["output_path"] = output_name
    cleaned_input["editable_map_path"] = None
    cleaned_input["report_path"] = None
    cleaned = _sanitize_report_value(cleaned_input, "adapter_report")
    assert isinstance(cleaned, dict)
    return cleaned


def convert_html_to_native(
    source: str | Path | Mapping[str, Any] | NativeDeckBlueprint,
    out: str | Path,
    *,
    canvas: Any | None = None,
    title: str | None = None,
    author: str | None = None,
    min_font_pt: float = DEFAULT_MIN_FONT_PT,
    max_font_pt: float = DEFAULT_MAX_FONT_PT,
    policy: AdapterGatePolicy | Mapping[str, Any] | None = None,
    base_dir: str | Path | None = None,
) -> HtmlNativeResult:
    """Convert an HTML deck / DOM snapshot / NativeDeckBlueprint to native PPTX.

    ``out`` may be a directory (full package: ``deck.pptx``, ``editable_map.json``,
    ``report.json``, ``blueprint.json``, ``conversion_report.json`` and optional
    ``assets/``) or a ``.pptx`` file path (single-file atomic output; report is
    returned in memory). Existing targets are never overwritten. Output is
    published atomically after all gates pass.
    """
    out_path = Path(out)
    is_file_target = _validate_output_target(out_path)
    title_override = _optional_override(title, "title")
    author_override = _optional_override(author, "author", allow_empty=True)
    min_value, max_value = _validate_font_bounds(min_font_pt, max_font_pt)
    adapter_policy = _resolve_adapter_policy(policy, min_value)
    allowed_families, fallback_family = _policy_font_settings(adapter_policy)
    source_kind, payload, source_path = _load_source(source, base_dir)
    if base_dir is not None:
        base_dir_path = Path(base_dir)
    elif source_path is not None:
        base_dir_path = source_path.parent
    else:
        base_dir_path = Path.cwd()
    outcome: _ConversionOutcome | None = None
    if source_kind == "snapshot":
        outcome = _snapshot_to_outcome(
            payload,
            canvas=canvas,
            title=title_override,
            author=author_override,
            min_font_pt=min_value,
            max_font_pt=max_value,
            allowed_families=allowed_families,
            fallback_family=fallback_family,
        )
    elif source_kind == "blueprint":
        source_bp = (
            payload
            if isinstance(payload, NativeDeckBlueprint)
            else _parse_blueprint_payload(payload)
        )
        outcome = _blueprint_to_outcome(
            source_bp,
            canvas=canvas,
            title=title_override,
            author=author_override,
            min_font_pt=min_value,
            max_font_pt=max_value,
        )
    parent = out_path.parent
    missing_parents: list[Path] = []
    stage_root: Path | None = None
    succeeded = False
    try:
        missing_parents = _ensure_parent_dirs(parent)
        try:
            stage_root = Path(
                tempfile.mkdtemp(prefix=".pptforge-html-", dir=str(parent))
            )
        except OSError as exc:
            raise _fail("output_error", "无法创建输出临时目录") from exc
        work_root = stage_root / "work"
        assets_dir = work_root / "assets"
        pkg_dir = stage_root / "pkg"
        assets_dir.mkdir(parents=True, exist_ok=True)
        assert outcome is not None
        image_base = base_dir_path
        source_report_kind = source_kind
        image_layers = _stage_images(
            outcome.blueprint,
            base_dir=image_base,
            work_root=work_root,
            raster_scales=outcome.raster_scales,
        )
        adapter = SlideForgeNativeAdapter()
        try:
            adapter_output = adapter.build(
                outcome.blueprint,
                pkg_dir,
                base_dir=work_root,
                policy=adapter_policy,
            )
        except AdapterQualityError as exc:
            quality_issues = [redact_report_text(str(item)) for item in exc.issues]
            raise _fail(
                "quality_gate_failed",
                f"SlideForge 适配器质量门未通过：{redact_report_text(str(exc))}",
                quality_issues,
            ) from exc
        except (BlueprintValidationError, AdapterInputError) as exc:
            raise _fail(
                "invalid_blueprint",
                f"SlideForge 适配器拒绝蓝图：{redact_report_text(str(exc))}",
            ) from exc
        except AdapterOutputError as exc:
            raise _fail(
                "output_error",
                f"SlideForge 适配器拒绝输出目录：{redact_report_text(str(exc))}",
            ) from exc
        except Exception as exc:
            raise _fail(
                "adapter_failed",
                f"SlideForge 适配器构建失败：{_sanitize_error_detail(str(exc))}",
            ) from exc
        if not adapter_output.success:
            report_obj = adapter_output.report
            gate_results: Mapping[str, Any] = {}
            error_text = ""
            if report_obj is not None:
                raw_gates = report_obj.gate_results
                if isinstance(raw_gates, Mapping):
                    gate_results = raw_gates
                if report_obj.error:
                    error_text = redact_report_text(str(report_obj.error))
            issues: list[str] = []

            def collect_gate_issues(gate: Any) -> None:
                if not isinstance(gate, Mapping):
                    return
                raw_issues = gate.get("issues", [])
                if isinstance(raw_issues, Sequence) and not isinstance(
                    raw_issues, (str, bytes, bytearray)
                ):
                    for item in raw_issues:
                        cleaned = redact_report_text(str(item))
                        if cleaned not in issues:
                            issues.append(cleaned)

            failed_quality: list[str] = []
            for gate_name in ("static", "ooxml", "semantic"):
                gate = gate_results.get(gate_name)
                if isinstance(gate, Mapping) and not bool(gate.get("ok", True)):
                    failed_quality.append(gate_name)
                    collect_gate_issues(gate)
            policy_result = gate_results.get("policy")
            policy_failed = isinstance(policy_result, Mapping) and not bool(
                policy_result.get("ok", True)
            )
            if policy_failed:
                collect_gate_issues(policy_result)
            if failed_quality:
                if not issues and error_text:
                    issues = [error_text]
                raise _fail(
                    "quality_gate_failed",
                    "SlideForge 适配器质量门未通过（"
                    + "/".join(failed_quality)
                    + "）",
                    issues,
                )
            if policy_failed:
                if not issues and error_text:
                    issues = [error_text]
                raise _fail(
                    "policy_failed", "SlideForge 适配器策略门未通过", issues
                )
            if error_text:
                issues = [error_text]
            raise _fail(
                "adapter_failed", "SlideForge 适配器未成功完成", issues
            )
        staged_pptx = pkg_dir / "deck.pptx"
        if not staged_pptx.is_file():
            raise _fail("adapter_failed", "适配器未生成 deck.pptx")
        adapter_report: dict[str, Any] | None = None
        if adapter_output.report is not None:
            adapter_report = dict(adapter_output.report.to_dict())
        if adapter_report is None:
            try:
                loaded = json.loads(
                    (pkg_dir / "report.json").read_text(encoding="utf-8")
                )
            except (OSError, json.JSONDecodeError) as exc:
                raise _fail("adapter_report_error", "无法读取适配器 report.json") from exc
            if not isinstance(loaded, Mapping):
                raise _fail("adapter_report_error", "适配器 report.json 结构非法")
            adapter_report = dict(loaded)
        if _editability_policy_can_represent(adapter_policy):
            try:
                editability_policy = _editability_policy_from_adapter(adapter_policy)
                editability: Any = evaluate_editability(
                    staged_pptx, policy=editability_policy
                )
            except Exception as exc:
                raise _fail(
                    "editability_gate_failed",
                    f"可编辑语义门执行失败：{_sanitize_error_detail(str(exc))}",
                ) from exc
        else:
            editability = _editability_from_adapter_report(adapter_report)
        if not editability.ok:
            issues = [redact_report_text(str(item)) for item in editability.issues]
            raise _fail("editability_gate_failed", "可编辑语义门未通过", issues)
        output_sha = _sha256_file(staged_pptx)
        conversion_report = _build_conversion_report(
            outcome,
            image_layers=image_layers,
            adapter_report=adapter_report,
            editability=editability,
            source_kind=source_report_kind,
            output_sha256=output_sha,
        )
        if is_file_target:
            _commit_file_noreplace(staged_pptx, out_path)
            succeeded = True
            return HtmlNativeResult(
                blueprint=outcome.blueprint,
                report=conversion_report,
                pptx_path=out_path,
                adapter_report=_clean_adapter_report_for_memory(
                    adapter_report, out_path.name
                ),
            )
        if any(assets_dir.iterdir()):
            shutil.move(str(assets_dir), str(pkg_dir / "assets"))
        (pkg_dir / "blueprint.json").write_text(
            outcome.blueprint.to_json(), encoding="utf-8"
        )
        (pkg_dir / "conversion_report.json").write_text(
            _json_text(conversion_report), encoding="utf-8"
        )
        cleaned_report = _rewrite_adapter_report(pkg_dir / "report.json")
        _rename_noreplace(pkg_dir, out_path)
        succeeded = True
        return HtmlNativeResult(
            blueprint=outcome.blueprint,
            report=conversion_report,
            pptx_path=out_path / "deck.pptx",
            out_dir=out_path,
            editable_map_path=out_path / "editable_map.json",
            adapter_report_path=out_path / "report.json",
            conversion_report_path=out_path / "conversion_report.json",
            blueprint_path=out_path / "blueprint.json",
            adapter_report=cleaned_report,
        )
    except HtmlToNativeError:
        raise
    except OSError as exc:
        raise _fail(
            "output_error", f"写入输出失败：{_sanitize_error_detail(str(exc))}"
        ) from exc
    finally:
        if stage_root is not None:
            shutil.rmtree(stage_root, ignore_errors=True)
        if not succeeded:
            _cleanup_empty_dirs(missing_parents)


__all__ = [
    "CANVAS_STANDARD_IN",
    "CANVAS_WIDE_IN",
    "CONVERSION_REPORT_SCHEMA_VERSION",
    "DEFAULT_CANVAS",
    "DEFAULT_MAX_FONT_PT",
    "DEFAULT_MIN_FONT_PT",
    "SNAPSHOT_SCHEMA_VERSION",
    "CanvasSpec",
    "HtmlNativeResult",
    "HtmlToNativeError",
    "convert_html_to_native",
    "snapshot_to_blueprint",
]
