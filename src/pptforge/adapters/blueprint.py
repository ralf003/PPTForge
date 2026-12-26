"""Deterministic native slide blueprint consumed by native adapters.

The blueprint is a pure semantic/geometry description of a deck: background,
optional title/subtitle, text blocks, native shapes, lines, local images,
native tables, charts, and speaker notes. Geometry is expressed either in
0-1 normalized canvas coordinates (``units="normalized"``) or in inches
(``units="inches"``); no randomness, timestamps, or implicit content-driven
layout jitter is involved.

All models support strict ``to_dict()`` / ``from_dict()`` JSON conversion and
explicit validation returning human-readable problems (Chinese, matching the
rest of PPTForge). Adapters raise :class:`BlueprintValidationError` (a
``ValueError``) when validation fails.
"""

from __future__ import annotations

import json
import math
import re
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any, Literal

from pptforge.adapters._serde import jsonable
from pptforge.adapters.errors import BlueprintValidationError
from pptforge.models import ROLES
from pptforge.theme import DEFAULT_THEME, SLIDE_HEIGHT_IN, SLIDE_WIDTH_IN

_EPS = 1e-6
_COLOR_RE = re.compile(r"^#?[0-9A-Fa-f]{6}$")
_UNITS = ("normalized", "inches")
_ALIGNS = ("left", "center", "right")
_VALIGNS = ("top", "middle", "bottom")
_SHAPE_KINDS = ("rect", "rounded_rect", "pill", "circle")
_FITS = ("contain", "stretch", "cover")
_CHART_KINDS = ("column", "bar", "line", "pie")
_MIN_FONT_PT = float(DEFAULT_THEME.layout.min_font_pt)
_MAX_FONT_PT = 200.0
_MIN_CHAR_SPACING_PT = -20.0
_MAX_CHAR_SPACING_PT = 200.0

_PALETTE = DEFAULT_THEME.palette
_SCALE = DEFAULT_THEME.scale
_DEFAULT_TITLE_PT = float(_SCALE.page_title)
_DEFAULT_BODY_PT = float(_SCALE.body)
_DEFAULT_CAPTION_PT = float(_SCALE.caption)
_DEFAULT_HEADER_PT = float(_SCALE.section_label)


def _hex(value: str) -> str:
    return "#" + value.strip().lstrip("#").upper()


_DEFAULT_BG = _hex(_PALETTE.bg)
_DEFAULT_INK = _hex(_PALETTE.ink)
_DEFAULT_DARK = _hex(_PALETTE.dark)
_DEFAULT_MUTE = _hex(_PALETTE.mute)
_DEFAULT_WHITE = _hex(_PALETTE.white)
_DEFAULT_BLUE = _hex(_PALETTE.blue)


def _is_number(value: Any) -> bool:
    return isinstance(value, (int, float)) and not isinstance(value, bool)


def _check_number(
    problems: list[str],
    value: Any,
    context: str,
    *,
    minimum: float | None = None,
    maximum: float | None = None,
) -> bool:
    if not _is_number(value):
        problems.append(f"{context} 必须是数值")
        return False
    number = float(value)
    if not math.isfinite(number):
        problems.append(f"{context} 必须为有限数")
        return False
    if minimum is not None and number < minimum:
        problems.append(f"{context} 不能小于 {minimum:g}，收到 {number:g}")
        return False
    if maximum is not None and number > maximum:
        problems.append(f"{context} 不能大于 {maximum:g}，收到 {number:g}")
        return False
    return True


def _check_color(
    problems: list[str],
    value: Any,
    context: str,
    *,
    allow_none: bool = False,
) -> None:
    if value is None and allow_none:
        return
    if not isinstance(value, str) or not _COLOR_RE.match(value.strip()):
        problems.append(f"{context} 不是合法 #RRGGBB 颜色：{value!r}")


def _check_bool(problems: list[str], value: Any, context: str) -> None:
    if not isinstance(value, bool):
        problems.append(f"{context} 必须是布尔值")


def _check_font_size(problems: list[str], value: Any, context: str) -> None:
    if not _is_number(value):
        problems.append(f"{context} 必须是数值")
        return
    number = float(value)
    if not math.isfinite(number):
        problems.append(f"{context} 必须为有限数")
        return
    if number < _MIN_FONT_PT:
        problems.append(f"{context} 字号 {number:g}pt 低于投影级下限 {_MIN_FONT_PT:g}pt")
    elif number > _MAX_FONT_PT:
        problems.append(f"{context} 字号 {number:g}pt 超出上限 {_MAX_FONT_PT:g}pt")


def _check_rect(
    problems: list[str],
    rect: Any,
    width_in: float,
    height_in: float,
    units: str,
    context: str,
) -> None:
    if not isinstance(rect, NativeRect):
        problems.append(f"{context} 必须是 NativeRect")
        return
    fields_ok = True
    for name in ("x", "y", "w", "h"):
        value = getattr(rect, name)
        if not _is_number(value):
            problems.append(f"{context}.{name} 必须是数值")
            fields_ok = False
        elif not math.isfinite(float(value)):
            problems.append(f"{context}.{name} 必须为有限数")
            fields_ok = False
    if not fields_ok:
        return
    if float(rect.w) <= 0:
        problems.append(f"{context}.w 必须大于 0")
    if float(rect.h) <= 0:
        problems.append(f"{context}.h 必须大于 0")
    limit_w = 1.0 if units == "normalized" else float(width_in)
    limit_h = 1.0 if units == "normalized" else float(height_in)
    if (
        float(rect.x) < -_EPS
        or float(rect.y) < -_EPS
        or float(rect.x) + float(rect.w) > limit_w + _EPS
        or float(rect.y) + float(rect.h) > limit_h + _EPS
    ):
        problems.append(
            f"{context} 越界：({float(rect.x):g},{float(rect.y):g},"
            f"{float(rect.w):g},{float(rect.h):g}) 超出画布 "
            f"{limit_w:g}×{limit_h:g}（units={units}）"
        )


def _check_point(
    problems: list[str],
    x: Any,
    y: Any,
    width_in: float,
    height_in: float,
    units: str,
    context: str,
) -> bool:
    ok = True
    for name, value in (("x", x), ("y", y)):
        if not _is_number(value):
            problems.append(f"{context}.{name} 必须是数值")
            ok = False
        elif not math.isfinite(float(value)):
            problems.append(f"{context}.{name} 必须为有限数")
            ok = False
    if not ok:
        return False
    limit_w = 1.0 if units == "normalized" else float(width_in)
    limit_h = 1.0 if units == "normalized" else float(height_in)
    if (
        float(x) < -_EPS
        or float(y) < -_EPS
        or float(x) > limit_w + _EPS
        or float(y) > limit_h + _EPS
    ):
        problems.append(
            f"{context} 端点 ({float(x):g},{float(y):g}) 越界：画布 "
            f"{limit_w:g}×{limit_h:g}（units={units}）"
        )
        return False
    return True


def _check_text_style(
    problems: list[str],
    *,
    size: Any,
    color: Any,
    align: Any,
    valign: Any,
    line_spacing: Any,
    context: str,
    check_line_spacing: bool = True,
) -> None:
    _check_font_size(problems, size, f"{context}.font_size_pt")
    _check_color(problems, color, f"{context}.color")
    if align not in _ALIGNS:
        problems.append(f"{context}.align 必须是 {_ALIGNS} 之一，收到 {align!r}")
    if valign not in _VALIGNS:
        problems.append(f"{context}.valign 必须是 {_VALIGNS} 之一，收到 {valign!r}")
    if check_line_spacing:
        _check_number(
            problems,
            line_spacing,
            f"{context}.line_spacing",
            minimum=0.5,
            maximum=3.0,
        )


def _check_source_ref(problems: list[str], value: Any, context: str) -> None:
    if value is None:
        return
    if not isinstance(value, str) or not value.strip():
        problems.append(f"{context}.source_ref 必须是非空字符串或 null")


def _check_font_family(problems: list[str], value: Any, context: str) -> None:
    if value is None:
        return
    if not isinstance(value, str) or not value.strip():
        problems.append(f"{context} 必须是非空字符串或 null")
        return
    if value != value.strip():
        problems.append(f"{context} 字体名不能包含首尾空白")
        return
    if len(value) > 200 or any(
        ord(ch) < 0x20 or ord(ch) == 0x7F for ch in value
    ):
        problems.append(f"{context} 字体名不合法（含控制字符或过长）")


def _check_optional_bool(problems: list[str], value: Any, context: str) -> None:
    if value is not None and not isinstance(value, bool):
        problems.append(f"{context} 必须是布尔值或 null")


def _check_char_spacing(problems: list[str], value: Any, context: str) -> None:
    if value is None:
        return
    _check_number(
        problems,
        value,
        context,
        minimum=_MIN_CHAR_SPACING_PT,
        maximum=_MAX_CHAR_SPACING_PT,
    )


def _validate_text_runs(
    problems: list[str],
    *,
    text: Any,
    runs: Any,
    context: str,
) -> None:
    if not isinstance(runs, list):
        problems.append(f"{context}.runs 必须是数组")
        return
    if not runs:
        return
    if not isinstance(text, str) or not text:
        problems.append(f"{context}.runs 需要非空 text 作为拼接文本")
    pieces: list[str] = []
    for index, run in enumerate(runs):
        run_context = f"{context}.runs[{index}]"
        if not isinstance(run, NativeTextRun):
            problems.append(f"{run_context} 必须是 NativeTextRun")
            continue
        problems.extend(run.validate(run_context))
        pieces.append(run.text if isinstance(run.text, str) else "")
    if isinstance(text, str) and text and "".join(pieces) != text:
        problems.append(f"{context}.runs 拼接文本与 text 不一致")


# ---------------------------------------------------------------------------
# Parsing helpers (strict JSON dict -> dataclass, explicit ValueError)
# ---------------------------------------------------------------------------


def _require_mapping(data: Any, context: str) -> dict[str, Any]:
    if not isinstance(data, dict) or not all(isinstance(key, str) for key in data):
        raise BlueprintValidationError(f"{context} 必须是 JSON 对象")
    return data


def _reject_unknown(mapping: dict[str, Any], allowed: set[str], context: str) -> None:
    unknown = sorted(set(mapping) - allowed)
    if unknown:
        raise BlueprintValidationError(
            f"{context} 存在未知字段：{', '.join(unknown)}"
        )


def _required(mapping: dict[str, Any], key: str, context: str) -> Any:
    if key not in mapping:
        raise BlueprintValidationError(f"{context} 缺少必填字段 {key!r}")
    return mapping[key]


def _as_str(value: Any, context: str, *, allow_empty: bool = False) -> str:
    if not isinstance(value, str):
        raise BlueprintValidationError(f"{context} 必须是字符串")
    if not allow_empty and not value.strip():
        raise BlueprintValidationError(f"{context} 不能为空白")
    return value


def _as_opt_str(value: Any, context: str, *, allow_empty: bool = False) -> str | None:
    if value is None:
        return None
    return _as_str(value, context, allow_empty=allow_empty)


def _as_number(value: Any, context: str) -> float:
    if not _is_number(value):
        raise BlueprintValidationError(f"{context} 必须是数值")
    number = float(value)
    if not math.isfinite(number):
        raise BlueprintValidationError(f"{context} 必须为有限数")
    return number


def _as_bool(value: Any, context: str) -> bool:
    if not isinstance(value, bool):
        raise BlueprintValidationError(f"{context} 必须是布尔值")
    return value


def _as_color(value: Any, context: str, *, allow_none: bool = False) -> str | None:
    if value is None and allow_none:
        return None
    if not isinstance(value, str) or not _COLOR_RE.match(value.strip()):
        raise BlueprintValidationError(f"{context} 不是合法 #RRGGBB 颜色：{value!r}")
    raw = value.strip().lstrip("#").upper()
    return "#" + raw


def _as_list(value: Any, context: str) -> list[Any]:
    if not isinstance(value, list):
        raise BlueprintValidationError(f"{context} 必须是数组")
    return value


def _as_str_list(value: Any, context: str) -> list[str]:
    items = _as_list(value, context)
    result: list[str] = []
    for index, item in enumerate(items):
        if isinstance(item, (str, int, float, bool)):
            result.append(str(item))
        else:
            raise BlueprintValidationError(f"{context}[{index}] 必须是标量字符串")
    return result


def _opt_number(
    mapping: dict[str, Any], key: str, context: str, default: float | None
) -> float | None:
    if key not in mapping or mapping[key] is None:
        return default
    return _as_number(mapping[key], f"{context}.{key}")


# ---------------------------------------------------------------------------
# Geometry
# ---------------------------------------------------------------------------


@dataclass
class NativeRect:
    """Rectangle in blueprint coordinate space (normalized 0-1 or inches)."""

    x: float
    y: float
    w: float
    h: float

    def to_inches(
        self,
        width_in: float = SLIDE_WIDTH_IN,
        height_in: float = SLIDE_HEIGHT_IN,
        units: str = "normalized",
    ) -> tuple[float, float, float, float]:
        if units == "inches":
            return (float(self.x), float(self.y), float(self.w), float(self.h))
        return (
            float(self.x) * float(width_in),
            float(self.y) * float(height_in),
            float(self.w) * float(width_in),
            float(self.h) * float(height_in),
        )

    def validate(
        self,
        width_in: float = SLIDE_WIDTH_IN,
        height_in: float = SLIDE_HEIGHT_IN,
        units: str = "normalized",
        context: str = "rect",
    ) -> list[str]:
        problems: list[str] = []
        _check_rect(problems, self, width_in, height_in, units, context)
        return problems

    def to_dict(self) -> dict[str, Any]:
        return jsonable(self)

    @classmethod
    def from_dict(cls, data: Any, context: str = "rect") -> NativeRect:
        mapping = _require_mapping(data, context)
        _reject_unknown(mapping, {"x", "y", "w", "h", "width", "height"}, context)
        x = _as_number(_required(mapping, "x", context), f"{context}.x")
        y = _as_number(_required(mapping, "y", context), f"{context}.y")
        w = _rect_dimension(mapping, "w", "width", context)
        h = _rect_dimension(mapping, "h", "height", context)
        return cls(x=x, y=y, w=w, h=h)


def _rect_dimension(
    mapping: dict[str, Any], short: str, long: str, context: str
) -> float:
    has_short = short in mapping
    has_long = long in mapping
    if has_short and has_long:
        raise BlueprintValidationError(
            f"{context} 同时提供了 {short!r} 与 {long!r}，只能保留一个"
        )
    key = short if has_short else long
    if key not in mapping:
        raise BlueprintValidationError(f"{context} 缺少必填字段 {short!r}")
    return _as_number(mapping[key], f"{context}.{key}")


@dataclass
class NativeGradientStop:
    position: float
    color: str

    def validate(self, context: str = "") -> list[str]:
        prefix = f"{context}." if context else ""
        problems: list[str] = []
        _check_number(problems, self.position, f"{prefix}position", minimum=0.0, maximum=1.0)
        _check_color(problems, self.color, f"{prefix}color")
        return problems

    def to_dict(self) -> dict[str, Any]:
        return jsonable(self)

    @classmethod
    def from_dict(cls, data: Any, context: str = "gradient_stop") -> NativeGradientStop:
        mapping = _require_mapping(data, context)
        _reject_unknown(mapping, {"position", "color"}, context)
        return cls(
            position=_as_number(
                _required(mapping, "position", context), f"{context}.position"
            ),
            color=_as_color(
                _required(mapping, "color", context), f"{context}.color"
            )
            or "",
        )


# ---------------------------------------------------------------------------
# Elements
# ---------------------------------------------------------------------------


@dataclass
class NativeTextRun:
    """One inline text run with optional style overrides.

    ``None`` style values inherit from the owning text block/shape style; the
    defaults keep older blueprints without ``runs`` byte-for-byte equivalent.
    """

    text: str
    bold: bool | None = None
    italic: bool | None = None
    color: str | None = None
    font_family: str | None = None
    font_size_pt: float | None = None
    char_spacing_pt: float | None = None

    def validate(self, context: str = "run") -> list[str]:
        problems: list[str] = []
        if not isinstance(self.text, str) or not self.text:
            problems.append(f"{context}.text 必须是非空字符串")
        _check_optional_bool(problems, self.bold, f"{context}.bold")
        _check_optional_bool(problems, self.italic, f"{context}.italic")
        _check_color(problems, self.color, f"{context}.color", allow_none=True)
        _check_font_family(problems, self.font_family, f"{context}.font_family")
        if self.font_size_pt is not None:
            _check_font_size(problems, self.font_size_pt, f"{context}.font_size_pt")
        _check_char_spacing(
            problems, self.char_spacing_pt, f"{context}.char_spacing_pt"
        )
        return problems

    def to_dict(self) -> dict[str, Any]:
        return jsonable(self)

    @classmethod
    def from_dict(cls, data: Any, context: str = "run") -> NativeTextRun:
        mapping = _require_mapping(data, context)
        _reject_unknown(
            mapping,
            {
                "text",
                "bold",
                "italic",
                "color",
                "font_family",
                "font_size_pt",
                "char_spacing_pt",
            },
            context,
        )
        bold_raw = mapping.get("bold")
        italic_raw = mapping.get("italic")
        return cls(
            text=_as_str(_required(mapping, "text", context), f"{context}.text"),
            bold=None if bold_raw is None else _as_bool(bold_raw, f"{context}.bold"),
            italic=(
                None
                if italic_raw is None
                else _as_bool(italic_raw, f"{context}.italic")
            ),
            color=_as_color(
                mapping.get("color"), f"{context}.color", allow_none=True
            ),
            font_family=_as_opt_str(
                mapping.get("font_family"), f"{context}.font_family"
            ),
            font_size_pt=_opt_number(mapping, "font_size_pt", context, None),
            char_spacing_pt=_opt_number(mapping, "char_spacing_pt", context, None),
        )


def _parse_runs(mapping: dict[str, Any], context: str) -> list[NativeTextRun]:
    raw_runs = mapping.get("runs", [])
    return [
        NativeTextRun.from_dict(item, f"{context}.runs[{index}]")
        for index, item in enumerate(_as_list(raw_runs, f"{context}.runs"))
    ]


@dataclass
class NativeTextBlock:
    text: str
    rect: NativeRect
    source_ref: str | None = None
    font_size_pt: float = _DEFAULT_BODY_PT
    color: str = _DEFAULT_INK
    bold: bool = False
    align: Literal["left", "center", "right"] = "left"
    valign: Literal["top", "middle", "bottom"] = "top"
    line_spacing: float = 1.2
    font_family: str | None = None
    italic: bool = False
    runs: list[NativeTextRun] = field(default_factory=list)
    char_spacing_pt: float | None = None

    def validate(
        self,
        width_in: float = SLIDE_WIDTH_IN,
        height_in: float = SLIDE_HEIGHT_IN,
        units: str = "normalized",
        context: str = "text_block",
    ) -> list[str]:
        problems: list[str] = []
        if not isinstance(self.text, str) or not self.text.strip():
            problems.append(f"{context}.text 不能为空")
        _check_rect(problems, self.rect, width_in, height_in, units, f"{context}.rect")
        _check_source_ref(problems, self.source_ref, context)
        _check_text_style(
            problems,
            size=self.font_size_pt,
            color=self.color,
            align=self.align,
            valign=self.valign,
            line_spacing=self.line_spacing,
            context=context,
        )
        _check_bool(problems, self.bold, f"{context}.bold")
        _check_font_family(problems, self.font_family, f"{context}.font_family")
        _check_bool(problems, self.italic, f"{context}.italic")
        _check_char_spacing(
            problems, self.char_spacing_pt, f"{context}.char_spacing_pt"
        )
        _validate_text_runs(
            problems, text=self.text, runs=self.runs, context=context
        )
        return problems

    def to_dict(self) -> dict[str, Any]:
        return jsonable(self)

    @classmethod
    def from_dict(cls, data: Any, context: str = "text_block") -> NativeTextBlock:
        mapping = _require_mapping(data, context)
        _reject_unknown(
            mapping,
            {
                "text",
                "rect",
                "source_ref",
                "font_size_pt",
                "color",
                "bold",
                "align",
                "valign",
                "line_spacing",
                "font_family",
                "italic",
                "runs",
                "char_spacing_pt",
            },
            context,
        )
        return cls(
            text=_as_str(_required(mapping, "text", context), f"{context}.text"),
            rect=NativeRect.from_dict(
                _required(mapping, "rect", context), f"{context}.rect"
            ),
            source_ref=_as_opt_str(
                mapping.get("source_ref"), f"{context}.source_ref"
            ),
            font_size_pt=_as_number(
                mapping.get("font_size_pt", _DEFAULT_BODY_PT), f"{context}.font_size_pt"
            ),
            color=_as_color(
                mapping.get("color", _DEFAULT_INK), f"{context}.color"
            )
            or _DEFAULT_INK,
            bold=_as_bool(mapping.get("bold", False), f"{context}.bold"),
            align=_as_str(mapping.get("align", "left"), f"{context}.align"),  # type: ignore[arg-type]
            valign=_as_str(mapping.get("valign", "top"), f"{context}.valign"),  # type: ignore[arg-type]
            line_spacing=_as_number(
                mapping.get("line_spacing", 1.2), f"{context}.line_spacing"
            ),
            font_family=_as_opt_str(
                mapping.get("font_family"), f"{context}.font_family"
            ),
            italic=_as_bool(mapping.get("italic", False), f"{context}.italic"),
            runs=_parse_runs(mapping, context),
            char_spacing_pt=_opt_number(mapping, "char_spacing_pt", context, None),
        )


@dataclass
class NativeShape:
    rect: NativeRect
    kind: Literal["rect", "rounded_rect", "pill", "circle"] = "rect"
    source_ref: str | None = None
    fill: str | None = _DEFAULT_WHITE
    fill_alpha: float | None = None
    gradient: list[NativeGradientStop] = field(default_factory=list)
    gradient_angle_deg: float = 0.0
    line_color: str | None = None
    line_width_pt: float = 1.0
    dashed: bool = False
    radius: float | None = None
    shadow: bool = False
    text: str | None = None
    text_color: str = _DEFAULT_INK
    font_size_pt: float = _DEFAULT_CAPTION_PT
    bold: bool = False
    align: Literal["left", "center", "right"] = "center"
    valign: Literal["top", "middle", "bottom"] = "middle"
    font_family: str | None = None
    italic: bool = False
    runs: list[NativeTextRun] = field(default_factory=list)
    char_spacing_pt: float | None = None

    def validate(
        self,
        width_in: float = SLIDE_WIDTH_IN,
        height_in: float = SLIDE_HEIGHT_IN,
        units: str = "normalized",
        context: str = "shape",
    ) -> list[str]:
        problems: list[str] = []
        _check_rect(problems, self.rect, width_in, height_in, units, f"{context}.rect")
        if self.kind not in _SHAPE_KINDS:
            problems.append(f"{context}.kind 未知形状 {self.kind!r}，可选 {_SHAPE_KINDS}")
        _check_source_ref(problems, self.source_ref, context)
        _check_color(problems, self.fill, f"{context}.fill", allow_none=True)
        if self.fill_alpha is not None:
            _check_number(
                problems, self.fill_alpha, f"{context}.fill_alpha", minimum=0.0, maximum=100.0
            )
            if self.fill is None:
                problems.append(f"{context}.fill_alpha 需要同时设置 fill")
            if self.gradient:
                problems.append(f"{context} 同时设置了 gradient 与 fill_alpha，不支持渐变透明度")
        if self.gradient:
            if not isinstance(self.gradient, list):
                problems.append(f"{context}.gradient 必须是数组")
            elif len(self.gradient) < 2:
                problems.append(f"{context}.gradient 至少需要 2 个色标")
            else:
                previous = -1.0
                for index, stop in enumerate(self.gradient):
                    stop_context = f"{context}.gradient[{index}]"
                    if not isinstance(stop, NativeGradientStop):
                        problems.append(f"{stop_context} 必须是 NativeGradientStop")
                        continue
                    problems.extend(stop.validate(stop_context))
                    if _is_number(stop.position) and math.isfinite(float(stop.position)):
                        if float(stop.position) < previous:
                            problems.append(f"{stop_context}.position 必须单调递增")
                        previous = float(stop.position)
        _check_number(problems, self.gradient_angle_deg, f"{context}.gradient_angle_deg")
        _check_color(problems, self.line_color, f"{context}.line_color", allow_none=True)
        _check_number(
            problems, self.line_width_pt, f"{context}.line_width_pt", minimum=0.01, maximum=20.0
        )
        _check_bool(problems, self.dashed, f"{context}.dashed")
        if self.radius is not None:
            _check_number(
                problems, self.radius, f"{context}.radius", minimum=0.0, maximum=0.5
            )
        _check_bool(problems, self.shadow, f"{context}.shadow")
        if self.text is not None:
            if not isinstance(self.text, str):
                problems.append(f"{context}.text 必须是字符串或 null")
            elif self.text.strip():
                _check_font_size(problems, self.font_size_pt, f"{context}.font_size_pt")
                _check_color(problems, self.text_color, f"{context}.text_color")
                _check_bool(problems, self.bold, f"{context}.bold")
                if self.align not in _ALIGNS:
                    problems.append(
                        f"{context}.align 必须是 {_ALIGNS} 之一，收到 {self.align!r}"
                    )
                if self.valign not in _VALIGNS:
                    problems.append(
                        f"{context}.valign 必须是 {_VALIGNS} 之一，收到 {self.valign!r}"
                    )
        _check_font_family(problems, self.font_family, f"{context}.font_family")
        _check_bool(problems, self.italic, f"{context}.italic")
        _check_char_spacing(
            problems, self.char_spacing_pt, f"{context}.char_spacing_pt"
        )
        _validate_text_runs(
            problems, text=self.text, runs=self.runs, context=context
        )
        return problems

    def to_dict(self) -> dict[str, Any]:
        return jsonable(self)

    @classmethod
    def from_dict(cls, data: Any, context: str = "shape") -> NativeShape:
        mapping = _require_mapping(data, context)
        _reject_unknown(
            mapping,
            {
                "rect",
                "kind",
                "source_ref",
                "fill",
                "fill_alpha",
                "gradient",
                "gradient_angle_deg",
                "line_color",
                "line_width_pt",
                "dashed",
                "radius",
                "shadow",
                "text",
                "text_color",
                "font_size_pt",
                "bold",
                "align",
                "valign",
                "font_family",
                "italic",
                "runs",
                "char_spacing_pt",
            },
            context,
        )
        kind = _as_str(mapping.get("kind", "rect"), f"{context}.kind")
        if kind not in _SHAPE_KINDS:
            raise BlueprintValidationError(
                f"{context}.kind 未知形状 {kind!r}，可选 {_SHAPE_KINDS}"
            )
        gradient_raw = _as_list(mapping.get("gradient", []), f"{context}.gradient")
        gradient = [
            NativeGradientStop.from_dict(item, f"{context}.gradient[{index}]")
            for index, item in enumerate(gradient_raw)
        ]
        text_value = mapping.get("text")
        if text_value is not None and not isinstance(text_value, str):
            raise BlueprintValidationError(f"{context}.text 必须是字符串或 null")
        align = _as_str(mapping.get("align", "center"), f"{context}.align")
        valign = _as_str(mapping.get("valign", "middle"), f"{context}.valign")
        return cls(
            rect=NativeRect.from_dict(
                _required(mapping, "rect", context), f"{context}.rect"
            ),
            kind=kind,  # type: ignore[arg-type]
            source_ref=_as_opt_str(
                mapping.get("source_ref"), f"{context}.source_ref"
            ),
            fill=_as_color(mapping.get("fill", _DEFAULT_WHITE), f"{context}.fill", allow_none=True),
            fill_alpha=_opt_number(mapping, "fill_alpha", context, None),
            gradient=gradient,
            gradient_angle_deg=_as_number(
                mapping.get("gradient_angle_deg", 0.0), f"{context}.gradient_angle_deg"
            ),
            line_color=_as_color(
                mapping.get("line_color"), f"{context}.line_color", allow_none=True
            ),
            line_width_pt=_as_number(
                mapping.get("line_width_pt", 1.0), f"{context}.line_width_pt"
            ),
            dashed=_as_bool(mapping.get("dashed", False), f"{context}.dashed"),
            radius=_opt_number(mapping, "radius", context, None),
            shadow=_as_bool(mapping.get("shadow", False), f"{context}.shadow"),
            text=text_value,
            text_color=_as_color(
                mapping.get("text_color", _DEFAULT_INK), f"{context}.text_color"
            )
            or _DEFAULT_INK,
            font_size_pt=_as_number(
                mapping.get("font_size_pt", _DEFAULT_CAPTION_PT), f"{context}.font_size_pt"
            ),
            bold=_as_bool(mapping.get("bold", False), f"{context}.bold"),
            align=align,  # type: ignore[arg-type]
            valign=valign,  # type: ignore[arg-type]
            font_family=_as_opt_str(
                mapping.get("font_family"), f"{context}.font_family"
            ),
            italic=_as_bool(mapping.get("italic", False), f"{context}.italic"),
            runs=_parse_runs(mapping, context),
            char_spacing_pt=_opt_number(mapping, "char_spacing_pt", context, None),
        )


@dataclass
class NativeLine:
    x1: float
    y1: float
    x2: float
    y2: float
    source_ref: str | None = None
    color: str = _DEFAULT_MUTE
    width_pt: float = 1.0
    dashed: bool = False

    def validate(
        self,
        width_in: float = SLIDE_WIDTH_IN,
        height_in: float = SLIDE_HEIGHT_IN,
        units: str = "normalized",
        context: str = "line",
    ) -> list[str]:
        problems: list[str] = []
        _check_point(
            problems, self.x1, self.y1, width_in, height_in, units, f"{context}.start"
        )
        _check_point(
            problems, self.x2, self.y2, width_in, height_in, units, f"{context}.end"
        )
        if (
            _is_number(self.x1)
            and _is_number(self.y1)
            and _is_number(self.x2)
            and _is_number(self.y2)
            and math.isfinite(float(self.x1))
            and math.isfinite(float(self.y1))
            and math.isfinite(float(self.x2))
            and math.isfinite(float(self.y2))
            and abs(float(self.x2) - float(self.x1)) < 1e-9
            and abs(float(self.y2) - float(self.y1)) < 1e-9
        ):
            problems.append(f"{context} 起止点相同，线段长度为 0")
        _check_source_ref(problems, self.source_ref, context)
        _check_color(problems, self.color, f"{context}.color")
        _check_number(
            problems, self.width_pt, f"{context}.width_pt", minimum=0.01, maximum=20.0
        )
        _check_bool(problems, self.dashed, f"{context}.dashed")
        return problems

    def to_dict(self) -> dict[str, Any]:
        return jsonable(self)

    @classmethod
    def from_dict(cls, data: Any, context: str = "line") -> NativeLine:
        mapping = _require_mapping(data, context)
        _reject_unknown(
            mapping,
            {"x1", "y1", "x2", "y2", "source_ref", "color", "width_pt", "dashed"},
            context,
        )
        return cls(
            x1=_as_number(_required(mapping, "x1", context), f"{context}.x1"),
            y1=_as_number(_required(mapping, "y1", context), f"{context}.y1"),
            x2=_as_number(_required(mapping, "x2", context), f"{context}.x2"),
            y2=_as_number(_required(mapping, "y2", context), f"{context}.y2"),
            source_ref=_as_opt_str(
                mapping.get("source_ref"), f"{context}.source_ref"
            ),
            color=_as_color(mapping.get("color", _DEFAULT_MUTE), f"{context}.color")
            or _DEFAULT_MUTE,
            width_pt=_as_number(mapping.get("width_pt", 1.0), f"{context}.width_pt"),
            dashed=_as_bool(mapping.get("dashed", False), f"{context}.dashed"),
        )


@dataclass
class NativeImage:
    path: str
    rect: NativeRect
    source_ref: str | None = None
    fit: Literal["contain", "stretch", "cover"] = "contain"
    alt: str = ""

    def validate(
        self,
        width_in: float = SLIDE_WIDTH_IN,
        height_in: float = SLIDE_HEIGHT_IN,
        units: str = "normalized",
        context: str = "image",
    ) -> list[str]:
        problems: list[str] = []
        if not isinstance(self.path, str) or not self.path.strip():
            problems.append(f"{context}.path 不能为空")
        _check_rect(problems, self.rect, width_in, height_in, units, f"{context}.rect")
        _check_source_ref(problems, self.source_ref, context)
        if self.fit not in _FITS:
            problems.append(f"{context}.fit 未知模式 {self.fit!r}，可选 {_FITS}")
        if not isinstance(self.alt, str):
            problems.append(f"{context}.alt 必须是字符串")
        return problems

    def to_dict(self) -> dict[str, Any]:
        return jsonable(self)

    @classmethod
    def from_dict(cls, data: Any, context: str = "image") -> NativeImage:
        mapping = _require_mapping(data, context)
        _reject_unknown(mapping, {"path", "rect", "source_ref", "fit", "alt"}, context)
        fit = _as_str(mapping.get("fit", "contain"), f"{context}.fit")
        if fit not in _FITS:
            raise BlueprintValidationError(
                f"{context}.fit 未知模式 {fit!r}，可选 {_FITS}"
            )
        return cls(
            path=_as_str(_required(mapping, "path", context), f"{context}.path"),
            rect=NativeRect.from_dict(
                _required(mapping, "rect", context), f"{context}.rect"
            ),
            source_ref=_as_opt_str(
                mapping.get("source_ref"), f"{context}.source_ref"
            ),
            fit=fit,  # type: ignore[arg-type]
            alt=_as_str(mapping.get("alt", ""), f"{context}.alt", allow_empty=True),
        )


@dataclass
class NativeTable:
    rect: NativeRect
    headers: list[str]
    rows: list[list[str]]
    source_ref: str | None = None
    col_ratios: list[float] | None = None
    header_fill: str = _DEFAULT_BLUE
    stripe_fill: str = _DEFAULT_BG
    font_size_pt: float = _DEFAULT_CAPTION_PT
    header_size_pt: float = _DEFAULT_HEADER_PT
    font_family: str | None = None

    def validate(
        self,
        width_in: float = SLIDE_WIDTH_IN,
        height_in: float = SLIDE_HEIGHT_IN,
        units: str = "normalized",
        context: str = "table",
    ) -> list[str]:
        problems: list[str] = []
        _check_rect(problems, self.rect, width_in, height_in, units, f"{context}.rect")
        _check_source_ref(problems, self.source_ref, context)
        if not isinstance(self.headers, list) or not self.headers:
            problems.append(f"{context}.headers 至少需要一列")
            col_count = 0
        else:
            col_count = len(self.headers)
            for index, header in enumerate(self.headers):
                if not isinstance(header, str):
                    problems.append(f"{context}.headers[{index}] 必须是字符串")
        if not isinstance(self.rows, list) or not self.rows:
            problems.append(f"{context}.rows 至少需要一行")
        else:
            for row_index, row in enumerate(self.rows):
                if not isinstance(row, list):
                    problems.append(f"{context}.rows[{row_index}] 必须是数组")
                    continue
                if col_count and len(row) != col_count:
                    problems.append(
                        f"{context}.rows[{row_index}] 列数 {len(row)} 与 headers 列数 "
                        f"{col_count} 不一致"
                    )
                for col_index, cell in enumerate(row):
                    if not isinstance(cell, str):
                        problems.append(
                            f"{context}.rows[{row_index}][{col_index}] 必须是字符串"
                        )
        if self.col_ratios is not None:
            if not isinstance(self.col_ratios, list):
                problems.append(f"{context}.col_ratios 必须是数组")
            elif col_count and len(self.col_ratios) != col_count:
                problems.append(
                    f"{context}.col_ratios 长度 {len(self.col_ratios)} 与列数 "
                    f"{col_count} 不一致"
                )
            else:
                for index, ratio in enumerate(self.col_ratios):
                    _check_number(
                        problems,
                        ratio,
                        f"{context}.col_ratios[{index}]",
                        minimum=1e-6,
                    )
        _check_color(problems, self.header_fill, f"{context}.header_fill")
        _check_color(problems, self.stripe_fill, f"{context}.stripe_fill")
        _check_font_size(problems, self.font_size_pt, f"{context}.font_size_pt")
        _check_font_size(problems, self.header_size_pt, f"{context}.header_size_pt")
        _check_font_family(problems, self.font_family, f"{context}.font_family")
        return problems

    def to_dict(self) -> dict[str, Any]:
        return jsonable(self)

    @classmethod
    def from_dict(cls, data: Any, context: str = "table") -> NativeTable:
        mapping = _require_mapping(data, context)
        _reject_unknown(
            mapping,
            {
                "rect",
                "headers",
                "rows",
                "source_ref",
                "col_ratios",
                "header_fill",
                "stripe_fill",
                "font_size_pt",
                "header_size_pt",
                "font_family",
            },
            context,
        )
        headers = _as_str_list(
            _required(mapping, "headers", context), f"{context}.headers"
        )
        rows_raw = _as_list(_required(mapping, "rows", context), f"{context}.rows")
        rows: list[list[str]] = []
        for row_index, row in enumerate(rows_raw):
            rows.append(_as_str_list(row, f"{context}.rows[{row_index}]"))
        col_ratios_raw = mapping.get("col_ratios")
        col_ratios: list[float] | None = None
        if col_ratios_raw is not None:
            col_ratios = [
                _as_number(item, f"{context}.col_ratios[{index}]")
                for index, item in enumerate(
                    _as_list(col_ratios_raw, f"{context}.col_ratios")
                )
            ]
        return cls(
            rect=NativeRect.from_dict(
                _required(mapping, "rect", context), f"{context}.rect"
            ),
            headers=headers,
            rows=rows,
            source_ref=_as_opt_str(
                mapping.get("source_ref"), f"{context}.source_ref"
            ),
            col_ratios=col_ratios,
            header_fill=_as_color(
                mapping.get("header_fill", _DEFAULT_BLUE), f"{context}.header_fill"
            )
            or _DEFAULT_BLUE,
            stripe_fill=_as_color(
                mapping.get("stripe_fill", _DEFAULT_BG), f"{context}.stripe_fill"
            )
            or _DEFAULT_BG,
            font_size_pt=_as_number(
                mapping.get("font_size_pt", _DEFAULT_CAPTION_PT), f"{context}.font_size_pt"
            ),
            header_size_pt=_as_number(
                mapping.get("header_size_pt", _DEFAULT_HEADER_PT),
                f"{context}.header_size_pt",
            ),
            font_family=_as_opt_str(
                mapping.get("font_family"), f"{context}.font_family"
            ),
        )


@dataclass
class NativeChartSeries:
    label: str
    values: list[float]

    def validate(self, context: str = "series") -> list[str]:
        problems: list[str] = []
        if not isinstance(self.label, str) or not self.label.strip():
            problems.append(f"{context}.label 不能为空")
        if not isinstance(self.values, list):
            problems.append(f"{context}.values 必须是数值数组，收到 {type(self.values).__name__}")
        elif not self.values:
            problems.append(f"{context}.values 至少需要一个数值")
        else:
            for index, value in enumerate(self.values):
                _check_number(problems, value, f"{context}.values[{index}]")
        return problems

    def to_dict(self) -> dict[str, Any]:
        return jsonable(self)

    @classmethod
    def from_dict(cls, data: Any, context: str = "series") -> NativeChartSeries:
        mapping = _require_mapping(data, context)
        _reject_unknown(mapping, {"label", "values"}, context)
        values_raw = _as_list(_required(mapping, "values", context), f"{context}.values")
        values = [
            _as_number(item, f"{context}.values[{index}]")
            for index, item in enumerate(values_raw)
        ]
        return cls(
            label=_as_str(_required(mapping, "label", context), f"{context}.label"),
            values=values,
        )


@dataclass
class NativeChart:
    kind: Literal["column", "bar", "line", "pie"] = "column"
    categories: list[str] = field(default_factory=list)
    series: list[NativeChartSeries] = field(default_factory=list)
    title: str | None = None
    rect: NativeRect | None = None
    source_ref: str | None = None

    def validate(
        self,
        width_in: float = SLIDE_WIDTH_IN,
        height_in: float = SLIDE_HEIGHT_IN,
        units: str = "normalized",
        context: str = "chart",
    ) -> list[str]:
        problems: list[str] = []
        if self.kind not in _CHART_KINDS:
            problems.append(f"{context}.kind 未知图表 {self.kind!r}，可选 {_CHART_KINDS}")
        if not isinstance(self.categories, list) or not self.categories:
            problems.append(f"{context}.categories 不能为空")
        else:
            for index, category in enumerate(self.categories):
                if not isinstance(category, str) or not category.strip():
                    problems.append(f"{context}.categories[{index}] 不能为空")
        if not isinstance(self.series, list) or not self.series:
            problems.append(f"{context}.series 至少需要一个系列")
        else:
            for index, series in enumerate(self.series):
                series_context = f"{context}.series[{index}]"
                if not isinstance(series, NativeChartSeries):
                    problems.append(f"{series_context} 必须是 NativeChartSeries")
                    continue
                problems.extend(series.validate(series_context))
                values = series.values if isinstance(series.values, list) else None
                if (
                    isinstance(self.categories, list)
                    and values is not None
                    and len(values) != len(self.categories)
                ):
                    problems.append(
                        f"{series_context} 数值个数 {len(values)} 与 categories 数 "
                        f"{len(self.categories)} 不一致"
                    )
                if self.kind == "pie" and values is not None and any(
                    _is_number(value) and float(value) < 0 for value in values
                ):
                    problems.append(f"{series_context} 饼图不接受负值")
            if self.kind == "pie" and len(self.series) != 1:
                problems.append(f"{context} 饼图只支持单个 series")
        if self.title is not None and not isinstance(self.title, str):
            problems.append(f"{context}.title 必须是字符串或 null")
        if self.rect is not None:
            _check_rect(problems, self.rect, width_in, height_in, units, f"{context}.rect")
        _check_source_ref(problems, self.source_ref, context)
        return problems

    def to_dict(self) -> dict[str, Any]:
        return jsonable(self)

    @classmethod
    def from_dict(cls, data: Any, context: str = "chart") -> NativeChart:
        mapping = _require_mapping(data, context)
        _reject_unknown(
            mapping,
            {"kind", "categories", "series", "title", "rect", "source_ref"},
            context,
        )
        kind = _as_str(mapping.get("kind", "column"), f"{context}.kind")
        if kind not in _CHART_KINDS:
            raise BlueprintValidationError(
                f"{context}.kind 未知图表 {kind!r}，可选 {_CHART_KINDS}"
            )
        categories = _as_str_list(
            mapping.get("categories", []), f"{context}.categories"
        )
        series_raw = _as_list(mapping.get("series", []), f"{context}.series")
        series = [
            NativeChartSeries.from_dict(item, f"{context}.series[{index}]")
            for index, item in enumerate(series_raw)
        ]
        rect_raw = mapping.get("rect")
        rect = (
            NativeRect.from_dict(rect_raw, f"{context}.rect")
            if rect_raw is not None
            else None
        )
        title = _as_opt_str(mapping.get("title"), f"{context}.title")
        return cls(
            kind=kind,  # type: ignore[arg-type]
            categories=categories,
            series=series,
            title=title,
            rect=rect,
            source_ref=_as_opt_str(
                mapping.get("source_ref"), f"{context}.source_ref"
            ),
        )


# ---------------------------------------------------------------------------
# Page / deck
# ---------------------------------------------------------------------------


@dataclass
class NativePageBlueprint:
    title: str | None = None
    subtitle: str | None = None
    role: str = "content"
    background: str = _DEFAULT_BG
    title_box: NativeRect | None = None
    subtitle_box: NativeRect | None = None
    title_color: str = _DEFAULT_DARK
    subtitle_color: str = _DEFAULT_MUTE
    title_size_pt: float = _DEFAULT_TITLE_PT
    subtitle_size_pt: float = _DEFAULT_BODY_PT
    text_blocks: list[NativeTextBlock] = field(default_factory=list)
    shapes: list[NativeShape] = field(default_factory=list)
    lines: list[NativeLine] = field(default_factory=list)
    tables: list[NativeTable] = field(default_factory=list)
    images: list[NativeImage] = field(default_factory=list)
    charts: list[NativeChart] = field(default_factory=list)
    notes: str = ""
    title_font_family: str | None = None
    subtitle_font_family: str | None = None
    title_italic: bool = False
    subtitle_italic: bool = False

    def effective_title_box(
        self,
        width_in: float = SLIDE_WIDTH_IN,
        height_in: float = SLIDE_HEIGHT_IN,
        units: str = "normalized",
    ) -> NativeRect:
        if self.title_box is not None:
            return self.title_box
        if units == "inches":
            return NativeRect(
                x=0.05 * float(width_in),
                y=0.04 * float(height_in),
                w=0.90 * float(width_in),
                h=0.15 * float(height_in),
            )
        return NativeRect(x=0.05, y=0.04, w=0.90, h=0.15)

    def effective_subtitle_box(
        self,
        width_in: float = SLIDE_WIDTH_IN,
        height_in: float = SLIDE_HEIGHT_IN,
        units: str = "normalized",
    ) -> NativeRect:
        if self.subtitle_box is not None:
            return self.subtitle_box
        if units == "inches":
            return NativeRect(
                x=0.05 * float(width_in),
                y=0.20 * float(height_in),
                w=0.90 * float(width_in),
                h=0.08 * float(height_in),
            )
        return NativeRect(x=0.05, y=0.20, w=0.90, h=0.08)

    def validate(
        self,
        width_in: float = SLIDE_WIDTH_IN,
        height_in: float = SLIDE_HEIGHT_IN,
        units: str = "normalized",
        context: str = "",
    ) -> list[str]:
        prefix = f"{context}：" if context else ""
        problems: list[str] = []
        if units not in _UNITS:
            problems.append(f"{prefix}未知坐标单位 units={units!r}，可选 {_UNITS}")
        if self.role not in ROLES:
            problems.append(f"{prefix}未知页型 role={self.role!r}，可选 {ROLES}")
        _check_color(problems, self.background, f"{prefix}background")
        if self.title is not None:
            if not isinstance(self.title, str) or not self.title.strip():
                problems.append(f"{prefix}title 不能为空白字符串")
            title_box = self.effective_title_box(width_in, height_in, units)
            _check_rect(
                problems, title_box, width_in, height_in, units, f"{prefix}title_box"
            )
            _check_color(problems, self.title_color, f"{prefix}title_color")
            _check_font_size(problems, self.title_size_pt, f"{prefix}title_size_pt")
        if self.subtitle is not None:
            if not isinstance(self.subtitle, str):
                problems.append(f"{prefix}subtitle 必须是字符串")
            elif self.subtitle.strip():
                subtitle_box = self.effective_subtitle_box(width_in, height_in, units)
                _check_rect(
                    problems,
                    subtitle_box,
                    width_in,
                    height_in,
                    units,
                    f"{prefix}subtitle_box",
                )
                _check_color(problems, self.subtitle_color, f"{prefix}subtitle_color")
                _check_font_size(
                    problems, self.subtitle_size_pt, f"{prefix}subtitle_size_pt"
                )
        if self.title_box is not None and self.title is None:
            _check_rect(
                problems, self.title_box, width_in, height_in, units, f"{prefix}title_box"
            )
        if self.subtitle_box is not None and not (
            isinstance(self.subtitle, str) and self.subtitle.strip()
        ):
            _check_rect(
                problems,
                self.subtitle_box,
                width_in,
                height_in,
                units,
                f"{prefix}subtitle_box",
            )
        if not isinstance(self.notes, str):
            problems.append(f"{prefix}notes 必须是字符串")
        _check_font_family(
            problems, self.title_font_family, f"{prefix}title_font_family"
        )
        _check_font_family(
            problems, self.subtitle_font_family, f"{prefix}subtitle_font_family"
        )
        _check_bool(problems, self.title_italic, f"{prefix}title_italic")
        _check_bool(problems, self.subtitle_italic, f"{prefix}subtitle_italic")

        for index, block in enumerate(self.text_blocks):
            if not isinstance(block, NativeTextBlock):
                problems.append(f"{prefix}text_blocks[{index}] 必须是 NativeTextBlock")
                continue
            problems.extend(
                block.validate(
                    width_in,
                    height_in,
                    units,
                    context=f"{prefix}text_blocks[{index}]",
                )
            )
        for index, shape in enumerate(self.shapes):
            if not isinstance(shape, NativeShape):
                problems.append(f"{prefix}shapes[{index}] 必须是 NativeShape")
                continue
            problems.extend(
                shape.validate(
                    width_in, height_in, units, context=f"{prefix}shapes[{index}]"
                )
            )
        for index, line in enumerate(self.lines):
            if not isinstance(line, NativeLine):
                problems.append(f"{prefix}lines[{index}] 必须是 NativeLine")
                continue
            problems.extend(
                line.validate(
                    width_in, height_in, units, context=f"{prefix}lines[{index}]"
                )
            )
        for index, table in enumerate(self.tables):
            if not isinstance(table, NativeTable):
                problems.append(f"{prefix}tables[{index}] 必须是 NativeTable")
                continue
            problems.extend(
                table.validate(
                    width_in, height_in, units, context=f"{prefix}tables[{index}]"
                )
            )
        for index, image in enumerate(self.images):
            if not isinstance(image, NativeImage):
                problems.append(f"{prefix}images[{index}] 必须是 NativeImage")
                continue
            problems.extend(
                image.validate(
                    width_in, height_in, units, context=f"{prefix}images[{index}]"
                )
            )
        for index, chart in enumerate(self.charts):
            if not isinstance(chart, NativeChart):
                problems.append(f"{prefix}charts[{index}] 必须是 NativeChart")
                continue
            problems.extend(
                chart.validate(
                    width_in, height_in, units, context=f"{prefix}charts[{index}]"
                )
            )
        return problems

    def source_refs(self, page_index: int = 1) -> list[tuple[str, str]]:
        """Return ``(source_ref, kind)`` for every semantic element on this page."""
        refs: list[tuple[str, str]] = [(f"p{page_index}.background", "shape")]
        if self.title is not None:
            refs.append((f"p{page_index}.title", "text"))
        if self.subtitle is not None and self.subtitle.strip():
            refs.append((f"p{page_index}.subtitle", "text"))
        groups: tuple[tuple[str, list[Any]], ...] = (
            ("shape", self.shapes),
            ("line", self.lines),
            ("image", self.images),
            ("table", self.tables),
            ("text", self.text_blocks),
            ("chart", self.charts),
        )
        for group_name, items in groups:
            for index, item in enumerate(items):
                ref = getattr(item, "source_ref", None) or f"p{page_index}.{group_name}[{index}]"
                refs.append((ref, group_name))
        return refs

    def to_dict(self) -> dict[str, Any]:
        return jsonable(self)

    @classmethod
    def from_dict(cls, data: Any, context: str = "page") -> NativePageBlueprint:
        mapping = _require_mapping(data, context)
        _reject_unknown(
            mapping,
            {
                "title",
                "subtitle",
                "role",
                "background",
                "title_box",
                "subtitle_box",
                "title_color",
                "subtitle_color",
                "title_size_pt",
                "subtitle_size_pt",
                "text_blocks",
                "shapes",
                "lines",
                "tables",
                "images",
                "charts",
                "notes",
                "title_font_family",
                "subtitle_font_family",
                "title_italic",
                "subtitle_italic",
            },
            context,
        )
        title_box_raw = mapping.get("title_box")
        subtitle_box_raw = mapping.get("subtitle_box")
        return cls(
            title=_as_opt_str(mapping.get("title"), f"{context}.title"),
            subtitle=_as_opt_str(
                mapping.get("subtitle"), f"{context}.subtitle", allow_empty=True
            ),
            role=_as_str(mapping.get("role", "content"), f"{context}.role"),
            background=_as_color(
                mapping.get("background", _DEFAULT_BG), f"{context}.background"
            )
            or _DEFAULT_BG,
            title_box=(
                NativeRect.from_dict(title_box_raw, f"{context}.title_box")
                if title_box_raw is not None
                else None
            ),
            subtitle_box=(
                NativeRect.from_dict(subtitle_box_raw, f"{context}.subtitle_box")
                if subtitle_box_raw is not None
                else None
            ),
            title_color=_as_color(
                mapping.get("title_color", _DEFAULT_DARK), f"{context}.title_color"
            )
            or _DEFAULT_DARK,
            subtitle_color=_as_color(
                mapping.get("subtitle_color", _DEFAULT_MUTE),
                f"{context}.subtitle_color",
            )
            or _DEFAULT_MUTE,
            title_size_pt=_as_number(
                mapping.get("title_size_pt", _DEFAULT_TITLE_PT), f"{context}.title_size_pt"
            ),
            subtitle_size_pt=_as_number(
                mapping.get("subtitle_size_pt", _DEFAULT_BODY_PT),
                f"{context}.subtitle_size_pt",
            ),
            text_blocks=[
                NativeTextBlock.from_dict(item, f"{context}.text_blocks[{index}]")
                for index, item in enumerate(
                    _as_list(mapping.get("text_blocks", []), f"{context}.text_blocks")
                )
            ],
            shapes=[
                NativeShape.from_dict(item, f"{context}.shapes[{index}]")
                for index, item in enumerate(
                    _as_list(mapping.get("shapes", []), f"{context}.shapes")
                )
            ],
            lines=[
                NativeLine.from_dict(item, f"{context}.lines[{index}]")
                for index, item in enumerate(
                    _as_list(mapping.get("lines", []), f"{context}.lines")
                )
            ],
            tables=[
                NativeTable.from_dict(item, f"{context}.tables[{index}]")
                for index, item in enumerate(
                    _as_list(mapping.get("tables", []), f"{context}.tables")
                )
            ],
            images=[
                NativeImage.from_dict(item, f"{context}.images[{index}]")
                for index, item in enumerate(
                    _as_list(mapping.get("images", []), f"{context}.images")
                )
            ],
            charts=[
                NativeChart.from_dict(item, f"{context}.charts[{index}]")
                for index, item in enumerate(
                    _as_list(mapping.get("charts", []), f"{context}.charts")
                )
            ],
            notes=_as_str(
                mapping.get("notes", ""), f"{context}.notes", allow_empty=True
            ),
            title_font_family=_as_opt_str(
                mapping.get("title_font_family"), f"{context}.title_font_family"
            ),
            subtitle_font_family=_as_opt_str(
                mapping.get("subtitle_font_family"), f"{context}.subtitle_font_family"
            ),
            title_italic=_as_bool(
                mapping.get("title_italic", False), f"{context}.title_italic"
            ),
            subtitle_italic=_as_bool(
                mapping.get("subtitle_italic", False), f"{context}.subtitle_italic"
            ),
        )


@dataclass
class NativeDeckBlueprint:
    title: str
    pages: list[NativePageBlueprint] = field(default_factory=list)
    author: str | None = None
    width_in: float = SLIDE_WIDTH_IN
    height_in: float = SLIDE_HEIGHT_IN
    units: Literal["normalized", "inches"] = "normalized"
    font_family: str | None = None

    def validate(self) -> list[str]:
        problems: list[str] = []
        if not isinstance(self.title, str) or not self.title.strip():
            problems.append("Deck 标题不能为空")
        if self.author is not None and not isinstance(self.author, str):
            problems.append("author 必须是字符串或 null")
        _check_font_family(problems, self.font_family, "font_family")
        safe_width = float(SLIDE_WIDTH_IN)
        safe_height = float(SLIDE_HEIGHT_IN)
        for name, value, minimum, maximum in (
            ("width_in", self.width_in, 1.0, 100.0),
            ("height_in", self.height_in, 1.0, 100.0),
        ):
            if not _is_number(value):
                problems.append(f"{name} 必须是数值")
                continue
            number = float(value)
            if not math.isfinite(number):
                problems.append(f"{name} 必须为有限数")
                continue
            if not (minimum <= number <= maximum):
                problems.append(
                    f"{name}={number:g} 超出安全范围 {minimum:g}..{maximum:g}"
                )
                continue
            if name == "width_in":
                safe_width = number
            else:
                safe_height = number
        if self.units not in _UNITS:
            problems.append(f"未知坐标单位 units={self.units!r}，可选 {_UNITS}")
        if not isinstance(self.pages, list) or not self.pages:
            problems.append("Deck 至少需要一页")
            return problems
        for index, page in enumerate(self.pages, start=1):
            if not isinstance(page, NativePageBlueprint):
                problems.append(f"第{index}页必须是 NativePageBlueprint")
                continue
            problems.extend(
                page.validate(
                    safe_width,
                    safe_height,
                    self.units,
                    context=f"第{index}页",
                )
            )
            seen: dict[str, str] = {}
            for ref, kind in page.source_refs(index):
                if ref in seen:
                    problems.append(
                        f"第{index}页：source_ref 重复 {ref!r}（{seen[ref]} 与 {kind}）"
                    )
                else:
                    seen[ref] = kind
        return problems

    def to_dict(self) -> dict[str, Any]:
        return jsonable(self)

    def to_json(self) -> str:
        return json.dumps(self.to_dict(), ensure_ascii=False, sort_keys=True, indent=2) + "\n"

    def save(self, path: str | Path) -> Path:
        target = Path(path)
        target.write_text(self.to_json(), encoding="utf-8")
        return target

    @classmethod
    def from_dict(cls, data: Any, *, validate: bool = True) -> NativeDeckBlueprint:
        mapping = _require_mapping(data, "deck")
        _reject_unknown(
            mapping,
            {"title", "pages", "author", "width_in", "height_in", "units", "font_family"},
            "deck",
        )
        pages = [
            NativePageBlueprint.from_dict(item, f"deck.pages[{index}]")
            for index, item in enumerate(
                _as_list(mapping.get("pages", []), "deck.pages")
            )
        ]
        units = _as_str(mapping.get("units", "normalized"), "deck.units")
        if units not in _UNITS:
            raise BlueprintValidationError(
                f"deck.units 未知坐标单位 {units!r}，可选 {_UNITS}"
            )
        blueprint = cls(
            title=_as_str(_required(mapping, "title", "deck"), "deck.title"),
            pages=pages,
            author=_as_opt_str(mapping.get("author"), "deck.author"),
            width_in=_as_number(mapping.get("width_in", SLIDE_WIDTH_IN), "deck.width_in"),
            height_in=_as_number(
                mapping.get("height_in", SLIDE_HEIGHT_IN), "deck.height_in"
            ),
            units=units,  # type: ignore[arg-type]
            font_family=_as_opt_str(
                mapping.get("font_family"), "deck.font_family"
            ),
        )
        if validate:
            problems = blueprint.validate()
            if problems:
                raise BlueprintValidationError(
                    "Blueprint 校验失败：" + "；".join(problems)
                )
        return blueprint

    @classmethod
    def from_json(cls, text: str, *, validate: bool = True) -> NativeDeckBlueprint:
        try:
            payload = json.loads(text)
        except json.JSONDecodeError as exc:
            raise BlueprintValidationError(f"Blueprint JSON 解析失败：{exc}") from exc
        return cls.from_dict(payload, validate=validate)

    @classmethod
    def load(cls, path: str | Path) -> NativeDeckBlueprint:
        source = Path(path)
        if not source.is_file():
            raise BlueprintValidationError(f"Blueprint 文件不存在或不是普通文件：{source}")
        try:
            text = source.read_text(encoding="utf-8")
        except OSError as exc:
            raise BlueprintValidationError(f"Blueprint 文件读取失败：{source}：{exc}") from exc
        return cls.from_json(text)

    def rect_in_inches(
        self, rect: NativeRect
    ) -> tuple[float, float, float, float]:
        return rect.to_inches(self.width_in, self.height_in, self.units)

    def point_in_inches(self, x: float, y: float) -> tuple[float, float]:
        if self.units == "inches":
            return (float(x), float(y))
        return (float(x) * float(self.width_in), float(y) * float(self.height_in))
