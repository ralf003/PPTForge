"""风格模板 token 模型与 WCAG 对比度工具（无外部依赖）。

``TemplateTokens`` 是模板/源稿主题与内置风格包的统一 token 契约：
palette（含 WCAG 校验）、字体策略、字号阶梯/比例、网格/间距、
圆角/发丝线/线条规则与画布尺寸。全部字段严格校验，确定性 to_dict/from_dict，
序列化统一经 ``sanitize_json_value`` 做路径/凭据脱敏。
"""

from __future__ import annotations

from collections.abc import Mapping
from dataclasses import dataclass, field
from typing import Any, Self

from pptforge.design.errors import DesignValidationError
from pptforge.design.models import DesignModel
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
from pptforge.theme import is_font_family_allowed

PALETTE_KEYS: tuple[str, ...] = (
    "background",
    "surface",
    "panel",
    "ink",
    "muted",
    "accent",
    "accent_alt",
    "on_accent",
    "rule",
)
TYPE_SCALE_KEYS: tuple[str, ...] = (
    "cover_title",
    "cover_sub",
    "section",
    "page_title",
    "item_name",
    "body",
    "caption",
    "footnote",
    "stat",
)
GRID_KEYS: tuple[str, ...] = (
    "columns",
    "margin_x_in",
    "margin_y_in",
    "gutter_in",
    "baseline_in",
)
SPACING_KEYS: tuple[str, ...] = ("xs", "sm", "md", "lg", "xl")
RADIUS_KEYS: tuple[str, ...] = ("none", "sm", "md", "lg")
FONT_TOKEN_KEYS: tuple[str, ...] = (
    "body",
    "display",
    "mono",
    "allowed",
    "fallbacks",
    "strategy",
)
FONT_ROLE_KEYS: tuple[str, ...] = ("body", "display", "mono")
CONTRAST_KEYS: tuple[str, ...] = ("min_body", "min_large", "checks")
CONTRAST_CHECK_KEYS: tuple[str, ...] = ("foreground", "background", "minimum")

MIN_WCAG_BODY = 4.5
MIN_WCAG_LARGE = 3.0
DESIGN_TOKENS_SCHEMA_VERSION = 1

_HEX_CHARS = frozenset("0123456789ABCDEF")


def normalize_hex_color(value: object, field: str) -> str:
    """规范化 ``#RRGGBB``/``rrggbb`` 为 6 位大写十六进制（不带 #）。"""
    text = ensure_str(value, field).strip()
    if text.startswith("#"):
        text = text[1:]
    text = text.upper()
    if len(text) != 6 or any(char not in _HEX_CHARS for char in text):
        raise DesignValidationError("颜色必须为 6 位十六进制（如 0B1F3A）", field=field)
    return text


def hex_to_rgb(color: str) -> tuple[int, int, int]:
    """把 6 位十六进制颜色转为 (R, G, B)。"""
    normalized = normalize_hex_color(color, "color")
    return (
        int(normalized[0:2], 16),
        int(normalized[2:4], 16),
        int(normalized[4:6], 16),
    )


def relative_luminance(color: str) -> float:
    """WCAG 2.x 相对亮度。"""
    channels: list[float] = []
    for value in hex_to_rgb(color):
        srgb = value / 255.0
        if srgb <= 0.04045:
            channels.append(srgb / 12.92)
        else:
            channels.append(((srgb + 0.055) / 1.055) ** 2.4)
    red, green, blue = channels
    return 0.2126 * red + 0.7152 * green + 0.0722 * blue


def contrast_ratio(foreground: str, background: str) -> float:
    """WCAG 2.x 对比度（1.0..21.0）。"""
    first = relative_luminance(foreground)
    second = relative_luminance(background)
    lighter = max(first, second)
    darker = min(first, second)
    return (lighter + 0.05) / (darker + 0.05)


def default_contrast_spec() -> dict[str, Any]:
    return {"min_body": MIN_WCAG_BODY, "min_large": MIN_WCAG_LARGE, "checks": []}


def _sanitize_string_list(value: object) -> object:
    if isinstance(value, (list, tuple)):
        return [
            redact_report_text(item) if isinstance(item, str) else item for item in value
        ]
    return value


@dataclass
class TemplateTokens(DesignModel):
    """模板/风格包的解析后设计 token（语义化、不含坐标）。"""

    palette: dict[str, str]
    fonts: dict[str, Any]
    type_scale: dict[str, float]
    type_ratio: float
    grid: dict[str, Any]
    spacing: dict[str, float]
    radius: dict[str, float]
    hairline_pt: float
    line_rules: list[str]
    canvas_width_in: float = 13.333
    canvas_height_in: float = 7.5
    contrast: dict[str, Any] = field(default_factory=default_contrast_spec)
    schema_version: int = DESIGN_TOKENS_SCHEMA_VERSION

    def __post_init__(self) -> None:
        if isinstance(self.palette, Mapping):
            normalized: dict[str, Any] = {}
            for key, value in self.palette.items():
                if isinstance(key, str) and isinstance(value, str):
                    normalized[key] = normalize_hex_color(value, f"palette.{key}")
                else:
                    normalized[key] = value
            object.__setattr__(self, "palette", normalized)
        if isinstance(self.fonts, Mapping) and isinstance(self.fonts.get("strategy"), str):
            fonts_copy = dict(self.fonts)
            fonts_copy["strategy"] = redact_report_text(str(fonts_copy["strategy"]))
            object.__setattr__(self, "fonts", fonts_copy)
        if isinstance(self.line_rules, (list, tuple)):
            object.__setattr__(self, "line_rules", _sanitize_string_list(self.line_rules))
        super().__post_init__()

    def validate(self) -> None:
        ensure_int(self.schema_version, "schema_version")
        if self.schema_version != DESIGN_TOKENS_SCHEMA_VERSION:
            raise DesignValidationError(
                f"不支持的 tokens schema_version={self.schema_version}，"
                f"仅支持 {DESIGN_TOKENS_SCHEMA_VERSION}",
                field="schema_version",
            )
        palette = ensure_mapping(self.palette, "palette")
        ensure_keys(palette, "palette", required=PALETTE_KEYS, allowed=PALETTE_KEYS)
        for key in PALETTE_KEYS:
            normalized = normalize_hex_color(palette[key], f"palette.{key}")
            if normalized != palette[key]:
                object.__setattr__(self, "palette", {**self.palette, key: normalized})

        fonts = ensure_mapping(self.fonts, "fonts")
        ensure_keys(fonts, "fonts", required=FONT_TOKEN_KEYS, allowed=FONT_TOKEN_KEYS)
        for key in FONT_ROLE_KEYS:
            name = ensure_str(fonts[key], f"fonts.{key}")
            if not is_font_family_allowed(name):
                raise DesignValidationError(
                    "字体必须在 Microsoft YaHei/微软雅黑体系内", field=f"fonts.{key}"
                )
        for key in ("allowed", "fallbacks"):
            values = ensure_sequence(fonts[key], f"fonts.{key}")
            if len(values) == 0:
                raise DesignValidationError("字体列表不得为空", field=f"fonts.{key}")
            for idx, item in enumerate(values):
                name = ensure_str(item, f"fonts.{key}[{idx}]")
                if not is_font_family_allowed(name):
                    raise DesignValidationError(
                        "字体回退必须在 Microsoft YaHei/微软雅黑体系内",
                        field=f"fonts.{key}[{idx}]",
                    )
        ensure_str(fonts["strategy"], "fonts.strategy")

        scale = ensure_mapping(self.type_scale, "type_scale")
        ensure_keys(scale, "type_scale", required=TYPE_SCALE_KEYS, allowed=TYPE_SCALE_KEYS)
        for key in TYPE_SCALE_KEYS:
            value = ensure_float(scale[key], f"type_scale.{key}", minimum=13.0, maximum=200.0)
            if key == "body" and value < 18.0:
                raise DesignValidationError(
                    "正文字号不得低于投影级下限 18pt", field="type_scale.body"
                )
        ensure_float(self.type_ratio, "type_ratio", minimum=1.1, maximum=3.0)

        width = ensure_float(self.canvas_width_in, "canvas_width_in", minimum=1.0, maximum=100.0)
        height = ensure_float(
            self.canvas_height_in, "canvas_height_in", minimum=1.0, maximum=100.0
        )

        grid = ensure_mapping(self.grid, "grid")
        ensure_keys(grid, "grid", required=GRID_KEYS, allowed=GRID_KEYS)
        ensure_int(grid["columns"], "grid.columns", minimum=1, maximum=24)
        margin_x = ensure_float(
            grid["margin_x_in"], "grid.margin_x_in", exclusive_minimum=0.0, maximum=10.0
        )
        margin_y = ensure_float(
            grid["margin_y_in"], "grid.margin_y_in", exclusive_minimum=0.0, maximum=10.0
        )
        ensure_float(grid["gutter_in"], "grid.gutter_in", minimum=0.0, maximum=5.0)
        ensure_float(
            grid["baseline_in"], "grid.baseline_in", exclusive_minimum=0.0, maximum=2.0
        )
        if margin_x * 2 >= width:
            raise DesignValidationError(
                "左右边距之和必须小于画布宽度", field="grid.margin_x_in"
            )
        if margin_y * 2 >= height:
            raise DesignValidationError(
                "上下边距之和必须小于画布高度", field="grid.margin_y_in"
            )

        spacing = ensure_mapping(self.spacing, "spacing")
        ensure_keys(spacing, "spacing", required=SPACING_KEYS, allowed=SPACING_KEYS)
        previous = 0.0
        for key in SPACING_KEYS:
            value = ensure_float(
                spacing[key], f"spacing.{key}", exclusive_minimum=0.0, maximum=5.0
            )
            if value <= previous:
                raise DesignValidationError(
                    "间距阶梯必须严格递增（xs < sm < md < lg < xl）", field=f"spacing.{key}"
                )
            previous = value

        radius = ensure_mapping(self.radius, "radius")
        ensure_keys(radius, "radius", required=RADIUS_KEYS, allowed=RADIUS_KEYS)
        for key in RADIUS_KEYS:
            value = ensure_float(radius[key], f"radius.{key}", minimum=0.0, maximum=5.0)
            if key == "none" and value != 0.0:
                raise DesignValidationError("radius.none 必须为 0", field="radius.none")
        ensure_float(self.hairline_pt, "hairline_pt", minimum=0.25, maximum=6.0)

        rules = ensure_sequence(self.line_rules, "line_rules")
        if len(rules) == 0:
            raise DesignValidationError("line_rules 不得为空", field="line_rules")
        for idx, rule in enumerate(rules):
            ensure_str(rule, f"line_rules[{idx}]")

        contrast = ensure_mapping(self.contrast, "contrast")
        ensure_keys(contrast, "contrast", required=CONTRAST_KEYS, allowed=CONTRAST_KEYS)
        min_body = ensure_float(
            contrast["min_body"], "contrast.min_body", minimum=MIN_WCAG_BODY, maximum=21.0
        )
        min_large = ensure_float(
            contrast["min_large"],
            "contrast.min_large",
            minimum=MIN_WCAG_LARGE,
            maximum=min_body,
        )
        checks = ensure_sequence(contrast["checks"], "contrast.checks")
        for idx, raw_check in enumerate(checks):
            field_name = f"contrast.checks[{idx}]"
            check = ensure_mapping(raw_check, field_name)
            ensure_keys(
                check, field_name, required=CONTRAST_CHECK_KEYS, allowed=CONTRAST_CHECK_KEYS
            )
            foreground = ensure_str(check["foreground"], f"{field_name}.foreground")
            background = ensure_str(check["background"], f"{field_name}.background")
            if foreground not in PALETTE_KEYS:
                raise DesignValidationError(
                    f"未知 palette token {foreground!r}", field=f"{field_name}.foreground"
                )
            if background not in PALETTE_KEYS:
                raise DesignValidationError(
                    f"未知 palette token {background!r}", field=f"{field_name}.background"
                )
            minimum = ensure_float(
                check["minimum"],
                f"{field_name}.minimum",
                minimum=min_large,
                maximum=21.0,
            )
            ratio = contrast_ratio(palette[foreground], palette[background])
            if ratio + 1e-9 < minimum:
                raise DesignValidationError(
                    f"颜色对比度不足：{foreground}/{background} 实际 {ratio:.2f} < {minimum:.2f}",
                    field=field_name,
                )

    def to_dict(self) -> dict[str, Any]:
        payload: dict[str, Any] = {
            "schema_version": self.schema_version,
            "palette": {key: self.palette[key] for key in PALETTE_KEYS},
            "fonts": {
                "body": self.fonts["body"],
                "display": self.fonts["display"],
                "mono": self.fonts["mono"],
                "allowed": list(self.fonts["allowed"]),
                "fallbacks": list(self.fonts["fallbacks"]),
                "strategy": self.fonts["strategy"],
            },
            "type_scale": {key: float(self.type_scale[key]) for key in TYPE_SCALE_KEYS},
            "type_ratio": float(self.type_ratio),
            "grid": {
                "columns": int(self.grid["columns"]),
                "margin_x_in": float(self.grid["margin_x_in"]),
                "margin_y_in": float(self.grid["margin_y_in"]),
                "gutter_in": float(self.grid["gutter_in"]),
                "baseline_in": float(self.grid["baseline_in"]),
            },
            "spacing": {key: float(self.spacing[key]) for key in SPACING_KEYS},
            "radius": {key: float(self.radius[key]) for key in RADIUS_KEYS},
            "hairline_pt": float(self.hairline_pt),
            "line_rules": list(self.line_rules),
            "canvas_width_in": float(self.canvas_width_in),
            "canvas_height_in": float(self.canvas_height_in),
            "contrast": {
                "min_body": float(self.contrast["min_body"]),
                "min_large": float(self.contrast["min_large"]),
                "checks": [
                    {
                        "foreground": check["foreground"],
                        "background": check["background"],
                        "minimum": float(check["minimum"]),
                    }
                    for check in self.contrast["checks"]
                ],
            },
        }
        cleaned = sanitize_json_value(payload, "tokens")
        if not isinstance(cleaned, dict):
            raise DesignValidationError("tokens 必须序列化为对象", field="tokens")
        return cleaned

    @classmethod
    def from_dict(cls, data: Mapping[str, Any]) -> Self:
        allowed = (
            "schema_version",
            "palette",
            "fonts",
            "type_scale",
            "type_ratio",
            "grid",
            "spacing",
            "radius",
            "hairline_pt",
            "line_rules",
            "canvas_width_in",
            "canvas_height_in",
            "contrast",
        )
        ensure_keys(
            data,
            "tokens",
            required=(
                "palette",
                "fonts",
                "type_scale",
                "type_ratio",
                "grid",
                "spacing",
                "radius",
                "hairline_pt",
                "line_rules",
            ),
            allowed=allowed,
        )
        palette_raw = ensure_mapping(data["palette"], "tokens.palette")
        palette = {
            str(key): normalize_hex_color(value, f"tokens.palette.{key}")
            for key, value in palette_raw.items()
        }
        fonts_raw = ensure_mapping(data["fonts"], "tokens.fonts")
        ensure_keys(fonts_raw, "tokens.fonts", required=FONT_TOKEN_KEYS, allowed=FONT_TOKEN_KEYS)
        fonts: dict[str, Any] = {
            key: ensure_str(fonts_raw[key], f"tokens.fonts.{key}")
            for key in FONT_ROLE_KEYS
        }
        fonts["allowed"] = [
            ensure_str(item, f"tokens.fonts.allowed[{idx}]")
            for idx, item in enumerate(
                ensure_sequence(fonts_raw["allowed"], "tokens.fonts.allowed")
            )
        ]
        fonts["fallbacks"] = [
            ensure_str(item, f"tokens.fonts.fallbacks[{idx}]")
            for idx, item in enumerate(
                ensure_sequence(fonts_raw["fallbacks"], "tokens.fonts.fallbacks")
            )
        ]
        fonts["strategy"] = ensure_str(fonts_raw["strategy"], "tokens.fonts.strategy")

        scale_raw = ensure_mapping(data["type_scale"], "tokens.type_scale")
        ensure_keys(
            scale_raw,
            "tokens.type_scale",
            required=TYPE_SCALE_KEYS,
            allowed=TYPE_SCALE_KEYS,
        )
        type_scale = {
            key: ensure_float(scale_raw[key], f"tokens.type_scale.{key}")
            for key in TYPE_SCALE_KEYS
        }

        grid_raw = ensure_mapping(data["grid"], "tokens.grid")
        ensure_keys(grid_raw, "tokens.grid", required=GRID_KEYS, allowed=GRID_KEYS)
        grid: dict[str, Any] = {
            "columns": ensure_int(grid_raw["columns"], "tokens.grid.columns"),
            "margin_x_in": ensure_float(grid_raw["margin_x_in"], "tokens.grid.margin_x_in"),
            "margin_y_in": ensure_float(grid_raw["margin_y_in"], "tokens.grid.margin_y_in"),
            "gutter_in": ensure_float(grid_raw["gutter_in"], "tokens.grid.gutter_in"),
            "baseline_in": ensure_float(grid_raw["baseline_in"], "tokens.grid.baseline_in"),
        }

        spacing_raw = ensure_mapping(data["spacing"], "tokens.spacing")
        ensure_keys(spacing_raw, "tokens.spacing", required=SPACING_KEYS, allowed=SPACING_KEYS)
        spacing = {
            key: ensure_float(spacing_raw[key], f"tokens.spacing.{key}") for key in SPACING_KEYS
        }

        radius_raw = ensure_mapping(data["radius"], "tokens.radius")
        ensure_keys(radius_raw, "tokens.radius", required=RADIUS_KEYS, allowed=RADIUS_KEYS)
        radius = {
            key: ensure_float(radius_raw[key], f"tokens.radius.{key}") for key in RADIUS_KEYS
        }

        line_rules = [
            ensure_str(item, f"tokens.line_rules[{idx}]")
            for idx, item in enumerate(ensure_sequence(data["line_rules"], "tokens.line_rules"))
        ]
        contrast_raw = data.get("contrast")
        if contrast_raw is None:
            contrast = default_contrast_spec()
        else:
            contrast_map = ensure_mapping(contrast_raw, "tokens.contrast")
            ensure_keys(
                contrast_map,
                "tokens.contrast",
                required=CONTRAST_KEYS,
                allowed=CONTRAST_KEYS,
            )
            checks = []
            for idx, raw_check in enumerate(
                ensure_sequence(contrast_map["checks"], "tokens.contrast.checks")
            ):
                field_name = f"tokens.contrast.checks[{idx}]"
                check = ensure_mapping(raw_check, field_name)
                ensure_keys(
                    check,
                    field_name,
                    required=CONTRAST_CHECK_KEYS,
                    allowed=CONTRAST_CHECK_KEYS,
                )
                checks.append(
                    {
                        "foreground": ensure_str(check["foreground"], f"{field_name}.foreground"),
                        "background": ensure_str(check["background"], f"{field_name}.background"),
                        "minimum": ensure_float(check["minimum"], f"{field_name}.minimum"),
                    }
                )
            contrast = {
                "min_body": ensure_float(contrast_map["min_body"], "tokens.contrast.min_body"),
                "min_large": ensure_float(
                    contrast_map["min_large"], "tokens.contrast.min_large"
                ),
                "checks": checks,
            }

        return cls(
            palette=palette,
            fonts=fonts,
            type_scale=type_scale,
            type_ratio=ensure_float(data["type_ratio"], "tokens.type_ratio"),
            grid=grid,
            spacing=spacing,
            radius=radius,
            hairline_pt=ensure_float(data["hairline_pt"], "tokens.hairline_pt"),
            line_rules=line_rules,
            canvas_width_in=ensure_float(
                data.get("canvas_width_in", 13.333), "tokens.canvas_width_in"
            ),
            canvas_height_in=ensure_float(
                data.get("canvas_height_in", 7.5), "tokens.canvas_height_in"
            ),
            contrast=contrast,
            schema_version=ensure_int(
                data.get("schema_version", DESIGN_TOKENS_SCHEMA_VERSION),
                "tokens.schema_version",
            ),
        )


__all__ = [
    "CONTRAST_CHECK_KEYS",
    "CONTRAST_KEYS",
    "DESIGN_TOKENS_SCHEMA_VERSION",
    "FONT_ROLE_KEYS",
    "FONT_TOKEN_KEYS",
    "GRID_KEYS",
    "MIN_WCAG_BODY",
    "MIN_WCAG_LARGE",
    "PALETTE_KEYS",
    "RADIUS_KEYS",
    "SPACING_KEYS",
    "TYPE_SCALE_KEYS",
    "TemplateTokens",
    "contrast_ratio",
    "default_contrast_spec",
    "hex_to_rgb",
    "normalize_hex_color",
    "relative_luminance",
]
