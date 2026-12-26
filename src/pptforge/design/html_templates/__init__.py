"""HTML 风格模板 token（STYLE-002）：三套视觉方向的字体栈、字阶倍率、版式常量。

现有 AESTH-004 ``stylepacks`` 负责色板/字号/栅格/间距/规则的语义约束（PPTX 字体
统一为 Microsoft YaHei）；本子包只补充 **HTML 渲染专用** 的数值与字体栈：
- 字体栈只写 OFL/系统字体名与 fallback，不打包字体、不联网；
- 字阶由 stylepack ``tokens.type_scale`` × ``type_multipliers`` 推导（1920×1080
  画布上 1pt = 2px），模板不私自覆盖 token 字号；
- 版式常量（页脚/结论带/图框/栏数等）全部在 JSON 中声明，Python 代码不散落颜色/字号。

未知风格显式抛 ``StylePackNotFoundError``；模板 JSON 结构非法抛
``StylePackValidationError``，不静默降级。
"""

from __future__ import annotations

import json
import re
from collections.abc import Mapping
from dataclasses import dataclass
from pathlib import Path
from typing import Any, Self

from pptforge.design.errors import (
    DesignValidationError,
    StylePackNotFoundError,
    StylePackValidationError,
)
from pptforge.design.models import DesignModel
from pptforge.design.tokens import PALETTE_KEYS, TYPE_SCALE_KEYS
from pptforge.design.validation import (
    ensure_bool,
    ensure_float,
    ensure_int,
    ensure_keys,
    ensure_mapping,
    ensure_sequence,
    ensure_str,
)

HTML_TEMPLATE_SCHEMA_VERSION = 1
HTML_TEMPLATES_DIR = Path(__file__).resolve().parent
HTML_FONT_ROLES: tuple[str, ...] = ("display", "body", "mono")
HTML_FONT_WEIGHT_KEYS: tuple[str, ...] = (
    "display",
    "heading",
    "body",
    "mono",
    "strong",
    "label",
)
HTML_DENSITY_KEYS: tuple[str, ...] = ("compact", "standard", "airy")
HTML_LAYOUT_KEYS: tuple[str, ...] = (
    "header_top_px",
    "page_number_top_right",
    "page_number_width_px",
    "footer_y_px",
    "content_bottom_px",
    "band_top_px",
    "band_height_px",
    "band_full_bleed",
    "frame_enabled",
    "frame_inset_px",
    "grid_step_px",
    "grid_color_token",
    "grid_alpha",
    "top_rule_y_px",
    "top_rule_height_px",
    "masthead_rule_y_px",
    "masthead_rule_gap_px",
    "cover_title_top_px",
    "cover_panel_top_px",
    "cover_panel_height_px",
    "cover_panel_cols",
    "section_top_px",
    "sidebar_cols",
    "agenda_panel_cols",
    "bullets_columns",
    "cards_columns",
    "stat_columns",
    "column_gap_px",
    "row_gap_px",
)
_LAYOUT_BOOL_KEYS: frozenset[str] = frozenset(
    {"page_number_top_right", "band_full_bleed", "frame_enabled"}
)
_LAYOUT_PALETTE_KEYS: frozenset[str] = frozenset({"grid_color_token"})
_LAYOUT_FLOAT_KEYS: frozenset[str] = frozenset({"grid_alpha"})
_LAYOUT_COLUMN_KEYS: frozenset[str] = frozenset(
    {
        "cover_panel_cols",
        "sidebar_cols",
        "agenda_panel_cols",
        "bullets_columns",
        "cards_columns",
        "stat_columns",
    }
)
_TOP_KEYS: tuple[str, ...] = (
    "schema_version",
    "style_id",
    "version",
    "provenance",
    "fonts",
    "font_weights",
    "type_multipliers",
    "layout",
    "density",
)
_STYLE_ID_RE = re.compile(r"^[a-z][a-z0-9_-]*$")
_SEMVER_RE = re.compile(r"^[0-9]+\.[0-9]+\.[0-9]+$")
_FONT_NAME_RE = re.compile(r"^[A-Za-z0-9\u4e00-\u9fff][A-Za-z0-9\u4e00-\u9fff ._-]*$")
_GENERIC_FAMILIES = frozenset({"serif", "sans-serif", "monospace", "system-ui"})
_CJK_FALLBACK_MARKERS: tuple[str, ...] = (
    "Microsoft YaHei",
    "Noto",
    "Source Han",
    "微软雅黑",
)


@dataclass
class HtmlTemplate(DesignModel):
    """一套 HTML 视觉模板的加载后 token（不含颜色——颜色来自 stylepack）。"""

    style_id: str
    version: str
    provenance: str
    fonts: dict[str, tuple[str, ...]]
    font_weights: dict[str, int]
    type_multipliers: dict[str, float]
    layout: dict[str, Any]
    density: dict[str, float]
    schema_version: int = HTML_TEMPLATE_SCHEMA_VERSION

    def validate(self) -> None:
        ensure_int(self.schema_version, "schema_version")
        if self.schema_version != HTML_TEMPLATE_SCHEMA_VERSION:
            raise DesignValidationError(
                f"不支持的 html template schema_version={self.schema_version}，"
                f"仅支持 {HTML_TEMPLATE_SCHEMA_VERSION}",
                field="schema_version",
            )
        style_id = ensure_str(self.style_id, "style_id")
        if not _STYLE_ID_RE.match(style_id):
            raise DesignValidationError("style_id 非法", field="style_id")
        version = ensure_str(self.version, "version")
        if not _SEMVER_RE.match(version):
            raise DesignValidationError("version 必须为 x.y.z 语义化版本", field="version")
        ensure_str(self.provenance, "provenance")

        fonts_raw = ensure_mapping(self.fonts, "fonts")
        ensure_keys(fonts_raw, "fonts", required=HTML_FONT_ROLES, allowed=HTML_FONT_ROLES)
        fonts: dict[str, tuple[str, ...]] = {}
        for role in HTML_FONT_ROLES:
            families = ensure_sequence(fonts_raw[role], f"fonts.{role}")
            if len(families) < 2:
                raise DesignValidationError(
                    "字体栈至少需要主字体 + 显式 fallback", field=f"fonts.{role}"
                )
            cleaned: list[str] = []
            for idx, name in enumerate(families):
                value = ensure_str(name, f"fonts.{role}[{idx}]")
                if not _FONT_NAME_RE.match(value):
                    raise DesignValidationError(
                        "字体名只允许字母/数字/空格/点号/下划线/连字符",
                        field=f"fonts.{role}[{idx}]",
                    )
                if value not in _GENERIC_FAMILIES and len(cleaned) >= 1 and value == cleaned[0]:
                    raise DesignValidationError(
                        "字体栈不得重复主字体", field=f"fonts.{role}[{idx}]"
                    )
                cleaned.append(value)
            if cleaned[-1] not in _GENERIC_FAMILIES and cleaned[-1] not in {
                "sans-serif",
                "serif",
                "monospace",
            }:
                raise DesignValidationError(
                    "字体栈必须以通用族结尾（serif/sans-serif/monospace）",
                    field=f"fonts.{role}",
                )
            if not any(
                marker in name or name in marker
                for name in cleaned
                for marker in _CJK_FALLBACK_MARKERS
            ):
                raise DesignValidationError(
                    "字体栈必须包含 Microsoft YaHei / Noto / Source Han 中文 fallback",
                    field=f"fonts.{role}",
                )
            fonts[role] = tuple(cleaned)
        object.__setattr__(self, "fonts", fonts)

        weights_raw = ensure_mapping(self.font_weights, "font_weights")
        ensure_keys(
            weights_raw,
            "font_weights",
            required=HTML_FONT_WEIGHT_KEYS,
            allowed=HTML_FONT_WEIGHT_KEYS,
        )
        weights: dict[str, int] = {}
        for key in HTML_FONT_WEIGHT_KEYS:
            weight = ensure_int(weights_raw[key], f"font_weights.{key}", minimum=100, maximum=900)
            if weight % 100 != 0:
                raise DesignValidationError("字重必须为 100 的倍数", field=f"font_weights.{key}")
            weights[key] = weight
        object.__setattr__(self, "font_weights", weights)

        mult_raw = ensure_mapping(self.type_multipliers, "type_multipliers")
        ensure_keys(
            mult_raw,
            "type_multipliers",
            required=TYPE_SCALE_KEYS,
            allowed=TYPE_SCALE_KEYS,
        )
        multipliers: dict[str, float] = {}
        for key in TYPE_SCALE_KEYS:
            multipliers[key] = ensure_float(
                mult_raw[key], f"type_multipliers.{key}", minimum=0.5, maximum=4.0
            )
        object.__setattr__(self, "type_multipliers", multipliers)

        layout_raw = ensure_mapping(self.layout, "layout")
        ensure_keys(layout_raw, "layout", required=HTML_LAYOUT_KEYS, allowed=HTML_LAYOUT_KEYS)
        layout: dict[str, Any] = {}
        for key in HTML_LAYOUT_KEYS:
            raw_value = layout_raw[key]
            field_name = f"layout.{key}"
            if key in _LAYOUT_BOOL_KEYS:
                layout[key] = ensure_bool(raw_value, field_name)
            elif key in _LAYOUT_PALETTE_KEYS:
                token = ensure_str(raw_value, field_name)
                if token not in PALETTE_KEYS:
                    raise DesignValidationError(
                        f"未知 palette token {token!r}，可选 {PALETTE_KEYS}", field=field_name
                    )
                layout[key] = token
            elif key in _LAYOUT_FLOAT_KEYS:
                layout[key] = ensure_float(raw_value, field_name, minimum=0.0, maximum=1.0)
            elif key in _LAYOUT_COLUMN_KEYS:
                layout[key] = ensure_int(raw_value, field_name, minimum=1, maximum=12)
            else:
                layout[key] = ensure_int(raw_value, field_name, minimum=0, maximum=10000)
        if layout["bullets_columns"] > 6:
            raise DesignValidationError(
                "bullets_columns 不得超过 6", field="layout.bullets_columns"
            )
        if layout["cards_columns"] > 4:
            raise DesignValidationError("cards_columns 不得超过 4", field="layout.cards_columns")
        if layout["stat_columns"] > 4:
            raise DesignValidationError("stat_columns 不得超过 4", field="layout.stat_columns")
        if layout["page_number_top_right"] and layout["page_number_width_px"] <= 0:
            raise DesignValidationError(
                "page_number_top_right=true 时 page_number_width_px 必须 > 0",
                field="layout.page_number_width_px",
            )
        if layout["frame_enabled"] and layout["frame_inset_px"] <= 0:
            raise DesignValidationError(
                "frame_enabled=true 时 frame_inset_px 必须 > 0", field="layout.frame_inset_px"
            )
        if layout["grid_step_px"] > 0 and layout["grid_alpha"] <= 0.0:
            raise DesignValidationError(
                "grid_step_px > 0 时 grid_alpha 必须 > 0", field="layout.grid_alpha"
            )
        if layout["band_top_px"] + layout["band_height_px"] > 1080:
            raise DesignValidationError("结论带超出 1080 画布", field="layout.band_top_px")
        object.__setattr__(self, "layout", layout)

        density_raw = ensure_mapping(self.density, "density")
        ensure_keys(density_raw, "density", required=HTML_DENSITY_KEYS, allowed=HTML_DENSITY_KEYS)
        density = {
            key: ensure_float(density_raw[key], f"density.{key}", minimum=0.5, maximum=1.5)
            for key in HTML_DENSITY_KEYS
        }
        if not (density["compact"] < density["standard"] <= density["airy"]):
            raise DesignValidationError(
                "density 必须满足 compact < standard <= airy", field="density"
            )
        if abs(density["standard"] - 1.0) > 1e-9:
            raise DesignValidationError("density.standard 必须为 1.0", field="density.standard")
        object.__setattr__(self, "density", density)

    def to_dict(self) -> dict[str, Any]:
        return {
            "schema_version": self.schema_version,
            "style_id": self.style_id,
            "version": self.version,
            "provenance": self.provenance,
            "fonts": {role: list(self.fonts[role]) for role in HTML_FONT_ROLES},
            "font_weights": {key: self.font_weights[key] for key in HTML_FONT_WEIGHT_KEYS},
            "type_multipliers": {key: self.type_multipliers[key] for key in TYPE_SCALE_KEYS},
            "layout": {key: self.layout[key] for key in HTML_LAYOUT_KEYS},
            "density": {key: self.density[key] for key in HTML_DENSITY_KEYS},
        }

    @classmethod
    def from_dict(cls, data: Mapping[str, Any]) -> Self:
        try:
            mapping = ensure_mapping(data, "html_template")
            ensure_keys(mapping, "html_template", required=_TOP_KEYS, allowed=_TOP_KEYS)
            fonts_raw = ensure_mapping(mapping["fonts"], "html_template.fonts")
            ensure_keys(
                fonts_raw,
                "html_template.fonts",
                required=HTML_FONT_ROLES,
                allowed=HTML_FONT_ROLES,
            )
            weights_raw = ensure_mapping(mapping["font_weights"], "html_template.font_weights")
            ensure_keys(
                weights_raw,
                "html_template.font_weights",
                required=HTML_FONT_WEIGHT_KEYS,
                allowed=HTML_FONT_WEIGHT_KEYS,
            )
            multipliers_raw = ensure_mapping(
                mapping["type_multipliers"], "html_template.type_multipliers"
            )
            ensure_keys(
                multipliers_raw,
                "html_template.type_multipliers",
                required=TYPE_SCALE_KEYS,
                allowed=TYPE_SCALE_KEYS,
            )
            layout_raw = ensure_mapping(mapping["layout"], "html_template.layout")
            ensure_keys(
                layout_raw,
                "html_template.layout",
                required=HTML_LAYOUT_KEYS,
                allowed=HTML_LAYOUT_KEYS,
            )
            density_raw = ensure_mapping(mapping["density"], "html_template.density")
            ensure_keys(
                density_raw,
                "html_template.density",
                required=HTML_DENSITY_KEYS,
                allowed=HTML_DENSITY_KEYS,
            )
            template = cls(
                schema_version=ensure_int(
                    mapping["schema_version"], "html_template.schema_version"
                ),
                style_id=ensure_str(mapping["style_id"], "html_template.style_id"),
                version=ensure_str(mapping["version"], "html_template.version"),
                provenance=ensure_str(mapping["provenance"], "html_template.provenance"),
                fonts={
                    role: tuple(
                        ensure_str(item, f"html_template.fonts.{role}[{idx}]")
                        for idx, item in enumerate(
                            ensure_sequence(fonts_raw[role], f"html_template.fonts.{role}")
                        )
                    )
                    for role in HTML_FONT_ROLES
                },
                font_weights={
                    key: ensure_int(weights_raw[key], f"html_template.font_weights.{key}")
                    for key in HTML_FONT_WEIGHT_KEYS
                },
                type_multipliers={
                    key: ensure_float(
                        multipliers_raw[key],
                        f"html_template.type_multipliers.{key}",
                    )
                    for key in TYPE_SCALE_KEYS
                },
                layout=dict(layout_raw),
                density={
                    key: ensure_float(density_raw[key], f"html_template.density.{key}")
                    for key in HTML_DENSITY_KEYS
                },
            )
        except StylePackValidationError:
            raise
        except DesignValidationError as exc:
            raise StylePackValidationError(exc.message, field=exc.field) from exc
        return template


def list_html_templates() -> tuple[str, ...]:
    """列出可用 HTML 模板 id（按字典序，确定性）。"""
    if not HTML_TEMPLATES_DIR.is_dir():
        return ()
    return tuple(sorted(path.stem for path in HTML_TEMPLATES_DIR.glob("*.json") if path.is_file()))


def validate_html_template_data(data: Mapping[str, Any]) -> HtmlTemplate:
    if not isinstance(data, Mapping):
        raise StylePackValidationError("HTML 模板顶层必须是 JSON 对象", field="html_template")
    try:
        return HtmlTemplate.from_dict(data)
    except StylePackValidationError:
        raise
    except DesignValidationError as exc:
        raise StylePackValidationError(exc.message, field=exc.field) from exc


def load_html_template(style_id: str) -> HtmlTemplate:
    """加载内置 HTML 模板 token；未知风格显式抛 ``StylePackNotFoundError``。"""
    available = list_html_templates()
    if not isinstance(style_id, str) or not style_id.strip():
        raise StylePackNotFoundError(
            f"style_id 必须是非空字符串；可用 HTML 模板：{', '.join(available)}",
            field="style_id",
        )
    sid = style_id.strip()
    if sid not in available:
        raise StylePackNotFoundError(
            f"未知 HTML 模板风格 {style_id!r}；可用：{', '.join(available)}",
            field="style_id",
        )
    path = HTML_TEMPLATES_DIR / f"{sid}.json"
    try:
        raw = path.read_text(encoding="utf-8")
    except OSError as exc:
        raise StylePackNotFoundError(f"HTML 模板 {sid!r} 无法读取", field="style_id") from exc
    try:
        data = json.loads(raw)
    except json.JSONDecodeError as exc:
        raise StylePackValidationError(
            f"HTML 模板 {sid!r} 不是合法 JSON", field="html_template"
        ) from exc
    if not isinstance(data, Mapping):
        raise StylePackValidationError(f"HTML 模板 {sid!r} 顶层必须是对象", field="html_template")
    template = validate_html_template_data(data)
    if template.style_id != sid:
        raise StylePackValidationError(
            f"style_id={template.style_id!r} 与文件名 {sid!r} 不一致",
            field="html_template.style_id",
        )
    return template


__all__ = [
    "HTML_DENSITY_KEYS",
    "HTML_FONT_ROLES",
    "HTML_FONT_WEIGHT_KEYS",
    "HTML_LAYOUT_KEYS",
    "HTML_TEMPLATES_DIR",
    "HTML_TEMPLATE_SCHEMA_VERSION",
    "HtmlTemplate",
    "list_html_templates",
    "load_html_template",
    "validate_html_template_data",
]
