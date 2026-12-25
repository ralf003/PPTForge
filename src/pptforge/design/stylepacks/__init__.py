"""内置风格模板包（editorial / swiss / technical）加载与校验。

每套风格包是仓库自有 JSON 资产（MIT），只包含语义 token、版式目录、反 AI-slop
禁用清单与 review profile 映射，不包含外部图片/模板/字体文件，不散落硬编码坐标。
未知 style_id 显式抛出 ``StylePackNotFoundError``（ValueError 子类）；
token 非法或 WCAG 对比度不足抛出 ``StylePackValidationError``。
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
from pptforge.design.rules import KNOWN_RULE_IDS
from pptforge.design.tokens import (
    TemplateTokens,
    contrast_ratio,
)
from pptforge.design.validation import (
    ensure_bool,
    ensure_int,
    ensure_keys,
    ensure_mapping,
    ensure_sequence,
    ensure_str,
    redact_report_text,
    sanitize_json_value,
)

STYLEPACK_SCHEMA_VERSION = 1
STYLEPACKS_DIR = Path(__file__).resolve().parent
DEFAULT_STYLE_ID = "swiss"

REQUIRED_LAYOUT_TYPES: tuple[str, ...] = (
    "cover",
    "section",
    "content",
    "data",
    "chart",
    "table",
    "quote",
    "summary",
)
REQUIRED_ANTI_SLOP_IDS: tuple[str, ...] = (
    "SLOP001",
    "SLOP002",
    "SLOP003",
    "SLOP004",
    "SLOP005",
)
LAYOUT_DENSITIES: tuple[str, ...] = ("low", "medium", "high")
LAYOUT_SLOT_KINDS: tuple[str, ...] = (
    "heading",
    "text",
    "label",
    "panel",
    "number",
    "chart",
    "table",
    "quote",
    "footer",
)
_LAYOUT_KEYS: tuple[str, ...] = ("purpose", "density", "slots", "rules")
_SLOT_KEYS: tuple[str, ...] = (
    "slot",
    "kind",
    "required",
    "max_chars",
    "color_token",
    "surface_token",
    "size_token",
    "font_token",
)
_ANTI_SLOP_KEYS: tuple[str, ...] = ("rule_id", "name", "description", "severity")
_PROVENANCE_KEYS: tuple[str, ...] = (
    "license",
    "origin",
    "assets",
    "fonts_policy",
    "source",
)
_FORBIDDEN_COORD_KEYS: frozenset[str] = frozenset(
    {
        "x",
        "y",
        "left",
        "top",
        "right",
        "bottom",
        "width",
        "height",
        "bbox",
        "rect",
        "px",
        "pos_x",
        "pos_y",
    }
)

_STYLE_ID_RE = re.compile(r"^[a-z][a-z0-9_-]*$")
_SEMVER_RE = re.compile(r"^[0-9]+\.[0-9]+\.[0-9]+$")

REQUIRED_CONTRAST_CHECKS: tuple[tuple[str, str, float], ...] = (
    ("ink", "background", 4.5),
    ("ink", "surface", 4.5),
    ("muted", "background", 4.5),
    ("on_accent", "accent", 4.5),
    ("accent", "background", 3.0),
)


def _check_no_coordinates(value: object, field_name: str) -> None:
    if isinstance(value, Mapping):
        for key, item in value.items():
            if not isinstance(key, str):
                raise DesignValidationError("键必须为字符串", field=field_name)
            if key.casefold() in _FORBIDDEN_COORD_KEYS:
                raise DesignValidationError(
                    f"版式目录不得包含硬编码坐标键 {key!r}（只允许语义槽位）",
                    field=f"{field_name}.{key}",
                )
            _check_no_coordinates(item, f"{field_name}.{key}")
    elif isinstance(value, (list, tuple)):
        for idx, item in enumerate(value):
            _check_no_coordinates(item, f"{field_name}[{idx}]")


def _validate_layouts(
    layouts: object, tokens: TemplateTokens, field_name: str = "layouts"
) -> dict[str, dict[str, Any]]:
    mapping = ensure_mapping(layouts, field_name)
    if len(mapping) == 0:
        raise DesignValidationError("layouts 不得为空", field=field_name)
    missing = [kind for kind in REQUIRED_LAYOUT_TYPES if kind not in mapping]
    if missing:
        raise DesignValidationError(
            f"版式目录缺少必需语义类型 {missing}", field=field_name
        )
    _check_no_coordinates(mapping, field_name)
    normalized: dict[str, dict[str, Any]] = {}
    for name in sorted(mapping.keys()):
        entry_field = f"{field_name}.{name}"
        entry = ensure_mapping(mapping[name], entry_field)
        ensure_keys(entry, entry_field, required=_LAYOUT_KEYS, allowed=_LAYOUT_KEYS)
        purpose = ensure_str(entry["purpose"], f"{entry_field}.purpose")
        density = ensure_str(entry["density"], f"{entry_field}.density")
        if density not in LAYOUT_DENSITIES:
            raise DesignValidationError(
                f"未知密度 {density!r}，可选 {LAYOUT_DENSITIES}", field=f"{entry_field}.density"
            )
        raw_slots = ensure_sequence(entry["slots"], f"{entry_field}.slots")
        if len(raw_slots) == 0:
            raise DesignValidationError("slots 不得为空", field=f"{entry_field}.slots")
        slots: list[dict[str, Any]] = []
        seen_slots: set[str] = set()
        for idx, raw_slot in enumerate(raw_slots):
            slot_field = f"{entry_field}.slots[{idx}]"
            slot = ensure_mapping(raw_slot, slot_field)
            ensure_keys(
                slot,
                slot_field,
                required=("slot", "kind"),
                allowed=_SLOT_KEYS,
            )
            slot_name = ensure_str(slot["slot"], f"{slot_field}.slot")
            if slot_name in seen_slots:
                raise DesignValidationError(
                    f"同页槽位名重复：{slot_name!r}", field=f"{slot_field}.slot"
                )
            seen_slots.add(slot_name)
            kind = ensure_str(slot["kind"], f"{slot_field}.kind")
            if kind not in LAYOUT_SLOT_KINDS:
                raise DesignValidationError(
                    f"未知槽位类型 {kind!r}，可选 {LAYOUT_SLOT_KINDS}", field=f"{slot_field}.kind"
                )
            normalized_slot: dict[str, Any] = {"slot": slot_name, "kind": kind}
            if "required" in slot:
                normalized_slot["required"] = ensure_bool(
                    slot["required"], f"{slot_field}.required"
                )
            if "max_chars" in slot:
                normalized_slot["max_chars"] = ensure_int(
                    slot["max_chars"], f"{slot_field}.max_chars", minimum=1, maximum=1000
                )
            for key, valid in (
                ("color_token", tokens.palette),
                ("surface_token", tokens.palette),
                ("size_token", tokens.type_scale),
            ):
                if key in slot:
                    token_name = ensure_str(slot[key], f"{slot_field}.{key}")
                    if token_name not in valid:
                        raise DesignValidationError(
                            f"未知 token {token_name!r}", field=f"{slot_field}.{key}"
                        )
                    normalized_slot[key] = token_name
            if "font_token" in slot:
                font_token = ensure_str(slot["font_token"], f"{slot_field}.font_token")
                if font_token not in ("body", "display", "mono"):
                    raise DesignValidationError(
                        "font_token 只能为 body/display/mono",
                        field=f"{slot_field}.font_token",
                    )
                normalized_slot["font_token"] = font_token
            slots.append(normalized_slot)
        raw_rules = ensure_sequence(entry["rules"], f"{entry_field}.rules")
        if len(raw_rules) == 0:
            raise DesignValidationError("适用规则不得为空", field=f"{entry_field}.rules")
        rules = [
            ensure_str(item, f"{entry_field}.rules[{idx}]")
            for idx, item in enumerate(raw_rules)
        ]
        normalized[name] = {
            "purpose": purpose,
            "density": density,
            "slots": slots,
            "rules": rules,
        }
    return normalized


def _validate_anti_slop(anti_slop: object) -> list[dict[str, Any]]:
    items = ensure_sequence(anti_slop, "anti_slop")
    if len(items) == 0:
        raise DesignValidationError("anti_slop 不得为空", field="anti_slop")
    normalized: list[dict[str, Any]] = []
    seen: set[str] = set()
    for idx, raw in enumerate(items):
        field_name = f"anti_slop[{idx}]"
        entry = ensure_mapping(raw, field_name)
        ensure_keys(
            entry,
            field_name,
            required=_ANTI_SLOP_KEYS,
            allowed=_ANTI_SLOP_KEYS,
        )
        rule_id = ensure_str(entry["rule_id"], f"{field_name}.rule_id")
        if rule_id not in KNOWN_RULE_IDS:
            raise DesignValidationError(f"未知规则码 {rule_id!r}", field=f"{field_name}.rule_id")
        if rule_id in seen:
            raise DesignValidationError(f"重复的规则码 {rule_id!r}", field="anti_slop")
        seen.add(rule_id)
        name = ensure_str(entry["name"], f"{field_name}.name")
        description = ensure_str(entry["description"], f"{field_name}.description")
        severity = ensure_str(entry["severity"], f"{field_name}.severity")
        if severity != "redline":
            raise DesignValidationError(
                "anti_slop 禁用项必须为 redline", field=f"{field_name}.severity"
            )
        normalized.append(
            {
                "rule_id": rule_id,
                "name": name,
                "description": description,
                "severity": severity,
            }
        )
    missing = [rid for rid in REQUIRED_ANTI_SLOP_IDS if rid not in seen]
    if missing:
        raise DesignValidationError(
            f"anti_slop 缺少必需规则 {missing}", field="anti_slop"
        )
    return sorted(normalized, key=lambda item: item["rule_id"])


def _validate_provenance(provenance: object) -> dict[str, str]:
    mapping = ensure_mapping(provenance, "provenance")
    ensure_keys(
        mapping,
        "provenance",
        required=_PROVENANCE_KEYS,
        allowed=_PROVENANCE_KEYS,
    )
    out: dict[str, str] = {}
    for key in _PROVENANCE_KEYS:
        value = ensure_str(mapping[key], f"provenance.{key}")
        if key == "license" and value != "MIT":
            raise DesignValidationError(
                "内置风格包必须使用与仓库兼容的 MIT 许可证", field="provenance.license"
            )
        out[key] = redact_report_text(value)
    return out


def _verify_required_contrast(tokens: TemplateTokens) -> None:
    declared: dict[tuple[str, str], float] = {}
    for check in tokens.contrast.get("checks", []):
        pair = (str(check["foreground"]), str(check["background"]))
        declared[pair] = max(declared.get(pair, 0.0), float(check["minimum"]))
    for foreground, background, minimum in REQUIRED_CONTRAST_CHECKS:
        declared_min = declared.get((foreground, background), 0.0)
        actual = contrast_ratio(tokens.palette[foreground], tokens.palette[background])
        if declared_min + 1e-9 < minimum or actual + 1e-9 < minimum:
            raise DesignValidationError(
                f"WCAG 对比度校验失败：{foreground}/{background} 要求 ≥{minimum:.2f}，"
                f"声明 {declared_min:.2f}，实际 {actual:.2f}",
                field="tokens.contrast",
            )


@dataclass
class StylePack(DesignModel):
    """一套内置风格模板包（token + 版式目录 + 反 AI-slop + provenance）。"""

    style_id: str
    version: str
    display_name: str
    description: str
    review_profile_id: str
    tokens: TemplateTokens
    layouts: dict[str, dict[str, Any]]
    anti_slop: list[dict[str, Any]]
    style_bans: list[str]
    provenance: dict[str, str]
    schema_version: int = STYLEPACK_SCHEMA_VERSION

    def validate(self) -> None:
        ensure_int(self.schema_version, "schema_version")
        if self.schema_version != STYLEPACK_SCHEMA_VERSION:
            raise DesignValidationError(
                f"不支持的 stylepack schema_version={self.schema_version}，"
                f"仅支持 {STYLEPACK_SCHEMA_VERSION}",
                field="schema_version",
            )
        ensure_str(self.style_id, "style_id")
        if not _STYLE_ID_RE.match(self.style_id):
            raise DesignValidationError(
                "style_id 只允许小写字母、数字、下划线和连字符", field="style_id"
            )
        ensure_str(self.version, "version")
        if not _SEMVER_RE.match(self.version):
            raise DesignValidationError("version 必须为 x.y.z 语义化版本", field="version")
        ensure_str(self.display_name, "display_name")
        ensure_str(self.description, "description")
        ensure_str(self.review_profile_id, "review_profile_id")

        if not isinstance(self.tokens, TemplateTokens):
            raise DesignValidationError("必须是 TemplateTokens", field="tokens")
        self.tokens.validate()
        _verify_required_contrast(self.tokens)
        validated_layouts = _validate_layouts(self.layouts, self.tokens)
        object.__setattr__(self, "layouts", validated_layouts)

        validated_slop = _validate_anti_slop(self.anti_slop)
        object.__setattr__(self, "anti_slop", validated_slop)

        bans = ensure_sequence(self.style_bans, "style_bans")
        if len(bans) == 0:
            raise DesignValidationError("style_bans 不得为空", field="style_bans")
        for idx, ban in enumerate(bans):
            ensure_str(ban, f"style_bans[{idx}]")

        provenance = _validate_provenance(self.provenance)
        object.__setattr__(self, "provenance", provenance)

        from pptforge.design.profiles import list_profiles, load_profile

        profiles = list_profiles()
        if self.review_profile_id not in profiles:
            raise DesignValidationError(
                f"未知 review profile {self.review_profile_id!r}；可选 {profiles}",
                field="review_profile_id",
            )
        profile = load_profile(self.review_profile_id)
        anti_ids = {item["rule_id"] for item in validated_slop}
        profile_redlines = profile.redline_rule_ids
        not_redline = sorted(anti_ids - profile_redlines)
        if not_redline:
            raise DesignValidationError(
                f"anti_slop 规则未列入映射 profile 红线：{not_redline}",
                field="anti_slop",
            )
        typography = profile.typography_constraints
        scale = self.tokens.type_scale
        if scale["footnote"] < typography.min_font_pt:
            raise DesignValidationError(
                "footnote 字号低于映射 profile 全稿下限",
                field="tokens.type_scale.footnote",
            )
        if scale["body"] < typography.min_body_pt:
            raise DesignValidationError(
                "body 字号低于映射 profile 正文下限", field="tokens.type_scale.body"
            )
        if scale["page_title"] < typography.min_title_pt:
            raise DesignValidationError(
                "page_title 字号低于映射 profile 标题下限",
                field="tokens.type_scale.page_title",
            )
        if scale["page_title"] / scale["body"] + 1e-9 < typography.min_title_body_ratio:
            raise DesignValidationError(
                "标题/正文比例低于映射 profile 下限",
                field="tokens.type_ratio",
            )
        if self.tokens.contrast["min_body"] + 1e-9 < profile.color_constraints.min_contrast_body:
            raise DesignValidationError(
                "body 对比度阈值低于映射 profile 要求", field="tokens.contrast.min_body"
            )
        if (
            self.tokens.contrast["min_large"] + 1e-9
            < profile.color_constraints.min_contrast_large
        ):
            raise DesignValidationError(
                "large 对比度阈值低于映射 profile 要求", field="tokens.contrast.min_large"
            )
        if 2 > profile.color_constraints.max_accent_colors:
            raise DesignValidationError(
                "风格包强调色数量超过映射 profile 上限", field="tokens.palette"
            )

    def to_dict(self) -> dict[str, Any]:
        layouts = _validate_layouts(self.layouts, self.tokens)
        anti_slop = _validate_anti_slop(self.anti_slop)
        provenance = _validate_provenance(self.provenance)
        payload: dict[str, Any] = {
            "schema_version": self.schema_version,
            "style_id": self.style_id,
            "version": self.version,
            "display_name": self.display_name,
            "description": self.description,
            "review_profile_id": self.review_profile_id,
            "provenance": {key: provenance[key] for key in _PROVENANCE_KEYS},
            "tokens": self.tokens.to_dict(),
            "layouts": layouts,
            "anti_slop": anti_slop,
            "style_bans": list(self.style_bans),
        }
        cleaned = sanitize_json_value(payload, "stylepack")
        if not isinstance(cleaned, dict):
            raise DesignValidationError("stylepack 必须序列化为对象", field="stylepack")
        return cleaned

    @classmethod
    def from_dict(cls, data: Mapping[str, Any]) -> Self:
        allowed = (
            "schema_version",
            "style_id",
            "version",
            "display_name",
            "description",
            "review_profile_id",
            "provenance",
            "tokens",
            "layouts",
            "anti_slop",
            "style_bans",
        )
        required = allowed[1:]
        ensure_keys(data, "stylepack", required=required, allowed=allowed)
        tokens = TemplateTokens.from_dict(
            ensure_mapping(data["tokens"], "stylepack.tokens")
        )
        layouts = _validate_layouts(
            ensure_mapping(data["layouts"], "stylepack.layouts"),
            tokens,
            field_name="stylepack.layouts",
        )
        anti_slop = _validate_anti_slop(data["anti_slop"])
        style_bans = [
            ensure_str(item, f"stylepack.style_bans[{idx}]")
            for idx, item in enumerate(
                ensure_sequence(data["style_bans"], "stylepack.style_bans")
            )
        ]
        provenance = _validate_provenance(data["provenance"])
        return cls(
            schema_version=ensure_int(
                data.get("schema_version", STYLEPACK_SCHEMA_VERSION),
                "stylepack.schema_version",
            ),
            style_id=ensure_str(data["style_id"], "stylepack.style_id"),
            version=ensure_str(data["version"], "stylepack.version"),
            display_name=ensure_str(data["display_name"], "stylepack.display_name"),
            description=ensure_str(data["description"], "stylepack.description"),
            review_profile_id=ensure_str(
                data["review_profile_id"], "stylepack.review_profile_id"
            ),
            tokens=tokens,
            layouts=layouts,
            anti_slop=anti_slop,
            style_bans=style_bans,
            provenance=provenance,
        )


def _wrap_validation_error(
    exc: DesignValidationError, prefix: str = ""
) -> StylePackValidationError:
    if isinstance(exc, StylePackValidationError):
        return exc
    message = f"{prefix}{exc.message}" if prefix else exc.message
    return StylePackValidationError(message, field=exc.field)


def validate_stylepack(stylepack: StylePack) -> StylePack:
    """校验已构造的 StylePack（token/WCAG/版式目录/review profile 映射）。"""
    if not isinstance(stylepack, StylePack):
        raise StylePackValidationError("必须是 StylePack", field="stylepack")
    try:
        stylepack.validate()
    except DesignValidationError as exc:
        raise _wrap_validation_error(exc) from exc
    return stylepack


def validate_stylepack_data(data: Mapping[str, Any]) -> StylePack:
    """校验风格包 JSON 数据（结构 + token + WCAG + 语义），返回 StylePack。"""
    if not isinstance(data, Mapping):
        raise StylePackValidationError("stylepack 顶层必须是 JSON 对象", field="stylepack")
    try:
        stylepack = StylePack.from_dict(data)
        return validate_stylepack(stylepack)
    except DesignValidationError as exc:
        raise _wrap_validation_error(exc) from exc


def list_stylepacks() -> tuple[str, ...]:
    """列出内置风格包 id（按字典序，确定性）。"""
    if not STYLEPACKS_DIR.is_dir():
        return ()
    return tuple(
        sorted(path.stem for path in STYLEPACKS_DIR.glob("*.json") if path.is_file())
    )


def get_stylepack(style_id: str) -> StylePack:
    """按 id 加载内置风格包；未知/空/路径串显式报错，不静默回退默认。"""
    available = list_stylepacks()
    if not isinstance(style_id, str) or not style_id.strip():
        raise StylePackNotFoundError(
            f"style_id 必须是非空字符串；内置可用：{', '.join(available)}",
            field="style_id",
        )
    sid = style_id.strip()
    if sid not in available:
        safe_id = redact_report_text(style_id)
        raise StylePackNotFoundError(
            f"未知 style_id {safe_id!r}；内置可用：{', '.join(available)}",
            field="style_id",
        )
    path = STYLEPACKS_DIR / f"{sid}.json"
    try:
        raw = path.read_text(encoding="utf-8")
    except OSError as exc:
        raise StylePackNotFoundError(f"内置风格包 {sid!r} 无法读取", field="style_id") from exc
    try:
        data = json.loads(raw)
    except json.JSONDecodeError as exc:
        raise StylePackValidationError(
            f"内置风格包 {sid!r} 不是合法 JSON", field="stylepack"
        ) from exc
    if not isinstance(data, Mapping):
        raise StylePackValidationError(
            f"内置风格包 {sid!r} 顶层必须是对象", field="stylepack"
        )
    stylepack = validate_stylepack_data(data)
    if stylepack.style_id != sid:
        raise StylePackValidationError(
            f"style_id={stylepack.style_id!r} 与文件名 {sid!r} 不一致",
            field="stylepack.style_id",
        )
    return stylepack


def load_stylepack(style_id: str) -> StylePack:
    """``get_stylepack`` 的别名。"""
    return get_stylepack(style_id)


def auto_select_style() -> str:
    """确定性自动选择：当前固定为默认主线 ``swiss``（不做内容猜测）。"""
    return DEFAULT_STYLE_ID


def resolve_stylepack(
    style_id: str | None = None, default_style: str | None = None
) -> StylePack:
    """解析风格包：显式 style_id > default_style > 自动选择；未知 id 显式报错。"""
    if style_id is not None:
        return get_stylepack(style_id)
    if default_style is not None:
        return get_stylepack(default_style)
    return get_stylepack(auto_select_style())


list_styles = list_stylepacks
get_style = get_stylepack
resolve_style = resolve_stylepack

__all__ = [
    "DEFAULT_STYLE_ID",
    "LAYOUT_DENSITIES",
    "LAYOUT_SLOT_KINDS",
    "REQUIRED_ANTI_SLOP_IDS",
    "REQUIRED_CONTRAST_CHECKS",
    "REQUIRED_LAYOUT_TYPES",
    "STYLEPACKS_DIR",
    "STYLEPACK_SCHEMA_VERSION",
    "StylePack",
    "auto_select_style",
    "get_style",
    "get_stylepack",
    "list_stylepacks",
    "list_styles",
    "load_stylepack",
    "resolve_style",
    "resolve_stylepack",
    "validate_stylepack",
    "validate_stylepack_data",
]
