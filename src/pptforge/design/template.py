"""设计来源解析器：用户模板 > 显式风格 > 源稿品牌 > 内置风格。

优先级严格固定：
1. ``user_template``：显式用户模板（继承母版/版式/主题色/字体策略/Logo/画布）；
2. ``user_style``：显式用户 ``style_id``（主题按内置风格，源稿 Logo 元数据可选保留）；
3. ``source_theme``：源 PPT 有效品牌主题（继承主题色/字体策略/母版/画布/Logo，
   但**不保留旧版式/旧布局**，布局按确定性骨架重建）；
4. ``preset_style``：内置风格包（``default_style`` 或确定性自动选择）。

错误语义：
- 模板/源稿文件不存在、非 .pptx、损坏、加密 → ``DesignInputError``（稳定 code），
  不静默换模板；输入文件只读。
- 未知 ``style_id``/``default_style`` → ``StylePackNotFoundError``（ValueError 子类）。
- 源稿仅 Office 默认无品牌主题/主题不可解析/空稿 → 回退内置预设并显式记录 warning。
- 报告/序列化统一脱敏：不保存内部绝对路径、用户名或密钥。
"""

from __future__ import annotations

import hashlib
import math
import re
import xml.etree.ElementTree as ET
import zipfile
from collections.abc import Mapping
from dataclasses import dataclass, field
from enum import StrEnum
from pathlib import Path
from typing import Any, Self

from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE
from pptx.presentation import Presentation as PptxPresentation

from pptforge.design.errors import DesignInputError, DesignValidationError
from pptforge.design.models import DEFAULT_PROFILE_ID, DesignModel, DesignProfile
from pptforge.design.profiles import list_profiles, load_profile
from pptforge.design.stylepacks import StylePack, get_stylepack, resolve_stylepack
from pptforge.design.template_master import (
    default_master_blueprint,
    extract_master_blueprint,
    normalize_master_blueprint,
)
from pptforge.design.tokens import (
    DESIGN_TOKENS_SCHEMA_VERSION,
    TemplateTokens,
    contrast_ratio,
    default_contrast_spec,
    normalize_hex_color,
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
from pptforge.theme import (
    DEFAULT_THEME,
    FONT_FAMILY,
    is_font_family_allowed,
    normalize_font_name,
)

DESIGN_SOURCE_SCHEMA_VERSION = 1
SOURCE_METADATA_SCHEMA_VERSION = 1
MAX_DESIGN_INPUT_BYTES = 100 * 1024 * 1024

_EMU_PER_INCH = 914400
_OLE_MAGIC = b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1"
_A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"
_THEME_REL_SUFFIX = "/theme"

_YAH_EI_ALIASES: tuple[str, ...] = (
    "Microsoft YaHei",
    "Microsoft YaHei UI",
    "微软雅黑",
    "微软雅黑 UI",
)
_FONT_SELECTION_ORDER: tuple[str, ...] = (
    "major_ea",
    "major_hans",
    "minor_ea",
    "minor_hans",
    "major_latin",
    "minor_latin",
    "major_cs",
    "minor_cs",
)
_SOURCE_KINDS: tuple[str, ...] = ("user_template", "source_deck", "none")
_LOGO_KEYS: tuple[str, ...] = ("present", "count", "locations", "media_sha256")
_LOGO_LOCATIONS: tuple[str, ...] = ("master", "layout", "slide")
_NOTICE_LEVELS: tuple[str, ...] = ("info", "warning")
_SOURCE_ID_RE = re.compile(r"^[a-z][a-z0-9_-]*$")
_SEMVER_RE = re.compile(r"^[0-9]+\.[0-9]+\.[0-9]+$")
_SHA256_RE = re.compile(r"^[0-9a-f]{64}$")
_NOTICE_CODE_RE = re.compile(r"^[A-Z]{2,8}[0-9]{3}$")

_OFFICE_SLOT_VALUES: dict[str, frozenset[str]] = {
    "dk1": frozenset({"000000"}),
    "lt1": frozenset({"FFFFFF"}),
    "dk2": frozenset({"1F497D", "44546A", "0E2841", "0F243E", "1F3864"}),
    "lt2": frozenset({"EEECE1", "E7E6E6", "E8E8E8", "E9E9E9", "F2F2F2"}),
    "accent1": frozenset({"4F81BD", "4472C4", "156082", "0070C0"}),
    "accent2": frozenset({"C0504D", "ED7D31", "E97132", "C55A11"}),
    "accent3": frozenset({"9BBB59", "A5A5A5", "196B24", "70AD47"}),
    "accent4": frozenset({"8064A2", "FFC000", "0F9ED5", "7030A0"}),
    "accent5": frozenset({"4BACC6", "5B9BD5", "A02B93", "00B0F0"}),
    "accent6": frozenset({"F79646", "70AD47", "4EA72E", "92D050"}),
}
_OFFICE_REQUIRED_SLOTS: tuple[str, ...] = (
    "dk1",
    "lt1",
    "accent1",
    "accent2",
    "accent3",
    "accent4",
    "accent5",
    "accent6",
)
_OFFICE_DEFAULT_FONTS: frozenset[str] = frozenset(
    {
        "calibri",
        "calibri light",
        "arial",
        "aptos",
        "aptos display",
        "times new roman",
        "等线",
        "dengxian",
        "宋体",
        "simsun",
        "segoe ui",
        "tahoma",
        "verdana",
    }
)


class DesignOrigin(StrEnum):
    """设计来源标识（优先级从高到低）。"""

    user_template = "user_template"
    user_style = "user_style"
    source_theme = "source_theme"
    preset_style = "preset_style"


def _default_logo() -> dict[str, Any]:
    return {"present": False, "count": 0, "locations": [], "media_sha256": []}


@dataclass
class SourceNotice(DesignModel):
    """一条来源解析/回退记录（warning 或 info，确定性且已脱敏）。"""

    code: str
    message: str
    level: str = "info"
    detail: str = ""

    def __post_init__(self) -> None:
        if isinstance(self.message, str):
            object.__setattr__(self, "message", redact_report_text(self.message))
        if isinstance(self.detail, str):
            object.__setattr__(self, "detail", redact_report_text(self.detail))
        super().__post_init__()

    def validate(self) -> None:
        code = ensure_str(self.code, "notice.code")
        if not _NOTICE_CODE_RE.match(code):
            raise DesignValidationError(
                "notice code 必须为 2-8 位大写字母前缀 + 3 位数字", field="notice.code"
            )
        ensure_str(self.message, "notice.message")
        level = ensure_str(self.level, "notice.level")
        if level not in _NOTICE_LEVELS:
            raise DesignValidationError(
                f"未知 notice level {level!r}，可选 {_NOTICE_LEVELS}", field="notice.level"
            )
        ensure_str(self.detail, "notice.detail", allow_empty=True)

    def to_dict(self) -> dict[str, Any]:
        return {
            "code": self.code,
            "level": self.level,
            "message": redact_report_text(self.message),
            "detail": redact_report_text(self.detail),
        }

    @classmethod
    def from_dict(cls, data: Any) -> Self:
        mapping = ensure_mapping(data, "notice")
        allowed = ("code", "level", "message", "detail")
        ensure_keys(mapping, "notice", required=("code", "message"), allowed=allowed)
        return cls(
            code=ensure_str(mapping["code"], "notice.code"),
            message=ensure_str(mapping["message"], "notice.message"),
            level=ensure_str(mapping.get("level", "info"), "notice.level"),
            detail=ensure_str(mapping.get("detail", ""), "notice.detail", allow_empty=True),
        )


@dataclass
class SourceMetadata(DesignModel):
    """来源 provenance 元数据（不含内部绝对路径/用户名/密钥）。"""

    source_kind: str = "none"
    sha256: str | None = None
    size_bytes: int | None = None
    slide_count: int | None = None
    master_count: int | None = None
    layout_count: int | None = None
    layout_names: list[str] = field(default_factory=list)
    theme_name: str | None = None
    theme_slots: dict[str, str] = field(default_factory=dict)
    theme_fonts: dict[str, str] = field(default_factory=dict)
    brand_detected: bool | None = None
    logo: dict[str, Any] = field(default_factory=_default_logo)
    inherited_theme_colors: bool = False
    inherited_fonts: bool = False
    inherited_master: bool = False
    inherited_layouts: bool = False
    inherited_logo: bool = False
    inherited_canvas: bool = False
    layout_rebuilt: bool = True
    master: dict[str, Any] = field(default_factory=default_master_blueprint)
    schema_version: int = SOURCE_METADATA_SCHEMA_VERSION

    def __post_init__(self) -> None:
        if isinstance(self.theme_slots, dict):
            normalized: dict[str, Any] = {}
            for key, value in self.theme_slots.items():
                if isinstance(key, str) and isinstance(value, str):
                    normalized[key] = normalize_hex_color(
                        value, f"metadata.theme_slots.{key}"
                    )
                else:
                    normalized[key] = value
            object.__setattr__(self, "theme_slots", normalized)
        if isinstance(self.theme_name, str):
            object.__setattr__(self, "theme_name", redact_report_text(self.theme_name))
        if isinstance(self.layout_names, (list, tuple)):
            object.__setattr__(
                self,
                "layout_names",
                [
                    redact_report_text(item) if isinstance(item, str) else item
                    for item in self.layout_names
                ],
            )
        if isinstance(self.theme_fonts, dict) and all(
            isinstance(item, str) for item in self.theme_fonts.values()
        ):
            object.__setattr__(
                self,
                "theme_fonts",
                {
                    str(key): redact_report_text(item)
                    for key, item in self.theme_fonts.items()
                },
            )
        if isinstance(self.master, dict):
            object.__setattr__(self, "master", normalize_master_blueprint(self.master))
        super().__post_init__()

    def validate(self) -> None:
        ensure_int(self.schema_version, "schema_version")
        if self.schema_version != SOURCE_METADATA_SCHEMA_VERSION:
            raise DesignValidationError(
                f"不支持的 metadata schema_version={self.schema_version}，"
                f"仅支持 {SOURCE_METADATA_SCHEMA_VERSION}",
                field="schema_version",
            )
        ensure_str(self.source_kind, "source_kind")
        if self.source_kind not in _SOURCE_KINDS:
            raise DesignValidationError(
                f"未知 source_kind {self.source_kind!r}，可选 {_SOURCE_KINDS}",
                field="source_kind",
            )
        if self.sha256 is not None:
            digest = ensure_str(self.sha256, "sha256")
            if not _SHA256_RE.match(digest):
                raise DesignValidationError(
                    "sha256 必须为 64 位小写十六进制", field="sha256"
                )
        for attr in ("size_bytes", "slide_count", "master_count", "layout_count"):
            value = getattr(self, attr)
            if value is not None:
                ensure_int(value, attr, minimum=0)
        names = ensure_sequence(self.layout_names, "layout_names")
        for idx, item in enumerate(names):
            ensure_str(item, f"layout_names[{idx}]", allow_empty=True)
        if self.theme_name is not None:
            ensure_str(self.theme_name, "theme_name", allow_empty=True)
        slots = ensure_mapping(self.theme_slots, "theme_slots")
        for key, value in slots.items():
            ensure_str(key, "theme_slots.key")
            normalize_hex_color(value, f"theme_slots.{key}")
        fonts = ensure_mapping(self.theme_fonts, "theme_fonts")
        for key, value in fonts.items():
            ensure_str(key, "theme_fonts.key")
            ensure_str(value, f"theme_fonts.{key}", allow_empty=True)
        if self.brand_detected is not None:
            ensure_bool(self.brand_detected, "brand_detected")
        logo = ensure_mapping(self.logo, "logo")
        ensure_keys(logo, "logo", required=_LOGO_KEYS, allowed=_LOGO_KEYS)
        present = ensure_bool(logo["present"], "logo.present")
        count = ensure_int(logo["count"], "logo.count", minimum=0)
        locations = ensure_sequence(logo["locations"], "logo.locations")
        for idx, item in enumerate(locations):
            location = ensure_str(item, f"logo.locations[{idx}]")
            if location not in _LOGO_LOCATIONS:
                raise DesignValidationError(
                    f"未知 logo 位置 {location!r}，可选 {_LOGO_LOCATIONS}",
                    field=f"logo.locations[{idx}]",
                )
        hashes = ensure_sequence(logo["media_sha256"], "logo.media_sha256")
        for idx, item in enumerate(hashes):
            digest = ensure_str(item, f"logo.media_sha256[{idx}]")
            if not _SHA256_RE.match(digest):
                raise DesignValidationError(
                    "logo media_sha256 必须为 64 位小写十六进制",
                    field=f"logo.media_sha256[{idx}]",
                )
        if present != (count > 0):
            raise DesignValidationError(
                "logo.present 与 logo.count 不一致", field="logo.present"
            )
        if count == 0 and len(hashes) > 0:
            raise DesignValidationError(
                "logo.count=0 时不应有 media_sha256", field="logo.media_sha256"
            )
        if len(hashes) > count:
            raise DesignValidationError(
                "logo.media_sha256 数量不得超过 logo.count", field="logo.media_sha256"
            )
        normalize_master_blueprint(self.master)
        for attr in (
            "inherited_theme_colors",
            "inherited_fonts",
            "inherited_master",
            "inherited_layouts",
            "inherited_logo",
            "inherited_canvas",
            "layout_rebuilt",
        ):
            ensure_bool(getattr(self, attr), attr)
        if self.inherited_layouts and self.layout_rebuilt:
            raise DesignValidationError(
                "inherited_layouts 与 layout_rebuilt 不能同时为真", field="layout_rebuilt"
            )

    def to_dict(self) -> dict[str, Any]:
        payload: dict[str, Any] = {
            "schema_version": self.schema_version,
            "source_kind": self.source_kind,
            "sha256": self.sha256,
            "size_bytes": self.size_bytes,
            "slide_count": self.slide_count,
            "master_count": self.master_count,
            "layout_count": self.layout_count,
            "layout_names": list(self.layout_names),
            "theme_name": self.theme_name,
            "theme_slots": dict(self.theme_slots),
            "theme_fonts": dict(self.theme_fonts),
            "brand_detected": self.brand_detected,
            "logo": {
                "present": bool(self.logo["present"]),
                "count": int(self.logo["count"]),
                "locations": list(self.logo["locations"]),
                "media_sha256": list(self.logo["media_sha256"]),
            },
            "inherited_theme_colors": self.inherited_theme_colors,
            "inherited_fonts": self.inherited_fonts,
            "inherited_master": self.inherited_master,
            "inherited_layouts": self.inherited_layouts,
            "inherited_logo": self.inherited_logo,
            "inherited_canvas": self.inherited_canvas,
            "layout_rebuilt": self.layout_rebuilt,
            "master": dict(self.master),
        }
        cleaned = sanitize_json_value(payload, "metadata")
        if not isinstance(cleaned, dict):
            raise DesignValidationError("metadata 必须序列化为对象", field="metadata")
        return cleaned

    @classmethod
    def from_dict(cls, data: Any) -> Self:
        mapping = ensure_mapping(data, "metadata")
        allowed = (
            "schema_version",
            "source_kind",
            "sha256",
            "size_bytes",
            "slide_count",
            "master_count",
            "layout_count",
            "layout_names",
            "theme_name",
            "theme_slots",
            "theme_fonts",
            "brand_detected",
            "logo",
            "inherited_theme_colors",
            "inherited_fonts",
            "inherited_master",
            "inherited_layouts",
            "inherited_logo",
            "inherited_canvas",
            "layout_rebuilt",
            "master",
        )
        ensure_keys(mapping, "metadata", allowed=allowed)

        def _optional_int(key: str) -> int | None:
            value = mapping.get(key)
            return None if value is None else ensure_int(value, f"metadata.{key}", minimum=0)

        raw_names = mapping.get("layout_names", [])
        layout_names = [
            ensure_str(item, f"metadata.layout_names[{idx}]", allow_empty=True)
            for idx, item in enumerate(ensure_sequence(raw_names, "metadata.layout_names"))
        ]
        raw_theme_name = mapping.get("theme_name")
        theme_name = (
            None
            if raw_theme_name is None
            else ensure_str(raw_theme_name, "metadata.theme_name", allow_empty=True)
        )
        raw_slots = ensure_mapping(mapping.get("theme_slots", {}), "metadata.theme_slots")
        theme_slots = {
            ensure_str(key, "metadata.theme_slots.key"): normalize_hex_color(
                value, f"metadata.theme_slots.{key}"
            )
            for key, value in raw_slots.items()
        }
        raw_fonts = ensure_mapping(mapping.get("theme_fonts", {}), "metadata.theme_fonts")
        theme_fonts = {
            ensure_str(key, "metadata.theme_fonts.key"): ensure_str(
                value, f"metadata.theme_fonts.{key}", allow_empty=True
            )
            for key, value in raw_fonts.items()
        }
        raw_logo = mapping.get("logo")
        if raw_logo is None:
            logo = _default_logo()
        else:
            logo_map = ensure_mapping(raw_logo, "metadata.logo")
            ensure_keys(logo_map, "metadata.logo", required=_LOGO_KEYS, allowed=_LOGO_KEYS)
            logo = {
                "present": ensure_bool(logo_map["present"], "metadata.logo.present"),
                "count": ensure_int(logo_map["count"], "metadata.logo.count", minimum=0),
                "locations": [
                    ensure_str(item, f"metadata.logo.locations[{idx}]")
                    for idx, item in enumerate(
                        ensure_sequence(logo_map["locations"], "metadata.logo.locations")
                    )
                ],
                "media_sha256": [
                    ensure_str(item, f"metadata.logo.media_sha256[{idx}]")
                    for idx, item in enumerate(
                        ensure_sequence(
                            logo_map["media_sha256"], "metadata.logo.media_sha256"
                        )
                    )
                ],
            }
        raw_brand = mapping.get("brand_detected")
        brand_detected = (
            None if raw_brand is None else ensure_bool(raw_brand, "metadata.brand_detected")
        )
        return cls(
            schema_version=ensure_int(
                mapping.get("schema_version", SOURCE_METADATA_SCHEMA_VERSION),
                "metadata.schema_version",
            ),
            source_kind=ensure_str(mapping.get("source_kind", "none"), "metadata.source_kind"),
            sha256=(
                None
                if mapping.get("sha256") is None
                else ensure_str(mapping["sha256"], "metadata.sha256")
            ),
            size_bytes=_optional_int("size_bytes"),
            slide_count=_optional_int("slide_count"),
            master_count=_optional_int("master_count"),
            layout_count=_optional_int("layout_count"),
            layout_names=layout_names,
            theme_name=theme_name,
            theme_slots=theme_slots,
            theme_fonts=theme_fonts,
            brand_detected=brand_detected,
            logo=logo,
            inherited_theme_colors=ensure_bool(
                mapping.get("inherited_theme_colors", False),
                "metadata.inherited_theme_colors",
            ),
            inherited_fonts=ensure_bool(
                mapping.get("inherited_fonts", False), "metadata.inherited_fonts"
            ),
            inherited_master=ensure_bool(
                mapping.get("inherited_master", False), "metadata.inherited_master"
            ),
            inherited_layouts=ensure_bool(
                mapping.get("inherited_layouts", False), "metadata.inherited_layouts"
            ),
            inherited_logo=ensure_bool(
                mapping.get("inherited_logo", False), "metadata.inherited_logo"
            ),
            inherited_canvas=ensure_bool(
                mapping.get("inherited_canvas", False), "metadata.inherited_canvas"
            ),
            layout_rebuilt=ensure_bool(
                mapping.get("layout_rebuilt", True), "metadata.layout_rebuilt"
            ),
            master=normalize_master_blueprint(mapping.get("master")),
        )


@dataclass
class DesignSource(DesignModel):
    """解析后的设计来源：来源标识 + token + provenance + 回退/告警记录。"""

    origin: DesignOrigin
    tokens: TemplateTokens
    metadata: SourceMetadata
    style_id: str | None = None
    style_version: str | None = None
    review_profile_id: str = DEFAULT_PROFILE_ID
    notices: list[SourceNotice] = field(default_factory=list)
    schema_version: int = DESIGN_SOURCE_SCHEMA_VERSION

    def __post_init__(self) -> None:
        if isinstance(self.origin, str) and not isinstance(self.origin, DesignOrigin):
            try:
                object.__setattr__(self, "origin", DesignOrigin(self.origin))
            except ValueError:
                pass
        super().__post_init__()

    def validate(self) -> None:
        ensure_int(self.schema_version, "schema_version")
        if self.schema_version != DESIGN_SOURCE_SCHEMA_VERSION:
            raise DesignValidationError(
                f"不支持的 design source schema_version={self.schema_version}，"
                f"仅支持 {DESIGN_SOURCE_SCHEMA_VERSION}",
                field="schema_version",
            )
        if not isinstance(self.origin, DesignOrigin):
            raise DesignValidationError("未知 DesignOrigin", field="origin")
        if not isinstance(self.tokens, TemplateTokens):
            raise DesignValidationError("必须是 TemplateTokens", field="tokens")
        self.tokens.validate()
        if not isinstance(self.metadata, SourceMetadata):
            raise DesignValidationError("必须是 SourceMetadata", field="metadata")
        self.metadata.validate()
        if self.style_id is not None:
            style_id = ensure_str(self.style_id, "style_id")
            if not _SOURCE_ID_RE.match(style_id):
                raise DesignValidationError(
                    "style_id 只允许小写字母、数字、下划线和连字符", field="style_id"
                )
        if self.style_version is not None:
            version = ensure_str(self.style_version, "style_version")
            if not _SEMVER_RE.match(version):
                raise DesignValidationError(
                    "style_version 必须为 x.y.z 语义化版本", field="style_version"
                )
        if self.origin in (DesignOrigin.user_style, DesignOrigin.preset_style):
            if self.style_id is None or self.style_version is None:
                raise DesignValidationError(
                    "风格来源必须带 style_id 与 style_version", field="style_id"
                )
        else:
            if self.style_id is not None or self.style_version is not None:
                raise DesignValidationError(
                    "模板/源稿品牌来源不应带 style_id/style_version", field="style_id"
                )
        review_profile_id = ensure_str(self.review_profile_id, "review_profile_id")
        available_profiles = list_profiles()
        if review_profile_id not in available_profiles:
            raise DesignValidationError(
                f"未知 review_profile_id {review_profile_id!r}；可选 {available_profiles}",
                field="review_profile_id",
            )
        for idx, notice in enumerate(ensure_sequence(self.notices, "notices")):
            if not isinstance(notice, SourceNotice):
                raise DesignValidationError(
                    "必须是 SourceNotice", field=f"notices[{idx}]"
                )

    @property
    def warnings(self) -> list[str]:
        return [notice.message for notice in self.notices if notice.level == "warning"]

    @property
    def fallback_codes(self) -> list[str]:
        return [notice.code for notice in self.notices if notice.level == "warning"]

    def to_dict(self) -> dict[str, Any]:
        payload: dict[str, Any] = {
            "schema_version": self.schema_version,
            "origin": str(self.origin),
            "style_id": self.style_id,
            "style_version": self.style_version,
            "review_profile_id": self.review_profile_id,
            "tokens": self.tokens.to_dict(),
            "metadata": self.metadata.to_dict(),
            "notices": [notice.to_dict() for notice in self.notices],
        }
        cleaned = sanitize_json_value(payload, "design_source")
        if not isinstance(cleaned, dict):
            raise DesignValidationError("design source 必须序列化为对象", field="design_source")
        return cleaned

    @classmethod
    def from_dict(cls, data: Any) -> Self:
        mapping = ensure_mapping(data, "design_source")
        allowed = (
            "schema_version",
            "origin",
            "style_id",
            "style_version",
            "review_profile_id",
            "tokens",
            "metadata",
            "notices",
        )
        ensure_keys(
            mapping,
            "design_source",
            required=("origin", "tokens", "metadata"),
            allowed=allowed,
        )
        raw_origin = ensure_str(mapping["origin"], "design_source.origin")
        try:
            origin = DesignOrigin(raw_origin)
        except ValueError as exc:
            raise DesignValidationError(
                f"未知 origin {raw_origin!r}", field="origin"
            ) from exc
        raw_style_id = mapping.get("style_id")
        style_id = (
            None if raw_style_id is None else ensure_str(raw_style_id, "design_source.style_id")
        )
        raw_style_version = mapping.get("style_version")
        style_version = (
            None
            if raw_style_version is None
            else ensure_str(raw_style_version, "design_source.style_version")
        )
        notices = [
            SourceNotice.from_dict(item)
            for item in ensure_sequence(mapping.get("notices", []), "design_source.notices")
        ]
        return cls(
            schema_version=ensure_int(
                mapping.get("schema_version", DESIGN_SOURCE_SCHEMA_VERSION),
                "design_source.schema_version",
            ),
            origin=origin,
            style_id=style_id,
            style_version=style_version,
            review_profile_id=ensure_str(
                mapping.get("review_profile_id", DEFAULT_PROFILE_ID),
                "design_source.review_profile_id",
            ),
            tokens=TemplateTokens.from_dict(
                ensure_mapping(mapping["tokens"], "design_source.tokens")
            ),
            metadata=SourceMetadata.from_dict(
                ensure_mapping(mapping["metadata"], "design_source.metadata")
            ),
            notices=notices,
        )


# ---------------------------------------------------------------------------
# PPTX 只读检查与主题/Logo 提取
# ---------------------------------------------------------------------------


@dataclass(frozen=True)
class _ThemeData:
    available: bool
    reason: str | None
    theme_name: str | None
    clr_scheme_name: str | None
    slots: dict[str, str]
    fonts: dict[str, str]
    office_default: bool


@dataclass(frozen=True)
class _Inspection:
    sha256: str
    size_bytes: int
    slide_count: int
    master_count: int
    layout_count: int
    layout_names: tuple[str, ...]
    width_in: float
    height_in: float
    logo: dict[str, Any]
    theme: _ThemeData
    brand_detected: bool
    master: dict[str, Any]


def _local_name(tag: str) -> str:
    return tag.rsplit("}", 1)[-1]


def _emu_to_inches(value: Any) -> float | None:
    if value is None:
        return None
    try:
        number = float(value)
    except (TypeError, ValueError):
        return None
    if not math.isfinite(number):
        return None
    return round(number / _EMU_PER_INCH, 3)


def _file_sha256(path: Path) -> str:
    digest = hashlib.sha256()
    with path.open("rb") as handle:
        for chunk in iter(lambda: handle.read(1024 * 1024), b""):
            digest.update(chunk)
    return digest.hexdigest()


def _validate_input_path(path: str | Path, role: str) -> tuple[Path, int, str]:
    label = "模板文件" if role == "template" else "源稿文件"
    try:
        file_path = Path(path)
    except (TypeError, ValueError):
        raise DesignInputError(f"{label}路径非法", code=f"{role}_invalid_path") from None
    try:
        exists = file_path.exists()
    except OSError:
        raise DesignInputError(f"{label}无法访问", code=f"{role}_unreadable") from None
    if not exists:
        raise DesignInputError(f"{label}不存在", code=f"{role}_missing")
    if not file_path.is_file():
        raise DesignInputError(f"{label}必须是普通文件", code=f"{role}_not_file")
    if file_path.suffix.lower() != ".pptx":
        raise DesignInputError(f"{label}必须是 .pptx 文件", code=f"{role}_invalid_type")
    try:
        size = file_path.stat().st_size
    except OSError:
        raise DesignInputError(f"{label}无法读取", code=f"{role}_unreadable") from None
    if size <= 0:
        raise DesignInputError(f"{label}为空文件", code=f"{role}_corrupt")
    if size > MAX_DESIGN_INPUT_BYTES:
        raise DesignInputError(f"{label}超过大小上限", code=f"{role}_too_large")
    try:
        with file_path.open("rb") as handle:
            head = handle.read(8)
    except OSError:
        raise DesignInputError(f"{label}无法读取", code=f"{role}_unreadable") from None
    if head == _OLE_MAGIC:
        raise DesignInputError(
            f"{label}已加密或为旧版二进制格式，无法读取", code=f"{role}_encrypted"
        )
    try:
        with zipfile.ZipFile(file_path) as archive:
            infos = archive.infolist()
            if any(info.flag_bits & 0x1 for info in infos):
                raise DesignInputError(
                    f"{label}已加密，无法读取", code=f"{role}_encrypted"
                )
            names = {info.filename for info in infos}
            for name in names:
                parts = Path(name).parts
                if name.startswith("/") or ".." in parts:
                    raise DesignInputError(
                        f"{label}压缩包包含非法成员路径", code=f"{role}_corrupt"
                    )
            if "[Content_Types].xml" not in names or "ppt/presentation.xml" not in names:
                raise DesignInputError(
                    f"{label}不是有效的 PPTX 演示包", code=f"{role}_corrupt"
                )
    except zipfile.BadZipFile:
        raise DesignInputError(f"{label}损坏或不是有效 PPTX", code=f"{role}_corrupt") from None
    except RuntimeError as exc:
        if "encrypt" in str(exc).casefold():
            raise DesignInputError(
                f"{label}已加密，无法读取", code=f"{role}_encrypted"
            ) from None
        raise DesignInputError(f"{label}损坏或不是有效 PPTX", code=f"{role}_corrupt") from None
    except OSError:
        raise DesignInputError(f"{label}无法读取", code=f"{role}_unreadable") from None
    try:
        sha256 = _file_sha256(file_path)
    except OSError:
        raise DesignInputError(f"{label}无法读取", code=f"{role}_unreadable") from None
    return file_path, size, sha256


def _find_theme_part(
    prs: PptxPresentation,
) -> tuple[str | None, bytes | None, str | None]:
    try:
        for master in prs.slide_masters:
            for rel in master.part.rels.values():
                if rel.is_external or not rel.reltype.endswith(_THEME_REL_SUFFIX):
                    continue
                part = rel.target_part
                return str(part.partname).lstrip("/"), bytes(part.blob), None
    except Exception:
        return None, None, "theme_part_unreadable"
    try:
        for part in prs.part.package.iter_parts():
            partname = str(part.partname).lstrip("/")
            if partname.startswith("ppt/theme/") and partname.endswith(".xml"):
                return partname, bytes(part.blob), None
    except Exception:
        return None, None, "theme_part_unreadable"
    return None, None, "theme_part_missing"


def _is_office_default_theme(colors: Mapping[str, str], fonts: Mapping[str, str]) -> bool:
    if not all(slot in colors for slot in _OFFICE_REQUIRED_SLOTS):
        return False
    for slot in (*_OFFICE_REQUIRED_SLOTS, "dk2", "lt2"):
        value = colors.get(slot)
        if value is not None and value not in _OFFICE_SLOT_VALUES[slot]:
            return False
    font_values = [value for value in fonts.values() if value.strip()]
    if not font_values:
        return True
    return all(
        " ".join(value.split()).casefold() in _OFFICE_DEFAULT_FONTS
        for value in font_values
    )


def _extract_theme(prs: PptxPresentation) -> _ThemeData:
    _partname, blob, reason = _find_theme_part(prs)
    if blob is None:
        return _ThemeData(
            available=False,
            reason=reason or "theme_part_missing",
            theme_name=None,
            clr_scheme_name=None,
            slots={},
            fonts={},
            office_default=False,
        )
    try:
        root = ET.fromstring(blob)
    except ET.ParseError:
        return _ThemeData(
            available=False,
            reason="theme_xml_unparsable",
            theme_name=None,
            clr_scheme_name=None,
            slots={},
            fonts={},
            office_default=False,
        )
    ns = {"a": _A_NS}
    theme_name = root.get("name")
    clr_scheme = root.find(".//a:clrScheme", ns)
    font_scheme = root.find(".//a:fontScheme", ns)
    if clr_scheme is None:
        return _ThemeData(
            available=False,
            reason="theme_colors_missing",
            theme_name=theme_name,
            clr_scheme_name=None,
            slots={},
            fonts={},
            office_default=False,
        )
    if font_scheme is None:
        return _ThemeData(
            available=False,
            reason="theme_fonts_missing",
            theme_name=theme_name,
            clr_scheme_name=clr_scheme.get("name"),
            slots={},
            fonts={},
            office_default=False,
        )
    colors: dict[str, str] = {}
    for slot in clr_scheme:
        key = _local_name(slot.tag)
        value: str | None = None
        for child in slot:
            child_tag = _local_name(child.tag)
            if child_tag == "srgbClr":
                value = child.get("val")
            elif child_tag == "sysClr":
                value = child.get("lastClr") or child.get("val")
            if value:
                break
        if value:
            try:
                colors[key] = normalize_hex_color(value, f"theme.{key}")
            except DesignValidationError:
                continue
    if not colors:
        return _ThemeData(
            available=False,
            reason="theme_colors_missing",
            theme_name=theme_name,
            clr_scheme_name=clr_scheme.get("name"),
            slots={},
            fonts={},
            office_default=False,
        )
    fonts: dict[str, str] = {}
    for which, prefix in (("majorFont", "major"), ("minorFont", "minor")):
        node = font_scheme.find(f"a:{which}", ns)
        if node is None:
            continue
        for script in ("latin", "ea", "cs"):
            element = node.find(f"a:{script}", ns)
            if element is not None:
                raw = (element.get("typeface") or "").strip()
                if raw:
                    fonts[f"{prefix}_{script}"] = raw
        for element in node.findall("a:font", ns):
            if (element.get("script") or "") == "Hans":
                raw = (element.get("typeface") or "").strip()
                if raw:
                    fonts[f"{prefix}_hans"] = raw
                break
    if not fonts:
        return _ThemeData(
            available=False,
            reason="theme_fonts_missing",
            theme_name=theme_name,
            clr_scheme_name=clr_scheme.get("name"),
            slots=colors,
            fonts={},
            office_default=False,
        )
    office_default = _is_office_default_theme(colors, fonts)
    return _ThemeData(
        available=True,
        reason=None,
        theme_name=theme_name,
        clr_scheme_name=clr_scheme.get("name"),
        slots=colors,
        fonts=fonts,
        office_default=office_default,
    )


def _extract_logo_metadata(prs: PptxPresentation) -> dict[str, Any]:
    hashes: set[str] = set()
    locations: set[str] = set()
    count = 0

    def scan(shapes: Any, location: str) -> None:
        nonlocal count
        for shape in shapes:
            try:
                shape_type = shape.shape_type
            except Exception:
                continue
            if shape_type == MSO_SHAPE_TYPE.PICTURE:
                try:
                    blob = bytes(shape.image.blob)
                except Exception:
                    continue
                digest = hashlib.sha256(blob).hexdigest()
                count += 1
                hashes.add(digest)
                locations.add(location)
            elif shape_type == MSO_SHAPE_TYPE.GROUP:
                try:
                    scan(shape.shapes, location)
                except Exception:
                    continue

    try:
        for master in prs.slide_masters:
            scan(master.shapes, "master")
            for layout in master.slide_layouts:
                scan(layout.shapes, "layout")
    except Exception:
        pass
    try:
        for slide in prs.slides:
            scan(slide.shapes, "slide")
    except Exception:
        pass
    return {
        "present": count > 0,
        "count": count,
        "locations": sorted(locations),
        "media_sha256": sorted(hashes),
    }


def _inspect_pptx(path: str | Path, role: str) -> _Inspection:
    file_path, size, sha256 = _validate_input_path(path, role)
    label = "模板文件" if role == "template" else "源稿文件"
    try:
        prs = Presentation(str(file_path))
    except Exception as exc:
        if "encrypt" in str(exc).casefold() or "password" in str(exc).casefold():
            raise DesignInputError(
                f"{label}已加密，无法读取", code=f"{role}_encrypted"
            ) from None
        raise DesignInputError(
            f"{label}损坏或无法解析为 PPTX", code=f"{role}_corrupt"
        ) from None
    try:
        slide_count = len(prs.slides)
        masters = list(prs.slide_masters)
        master_count = len(masters)
        layout_names: list[str] = []
        for master in masters:
            for layout in master.slide_layouts:
                layout_names.append(str(layout.name))
        width_in = _emu_to_inches(prs.slide_width)
        height_in = _emu_to_inches(prs.slide_height)
    except Exception:
        raise DesignInputError(
            f"{label}损坏或无法解析为 PPTX", code=f"{role}_corrupt"
        ) from None
    if (
        width_in is None
        or height_in is None
        or width_in < 1.0
        or height_in < 1.0
        or width_in > 100.0
        or height_in > 100.0
    ):
        raise DesignInputError(f"{label}画布尺寸非法", code=f"{role}_corrupt")
    theme = _extract_theme(prs)
    brand_detected = bool(theme.available and not theme.office_default)
    logo = _extract_logo_metadata(prs)
    try:
        master_bp = extract_master_blueprint(prs, theme.slots, width_in, height_in)
    except Exception as exc:
        master_bp = default_master_blueprint()
        master_bp["limitations"] = [
            f"master_extraction_failed:{type(exc).__name__[:40]}"
        ]
    return _Inspection(
        sha256=sha256,
        size_bytes=size,
        slide_count=slide_count,
        master_count=master_count,
        layout_count=len(layout_names),
        layout_names=tuple(layout_names),
        width_in=width_in,
        height_in=height_in,
        logo=logo,
        theme=theme,
        brand_detected=brand_detected,
        master=master_bp,
    )


# ---------------------------------------------------------------------------
# Token 构建（模板/源稿主题 + 确定性基线版式 token）
# ---------------------------------------------------------------------------


def _canonical_font_alias(name: str) -> str | None:
    target = normalize_font_name(name)
    for alias in _YAH_EI_ALIASES:
        if normalize_font_name(alias) == target:
            return alias
    return None


def _default_palette() -> dict[str, str]:
    palette = DEFAULT_THEME.palette
    return {
        "background": normalize_hex_color(palette.bg, "palette.background"),
        "surface": normalize_hex_color(palette.white, "palette.surface"),
        "panel": normalize_hex_color(palette.dark, "palette.panel"),
        "ink": normalize_hex_color(palette.ink, "palette.ink"),
        "muted": normalize_hex_color(palette.mute, "palette.muted"),
        "accent": normalize_hex_color(palette.blue, "palette.accent"),
        "accent_alt": normalize_hex_color(palette.cyan, "palette.accent_alt"),
        "on_accent": normalize_hex_color(palette.white, "palette.on_accent"),
        "rule": normalize_hex_color(palette.tint, "palette.rule"),
    }


def _palette_from_slots(slots: Mapping[str, str]) -> dict[str, str]:
    defaults = _default_palette()

    def pick(keys: tuple[str, ...], fallback: str) -> str:
        for key in keys:
            value = slots.get(key)
            if value:
                return normalize_hex_color(value, f"palette.{key}")
        return fallback

    background = pick(("lt1", "lt2"), defaults["background"])
    surface = pick(("lt2", "lt1"), defaults["surface"])
    panel = pick(("dk2", "dk1"), defaults["panel"])
    ink = pick(("dk1", "dk2"), defaults["ink"])
    muted = pick(("dk2", "dk1"), defaults["muted"])
    accent = pick(("accent1", "accent2"), defaults["accent"])
    accent_alt = pick(("accent2", "accent1"), defaults["accent_alt"])
    rule = pick(("accent5", "lt2", "dk2"), defaults["rule"])
    light = pick(("lt1",), "FFFFFF")
    dark = pick(("dk1",), "000000")
    on_accent = light if contrast_ratio(light, accent) >= contrast_ratio(dark, accent) else dark
    return {
        "background": background,
        "surface": surface,
        "panel": panel,
        "ink": ink,
        "muted": muted,
        "accent": accent,
        "accent_alt": accent_alt,
        "on_accent": on_accent,
        "rule": rule,
    }


def _choose_font(fonts: Mapping[str, str]) -> tuple[str, bool, str | None]:
    for key in _FONT_SELECTION_ORDER:
        raw = fonts.get(key)
        if raw and is_font_family_allowed(raw):
            canonical = _canonical_font_alias(raw)
            if canonical is not None:
                return canonical, True, None
    requested = sorted({" ".join(value.split()) for value in fonts.values() if value.strip()})
    detail = f"请求字体：{', '.join(requested)}" if requested else "主题未提供字体"
    return FONT_FAMILY, False, detail


def _fonts_token(family: str, strategy: str) -> dict[str, Any]:
    fallbacks = [alias for alias in _YAH_EI_ALIASES if alias != family]
    if not fallbacks:
        fallbacks = ["Microsoft YaHei UI"]
    return {
        "body": family,
        "display": family,
        "mono": family,
        "allowed": list(_YAH_EI_ALIASES),
        "fallbacks": fallbacks,
        "strategy": strategy,
    }


def _baseline_layout_parts(width_in: float, height_in: float) -> dict[str, Any]:
    scale = DEFAULT_THEME.scale
    type_scale = {
        "cover_title": float(scale.cover_title),
        "cover_sub": float(scale.cover_sub),
        "section": float(scale.page_title + 6),
        "page_title": float(scale.page_title),
        "item_name": float(scale.item_name),
        "body": float(scale.body),
        "caption": float(scale.caption),
        "footnote": float(scale.footnote),
        "stat": float(scale.value_xl),
    }
    margin_x = min(0.75, round(width_in * 0.08, 3))
    margin_y = min(0.55, round(height_in * 0.08, 3))
    margin_x = max(0.01, margin_x)
    margin_y = max(0.01, margin_y)
    if margin_x * 2 >= width_in:
        margin_x = round(width_in / 6, 3)
    if margin_y * 2 >= height_in:
        margin_y = round(height_in / 6, 3)
    return {
        "type_scale": type_scale,
        "type_ratio": round(type_scale["page_title"] / type_scale["body"], 2),
        "grid": {
            "columns": 12,
            "margin_x_in": margin_x,
            "margin_y_in": margin_y,
            "gutter_in": 0.25,
            "baseline_in": 0.12,
        },
        "spacing": {"xs": 0.1, "sm": 0.2, "md": 0.35, "lg": 0.6, "xl": 0.95},
        "radius": {"none": 0.0, "sm": 0.04, "md": 0.08, "lg": 0.14},
    }


def _theme_tokens(
    inspection: _Inspection, *, origin_label: str
) -> tuple[TemplateTokens, bool, str | None]:
    theme = inspection.theme
    if theme.available:
        palette = _palette_from_slots(theme.slots)
        family, inherited_font, font_detail = _choose_font(theme.fonts)
        strategy = (
            f"{origin_label}主题字体策略 → {family}（latin/ea/cs）；"
            "不打包外部字体文件，显式回退 Microsoft YaHei UI/微软雅黑"
        )
    else:
        palette = _default_palette()
        family = FONT_FAMILY
        inherited_font = False
        font_detail = None
        strategy = (
            f"{origin_label}主题不可用：回退 PPTForge 默认色板与 {FONT_FAMILY}（latin/ea/cs）；"
            "不打包外部字体文件"
        )
    parts = _baseline_layout_parts(inspection.width_in, inspection.height_in)
    tokens = TemplateTokens(
        palette=palette,
        fonts=_fonts_token(family, strategy),
        type_scale=parts["type_scale"],
        type_ratio=parts["type_ratio"],
        grid=parts["grid"],
        spacing=parts["spacing"],
        radius=parts["radius"],
        hairline_pt=1.0,
        line_rules=[
            "细线只用于表格分隔、图框与功能性分区；禁止标题下装饰线、无意义色条、圆角卡片与阴影。",
            "模板/源稿只继承主题色、字体策略、画布与母版/Logo；版式坐标由确定性骨架重算。",
        ],
        canvas_width_in=inspection.width_in,
        canvas_height_in=inspection.height_in,
        contrast=default_contrast_spec(),
        schema_version=DESIGN_TOKENS_SCHEMA_VERSION,
    )
    return tokens, inherited_font, font_detail


def _copy_tokens(tokens: TemplateTokens) -> TemplateTokens:
    return TemplateTokens.from_dict(tokens.to_dict())


def _empty_metadata() -> SourceMetadata:
    return SourceMetadata(source_kind="none", layout_rebuilt=True)


def _metadata_from_inspection(
    inspection: _Inspection,
    *,
    source_kind: str,
    brand_detected: bool | None,
    inherited_theme_colors: bool = False,
    inherited_fonts: bool = False,
    inherited_master: bool = False,
    inherited_layouts: bool = False,
    inherited_logo: bool = False,
    inherited_canvas: bool = False,
    layout_rebuilt: bool = True,
    master: dict[str, Any] | None = None,
) -> SourceMetadata:
    return SourceMetadata(
        source_kind=source_kind,
        sha256=inspection.sha256,
        size_bytes=inspection.size_bytes,
        slide_count=inspection.slide_count,
        master_count=inspection.master_count,
        layout_count=inspection.layout_count,
        layout_names=list(inspection.layout_names),
        theme_name=inspection.theme.theme_name,
        theme_slots=dict(inspection.theme.slots),
        theme_fonts=dict(inspection.theme.fonts),
        brand_detected=brand_detected,
        logo=dict(inspection.logo),
        inherited_theme_colors=inherited_theme_colors,
        inherited_fonts=inherited_fonts,
        inherited_master=inherited_master,
        inherited_layouts=inherited_layouts,
        inherited_logo=inherited_logo,
        inherited_canvas=inherited_canvas,
        layout_rebuilt=layout_rebuilt,
        master=(
            normalize_master_blueprint(master)
            if master is not None
            else default_master_blueprint()
        ),
    )


# ---------------------------------------------------------------------------
# 解析优先级
# ---------------------------------------------------------------------------


def _resolve_from_template(
    template: _Inspection,
    source: _Inspection | None,
    explicit_style: StylePack | None,
) -> DesignSource:
    tokens, font_inherited, font_detail = _theme_tokens(template, origin_label="模板")
    notices: list[SourceNotice] = []
    if not template.theme.available:
        notices.append(
            SourceNotice(
                code="DS003",
                level="warning",
                message="模板主题缺失或不可解析，保留模板画布/母版/版式并回退默认主题 token",
                detail=template.theme.reason or "theme_unavailable",
            )
        )
    elif font_detail:
        notices.append(
            SourceNotice(
                code="DS004",
                level="warning",
                message="模板主题字体不在微软雅黑体系，回退 Microsoft YaHei",
                detail=font_detail,
            )
        )
    if source is not None:
        notices.append(
            SourceNotice(
                code="DS006",
                level="info",
                message="已提供源稿，但显式用户模板优先级最高，源稿品牌未采用",
                detail=f"source_sha256={source.sha256[:12]}",
            )
        )
    if explicit_style is not None:
        notices.append(
            SourceNotice(
                code="DS007",
                level="info",
                message="已提供 style_id，但显式用户模板优先级最高，风格包未采用",
                detail=f"style_id={explicit_style.style_id}",
            )
        )
    layouts_inherited = template.layout_count > 0
    if not layouts_inherited:
        notices.append(
            SourceNotice(
                code="DS009",
                level="warning",
                message="模板无可用版式，布局将按确定性骨架重建",
                detail="layout_count=0",
            )
        )
    metadata = _metadata_from_inspection(
        template,
        source_kind="user_template",
        brand_detected=template.brand_detected,
        inherited_theme_colors=template.theme.available,
        inherited_fonts=template.theme.available and font_inherited,
        inherited_master=template.master_count > 0,
        inherited_layouts=layouts_inherited,
        inherited_logo=bool(template.logo["present"]),
        inherited_canvas=True,
        layout_rebuilt=not layouts_inherited,
        master=template.master,
    )
    return DesignSource(
        origin=DesignOrigin.user_template,
        tokens=tokens,
        metadata=metadata,
        style_id=None,
        style_version=None,
        review_profile_id=DEFAULT_PROFILE_ID,
        notices=notices,
    )


def _resolve_from_style(
    stylepack: StylePack, source: _Inspection | None
) -> DesignSource:
    tokens = _copy_tokens(stylepack.tokens)
    notices: list[SourceNotice] = []
    if source is not None:
        notices.append(
            SourceNotice(
                code="DS005",
                level="info",
                message="显式用户风格优先于源稿品牌：主题/画布按内置风格，源稿 Logo 元数据可选保留",
                detail=f"style_id={stylepack.style_id}; source_brand={source.brand_detected}",
            )
        )
        metadata = _metadata_from_inspection(
            source,
            source_kind="source_deck",
            brand_detected=source.brand_detected,
            inherited_theme_colors=False,
            inherited_fonts=False,
            inherited_master=False,
            inherited_layouts=False,
            inherited_logo=bool(source.logo["present"]),
            inherited_canvas=False,
            layout_rebuilt=True,
            master=None,
        )
    else:
        metadata = _empty_metadata()
    return DesignSource(
        origin=DesignOrigin.user_style,
        tokens=tokens,
        metadata=metadata,
        style_id=stylepack.style_id,
        style_version=stylepack.version,
        review_profile_id=stylepack.review_profile_id,
        notices=notices,
    )


def _resolve_from_source_or_preset(
    source: _Inspection, default_pack: StylePack
) -> DesignSource:
    if source.slide_count == 0:
        theme_state = (
            "unavailable"
            if not source.theme.available
            else ("office_default" if source.theme.office_default else "brand")
        )
        notice = SourceNotice(
            code="DS011",
            level="warning",
            message=f"源稿为空（0 页），回退内置预设风格 {default_pack.style_id}",
            detail=f"slide_count=0; theme={theme_state}",
        )
        metadata = _metadata_from_inspection(
            source,
            source_kind="source_deck",
            brand_detected=source.brand_detected,
            layout_rebuilt=True,
            master=None,
        )
        return DesignSource(
            origin=DesignOrigin.preset_style,
            tokens=_copy_tokens(default_pack.tokens),
            metadata=metadata,
            style_id=default_pack.style_id,
            style_version=default_pack.version,
            review_profile_id=default_pack.review_profile_id,
            notices=[notice],
        )
    if source.brand_detected:
        tokens, font_inherited, font_detail = _theme_tokens(source, origin_label="源稿")
        notices = [
            SourceNotice(
                code="DS010",
                level="info",
                message=(
                    "继承源稿品牌主题：保留主题色/字体策略/母版/画布/Logo 元数据；"
                    "旧版式不保留，布局按 PPTForge 骨架重建"
                ),
                detail=f"layout_count={source.layout_count}; layout_rebuilt=true",
            )
        ]
        if font_detail:
            notices.append(
                SourceNotice(
                    code="DS004",
                    level="warning",
                    message="源稿主题字体不在微软雅黑体系，回退 Microsoft YaHei",
                    detail=font_detail,
                )
            )
        metadata = _metadata_from_inspection(
            source,
            source_kind="source_deck",
            brand_detected=True,
            inherited_theme_colors=True,
            inherited_fonts=font_inherited,
            inherited_master=source.master_count > 0,
            inherited_layouts=False,
            inherited_logo=bool(source.logo["present"]),
            inherited_canvas=True,
            layout_rebuilt=True,
            master=source.master,
        )
        return DesignSource(
            origin=DesignOrigin.source_theme,
            tokens=tokens,
            metadata=metadata,
            style_id=None,
            style_version=None,
            review_profile_id=DEFAULT_PROFILE_ID,
            notices=notices,
        )
    if not source.theme.available:
        notice = SourceNotice(
            code="DS003",
            level="warning",
            message=f"源稿主题缺失或不可解析，回退内置预设风格 {default_pack.style_id}",
            detail=source.theme.reason or "theme_unavailable",
        )
    else:
        notice = SourceNotice(
            code="DS002",
            level="warning",
            message=f"源稿仅为 Office 默认无品牌主题，回退内置预设风格 {default_pack.style_id}",
            detail="office_default_theme",
        )
    metadata = _metadata_from_inspection(
        source,
        source_kind="source_deck",
        brand_detected=False,
        layout_rebuilt=True,
        master=None,
    )
    return DesignSource(
        origin=DesignOrigin.preset_style,
        tokens=_copy_tokens(default_pack.tokens),
        metadata=metadata,
        style_id=default_pack.style_id,
        style_version=default_pack.version,
        review_profile_id=default_pack.review_profile_id,
        notices=[notice],
    )


def _resolve_preset(default_pack: StylePack) -> DesignSource:
    notice = SourceNotice(
        code="DS001",
        level="warning",
        message=f"未提供模板/风格/源稿，回退内置预设风格 {default_pack.style_id}",
        detail="priority=preset_style",
    )
    return DesignSource(
        origin=DesignOrigin.preset_style,
        tokens=_copy_tokens(default_pack.tokens),
        metadata=_empty_metadata(),
        style_id=default_pack.style_id,
        style_version=default_pack.version,
        review_profile_id=default_pack.review_profile_id,
        notices=[notice],
    )


def resolve_design_source(
    template_path: str | Path | None = None,
    source_deck_path: str | Path | None = None,
    style_id: str | None = None,
    default_style: str | None = None,
) -> DesignSource:
    """按严格优先级解析设计来源并返回确定性 ``DesignSource``。

    优先级：用户模板 > 显式 style_id > 源 PPT 品牌主题 > 内置预设风格。
    模板/源稿显式路径非法时抛 ``DesignInputError``（不静默换模板）；
    未知 style_id 抛 ``StylePackNotFoundError``（``DesignValidationError``/ValueError）。
    """
    template = (
        _inspect_pptx(template_path, "template") if template_path is not None else None
    )
    source = (
        _inspect_pptx(source_deck_path, "source") if source_deck_path is not None else None
    )
    explicit_style = get_stylepack(style_id) if style_id is not None else None
    default_pack = resolve_stylepack(default_style=default_style)
    if template is not None:
        return _resolve_from_template(template, source, explicit_style)
    if explicit_style is not None:
        return _resolve_from_style(explicit_style, source)
    if source is not None:
        return _resolve_from_source_or_preset(source, default_pack)
    return _resolve_preset(default_pack)


def design_source_to_review_profile(source: DesignSource) -> DesignProfile:
    """把解析结果映射到 AESTH-001 ``DesignProfile``（保持 review 契约兼容）。"""
    if not isinstance(source, DesignSource):
        raise DesignValidationError("source 必须是 DesignSource", field="source")
    return load_profile(source.review_profile_id)


def design_source_review_profile_id(source: DesignSource) -> str:
    """返回解析结果对应的 review profile id（只读校验）。"""
    if not isinstance(source, DesignSource):
        raise DesignValidationError("source 必须是 DesignSource", field="source")
    return source.review_profile_id


def resolve_design_source_to_review_profile(
    template_path: str | Path | None = None,
    source_deck_path: str | Path | None = None,
    style_id: str | None = None,
    default_style: str | None = None,
) -> tuple[DesignSource, DesignProfile]:
    """一次解析设计来源并返回 ``(DesignSource, DesignProfile)`` 便捷组合。"""
    source = resolve_design_source(
        template_path=template_path,
        source_deck_path=source_deck_path,
        style_id=style_id,
        default_style=default_style,
    )
    return source, design_source_to_review_profile(source)


__all__ = [
    "DESIGN_SOURCE_SCHEMA_VERSION",
    "MAX_DESIGN_INPUT_BYTES",
    "SOURCE_METADATA_SCHEMA_VERSION",
    "DesignOrigin",
    "DesignSource",
    "SourceMetadata",
    "SourceNotice",
    "TemplateTokens",
    "design_source_review_profile_id",
    "design_source_to_review_profile",
    "resolve_design_source",
    "resolve_design_source_to_review_profile",
]
