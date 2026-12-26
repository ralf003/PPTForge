"""可编辑语义门：判断 PPTX 是否为可编辑的原生对象稿。

独立于既有静态门/视觉门（默认行为不变），供设计评审/adapter 层按策略调用：

- 统计原生对象/图片对象/文本形状/可抽取文本/notes/字体（YaHei + ea/cs）/
  最小字号/外部关系/无 PNG fallback 的 SVG-only blip；
- 确定性 ``EditabilityReport``（无时间戳/随机量/绝对路径，外部目标脱敏）；
- ``GatePolicy`` 默认 ``native_object_ratio >= 0.80``，``native()`` 预设 0.85；
  ``require_notes`` 可按场景开关；
- ``img2pptx`` 式 0% 原生整页图片/SVG 图稿会被判定失败，不伪造通过；
- 只读源 PPTX，不修改任何输入文件。
"""

from __future__ import annotations

import math
import posixpath
import zipfile
from collections.abc import Mapping, Sequence
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any
from urllib.parse import unquote
from xml.etree import ElementTree as ET

from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE
from pptx.oxml.ns import qn
from pptx.presentation import Presentation as PptxPresentation

from pptforge.design.errors import DesignInputError, DesignValidationError
from pptforge.design.models import DesignModel
from pptforge.design.validation import (
    ensure_bool,
    ensure_float,
    ensure_int,
    ensure_keys,
    ensure_mapping,
    ensure_sequence,
    ensure_str,
    redact_report_text,
)
from pptforge.theme import (
    FONT_FAMILY,
    is_font_family_allowed,
    normalize_font_name,
)

EDITABILITY_SCHEMA_VERSION = 1
DEFAULT_MIN_NATIVE_OBJECT_RATIO = 0.80
NATIVE_MODE_MIN_NATIVE_OBJECT_RATIO = 0.85
DEFAULT_MIN_FONT_PT = 13.0
DEFAULT_READING_MIN_FONT_PT = 9.0

_RASTER_EXTENSIONS = frozenset(
    {"png", "jpg", "jpeg", "jfif", "gif", "bmp", "tif", "tiff", "webp"}
)
_IMAGE_REL_TYPE = "image"



def _redact_report_value(value: Any, field: str = "report") -> Any:
    if isinstance(value, str):
        return redact_report_text(value)
    if value is None or isinstance(value, (bool, int)):
        return value
    if isinstance(value, float):
        if value != value or value in (float("inf"), float("-inf")):
            raise DesignValidationError("必须为有限数", field=field)
        return value
    if isinstance(value, (list, tuple)):
        return [
            _redact_report_value(item, f"{field}[{idx}]")
            for idx, item in enumerate(value)
        ]
    if isinstance(value, Mapping):
        cleaned: dict[str, Any] = {}
        for key, item in value.items():
            if not isinstance(key, str):
                raise DesignValidationError("键必须为字符串", field=field)
            cleaned[redact_report_text(key)] = _redact_report_value(
                item, f"{field}.{key}"
            )
        return cleaned
    raise DesignValidationError(
        f"不支持的报告值类型：{type(value).__name__}", field=field
    )

@dataclass(frozen=True)
class GatePolicy:
    """可编辑语义门策略（阈值/开关可配置；默认阈值不进行静默降级）。"""

    min_native_object_ratio: float = DEFAULT_MIN_NATIVE_OBJECT_RATIO
    require_all_text_editable: bool = True
    require_notes: bool = False
    require_font_family: str = FONT_FAMILY
    require_ea_font: bool = True
    min_font_pt: float = DEFAULT_MIN_FONT_PT
    forbid_svg_only_blip: bool = True
    forbid_external_relationships: bool = True
    max_picture_area_ratio: float | None = None
    allowed_font_families: tuple[str, ...] = ()
    font_size_mode: str = "projection"
    reading_min_font_pt: float = DEFAULT_READING_MIN_FONT_PT

    def __post_init__(self) -> None:
        for name in (
            "require_all_text_editable",
            "require_notes",
            "require_ea_font",
            "forbid_svg_only_blip",
            "forbid_external_relationships",
        ):
            if not isinstance(getattr(self, name), bool):
                raise DesignValidationError("必须是布尔值", field=f"GatePolicy.{name}")
        for name, maximum in (
            ("min_native_object_ratio", 1.0),
            ("min_font_pt", None),
        ):
            value = getattr(self, name)
            if isinstance(value, bool) or not isinstance(value, (int, float)):
                raise DesignValidationError("必须是数值", field=f"GatePolicy.{name}")
            number = float(value)
            if not number == number or number in (float("inf"), float("-inf")):
                raise DesignValidationError("必须为有限数", field=f"GatePolicy.{name}")
            if number < 0 or (maximum is not None and number > maximum):
                bound = f"0..{maximum}" if maximum is not None else ">=0"
                raise DesignValidationError(f"必须在 {bound}", field=f"GatePolicy.{name}")
        if not isinstance(self.min_font_pt, (int, float)) or float(self.min_font_pt) <= 0:
            raise DesignValidationError("必须大于 0", field="GatePolicy.min_font_pt")
        if not isinstance(self.require_font_family, str) or not self.require_font_family.strip():
            raise DesignValidationError(
                "必须是非空字符串", field="GatePolicy.require_font_family"
            )
        limit = self.max_picture_area_ratio
        if limit is not None:
            if isinstance(limit, bool) or not isinstance(limit, (int, float)):
                raise DesignValidationError(
                    "必须是数值或 null", field="GatePolicy.max_picture_area_ratio"
                )
            number = float(limit)
            if not 0.0 <= number <= 1.0:
                raise DesignValidationError(
                    "必须在 0..1", field="GatePolicy.max_picture_area_ratio"
                )
        raw_families = self.allowed_font_families
        if isinstance(raw_families, str) or not isinstance(raw_families, Sequence):
            raise DesignValidationError(
                "必须是字符串数组（可为空以回退 require_font_family）",
                field="GatePolicy.allowed_font_families",
            )
        families: list[str] = []
        for idx, item in enumerate(raw_families):
            if not isinstance(item, str) or not item.strip():
                raise DesignValidationError(
                    "必须是非空字符串", field=f"GatePolicy.allowed_font_families[{idx}]"
                )
            families.append(item.strip())
        object.__setattr__(self, "allowed_font_families", tuple(families))
        if self.font_size_mode not in ("projection", "reading"):
            raise DesignValidationError(
                "必须是 projection 或 reading", field="GatePolicy.font_size_mode"
            )
        reading = self.reading_min_font_pt
        if isinstance(reading, bool) or not isinstance(reading, (int, float)):
            raise DesignValidationError(
                "必须是数值", field="GatePolicy.reading_min_font_pt"
            )
        reading_number = float(reading)
        if not math.isfinite(reading_number) or reading_number <= 0:
            raise DesignValidationError(
                "必须是正有限数", field="GatePolicy.reading_min_font_pt"
            )

    def effective_min_font_pt(self) -> float:
        if self.font_size_mode == "reading":
            return float(self.reading_min_font_pt)
        return float(self.min_font_pt)

    def allowed_families(self) -> tuple[str, ...]:
        if self.allowed_font_families:
            return self.allowed_font_families
        return (self.require_font_family,)

    @classmethod
    def native(cls, **overrides: Any) -> GatePolicy:
        """native 交付场景预设：0.85 原生比例 + 逐页 notes。"""
        values: dict[str, Any] = {
            "min_native_object_ratio": NATIVE_MODE_MIN_NATIVE_OBJECT_RATIO,
            "require_notes": True,
        }
        values.update(overrides)
        return cls(**values)

    def to_dict(self) -> dict[str, Any]:
        return {
            "min_native_object_ratio": float(self.min_native_object_ratio),
            "require_all_text_editable": self.require_all_text_editable,
            "require_notes": self.require_notes,
            "require_font_family": self.require_font_family,
            "require_ea_font": self.require_ea_font,
            "min_font_pt": float(self.min_font_pt),
            "forbid_svg_only_blip": self.forbid_svg_only_blip,
            "forbid_external_relationships": self.forbid_external_relationships,
            "max_picture_area_ratio": (
                None
                if self.max_picture_area_ratio is None
                else float(self.max_picture_area_ratio)
            ),
            "allowed_font_families": list(self.allowed_font_families),
            "font_size_mode": self.font_size_mode,
            "reading_min_font_pt": float(self.reading_min_font_pt),
        }

    @classmethod
    def from_dict(cls, data: Mapping[str, Any]) -> GatePolicy:
        if not isinstance(data, Mapping):
            raise DesignValidationError("GatePolicy 必须是对象", field="policy")
        ensure_keys(
            data,
            "policy",
            allowed=(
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
            ),
        )
        known: dict[str, Any] = {}
        if "min_native_object_ratio" in data:
            known["min_native_object_ratio"] = ensure_float(
                data["min_native_object_ratio"],
                "policy.min_native_object_ratio",
                minimum=0.0,
                maximum=1.0,
            )
        if "require_all_text_editable" in data:
            known["require_all_text_editable"] = ensure_bool(
                data["require_all_text_editable"], "policy.require_all_text_editable"
            )
        if "require_notes" in data:
            known["require_notes"] = ensure_bool(data["require_notes"], "policy.require_notes")
        if "require_font_family" in data:
            known["require_font_family"] = ensure_str(
                data["require_font_family"], "policy.require_font_family"
            )
        if "require_ea_font" in data:
            known["require_ea_font"] = ensure_bool(
                data["require_ea_font"], "policy.require_ea_font"
            )
        if "min_font_pt" in data:
            known["min_font_pt"] = ensure_float(
                data["min_font_pt"], "policy.min_font_pt", exclusive_minimum=0.0
            )
        for name in ("forbid_svg_only_blip", "forbid_external_relationships"):
            if name in data:
                known[name] = ensure_bool(data[name], f"policy.{name}")
        if "max_picture_area_ratio" in data:
            raw = data["max_picture_area_ratio"]
            known["max_picture_area_ratio"] = (
                None
                if raw is None
                else ensure_float(raw, "policy.max_picture_area_ratio", minimum=0.0, maximum=1.0)
            )
        if "allowed_font_families" in data:
            raw_families = ensure_sequence(
                data["allowed_font_families"], "policy.allowed_font_families"
            )
            known["allowed_font_families"] = tuple(
                ensure_str(item, f"policy.allowed_font_families[{idx}]")
                for idx, item in enumerate(raw_families)
            )
        if "font_size_mode" in data:
            known["font_size_mode"] = ensure_str(
                data["font_size_mode"], "policy.font_size_mode"
            )
        if "reading_min_font_pt" in data:
            known["reading_min_font_pt"] = ensure_float(
                data["reading_min_font_pt"],
                "policy.reading_min_font_pt",
                exclusive_minimum=0.0,
            )
        return cls(**known)


@dataclass
class EditabilityReport(DesignModel):
    """确定性可编辑语义门报告（可 JSON 序列化，不含绝对路径/时间戳）。"""

    schema_version: int = EDITABILITY_SCHEMA_VERSION
    slide_count: int = 0
    native_object_count: int = 0
    image_object_count: int = 0
    total_object_count: int = 0
    native_object_ratio: float = 0.0
    picture_area_ratio: float = 0.0
    text_shape_count: int = 0
    table_count: int = 0
    editable_text_chars: int = 0
    editable_text_ratio: float = 0.0
    non_editable_text_pages: list[int] = field(default_factory=list)
    notes_page_count: int = 0
    notes_chars: int = 0
    missing_notes_pages: list[int] = field(default_factory=list)
    font_family: str = ""
    fonts: list[str] = field(default_factory=list)
    font_runs: int = 0
    fonts_missing_ea_cs: int = 0
    font_family_violations: int = 0
    noncompliant_font_runs: int = 0
    font_runs_missing_size: int = 0
    min_font_pt: float | None = None
    below_min_font_runs: int = 0
    svg_media_count: int = 0
    svg_only_blip_count: int = 0
    svg_only_blip_pages: list[int] = field(default_factory=list)
    external_relationships: int = 0
    external_relationship_targets: list[str] = field(default_factory=list)
    theme_style_refs: int = 0
    policy: dict[str, Any] = field(default_factory=dict)
    checks: dict[str, dict[str, Any]] = field(default_factory=dict)
    issues: list[str] = field(default_factory=list)

    @property
    def ok(self) -> bool:
        return not self.issues

    @property
    def passed(self) -> bool:
        return self.ok

    @property
    def fonts_compliant(self) -> bool:
        return self.noncompliant_font_runs == 0

    @property
    def picture_count(self) -> int:
        return self.image_object_count

    @property
    def native_ratio(self) -> float:
        return self.native_object_ratio

    @property
    def svg_only_blips(self) -> int:
        return self.svg_only_blip_count

    @property
    def runs_missing_size(self) -> int:
        return self.font_runs_missing_size

    def validate(self) -> None:
        ensure_int(self.schema_version, "schema_version")
        if self.schema_version != EDITABILITY_SCHEMA_VERSION:
            raise DesignValidationError(
                f"不支持的 editability schema_version={self.schema_version}",
                field="schema_version",
            )
        ensure_int(self.slide_count, "slide_count", minimum=0)
        for name in (
            "native_object_count",
            "image_object_count",
            "total_object_count",
            "text_shape_count",
            "table_count",
            "editable_text_chars",
            "notes_page_count",
            "notes_chars",
            "font_runs",
            "fonts_missing_ea_cs",
            "font_family_violations",
            "noncompliant_font_runs",
            "font_runs_missing_size",
            "below_min_font_runs",
            "svg_media_count",
            "svg_only_blip_count",
            "external_relationships",
            "theme_style_refs",
        ):
            ensure_int(getattr(self, name), name, minimum=0)
        ensure_float(self.native_object_ratio, "native_object_ratio", minimum=0.0, maximum=1.0)
        ensure_float(self.picture_area_ratio, "picture_area_ratio", minimum=0.0)
        ensure_float(self.editable_text_ratio, "editable_text_ratio", minimum=0.0, maximum=1.0)
        for name in (
            "non_editable_text_pages",
            "missing_notes_pages",
            "svg_only_blip_pages",
        ):
            pages = ensure_sequence(getattr(self, name), name)
            for idx, page in enumerate(pages):
                ensure_int(page, f"{name}[{idx}]", minimum=1)
        if self.min_font_pt is not None:
            ensure_float(self.min_font_pt, "min_font_pt", minimum=0.0)
        ensure_str(self.font_family, "font_family", allow_empty=True)
        fonts_checked = []
        for idx, font in enumerate(ensure_sequence(self.fonts, "fonts")):
            fonts_checked.append(ensure_str(font, f"fonts[{idx}]"))
        object.__setattr__(
            self,
            "fonts",
            [redact_report_text(font) for font in fonts_checked],
        )
        targets_checked = []
        for idx, target in enumerate(
            ensure_sequence(
                self.external_relationship_targets, "external_relationship_targets"
            )
        ):
            targets_checked.append(
                ensure_str(target, f"external_relationship_targets[{idx}]")
            )
        object.__setattr__(
            self,
            "external_relationship_targets",
            [redact_report_text(target) for target in targets_checked],
        )
        object.__setattr__(
            self, "font_family", redact_report_text(self.font_family)
        )
        policy = ensure_mapping(self.policy, "policy")
        sanitized_policy = _redact_report_value(dict(policy), "policy")
        if not isinstance(sanitized_policy, dict):
            raise DesignValidationError("必须是对象", field="policy")
        object.__setattr__(self, "policy", sanitized_policy)
        checks = ensure_mapping(self.checks, "checks")
        sanitized_checks: dict[str, Any] = {}
        for key, value in checks.items():
            if not isinstance(key, str) or not key:
                raise DesignValidationError("check 名称必须是非空字符串", field="checks")
            if not isinstance(value, Mapping):
                raise DesignValidationError("check 必须是对象", field=f"checks.{key}")
            cleaned_check = _redact_report_value(dict(value), f"checks.{key}")
            if not isinstance(cleaned_check, dict):
                raise DesignValidationError("必须是对象", field=f"checks.{key}")
            sanitized_checks[redact_report_text(key)] = cleaned_check
        object.__setattr__(self, "checks", sanitized_checks)
        issues = ensure_sequence(self.issues, "issues")
        issues_checked = []
        for idx, issue in enumerate(issues):
            issues_checked.append(ensure_str(issue, f"issues[{idx}]"))
        object.__setattr__(
            self, "issues", [redact_report_text(issue) for issue in issues_checked]
        )

    def to_dict(self) -> dict[str, Any]:
        payload: dict[str, Any] = {
            "schema_version": self.schema_version,
            "ok": self.ok,
            "passed": self.ok,
            "slide_count": self.slide_count,
            "native_object_count": self.native_object_count,
            "image_object_count": self.image_object_count,
            "total_object_count": self.total_object_count,
            "native_object_ratio": self.native_object_ratio,
            "picture_area_ratio": self.picture_area_ratio,
            "text_shape_count": self.text_shape_count,
            "table_count": self.table_count,
            "editable_text_chars": self.editable_text_chars,
            "editable_text_ratio": self.editable_text_ratio,
            "non_editable_text_pages": list(self.non_editable_text_pages),
            "notes_page_count": self.notes_page_count,
            "notes_chars": self.notes_chars,
            "missing_notes_pages": list(self.missing_notes_pages),
            "font_family": self.font_family,
            "fonts": list(self.fonts),
            "font_runs": self.font_runs,
            "fonts_missing_ea_cs": self.fonts_missing_ea_cs,
            "font_family_violations": self.font_family_violations,
            "noncompliant_font_runs": self.noncompliant_font_runs,
            "fonts_compliant": self.fonts_compliant,
            "font_runs_missing_size": self.font_runs_missing_size,
            "runs_missing_size": self.font_runs_missing_size,
            "min_font_pt": self.min_font_pt,
            "below_min_font_runs": self.below_min_font_runs,
            "svg_media_count": self.svg_media_count,
            "svg_only_blip_count": self.svg_only_blip_count,
            "svg_only_blip_pages": list(self.svg_only_blip_pages),
            "external_relationships": self.external_relationships,
            "external_relationship_targets": list(self.external_relationship_targets),
            "theme_style_refs": self.theme_style_refs,
            "policy": dict(self.policy),
            "checks": dict(self.checks),
            "issues": list(self.issues),
        }
        cleaned = _redact_report_value(payload, "report")
        if not isinstance(cleaned, dict):
            raise DesignValidationError("必须是对象", field="report")
        return cleaned

    @classmethod
    def from_dict(cls, data: Mapping[str, Any]) -> EditabilityReport:
        allowed = tuple(cls.__dataclass_fields__.keys()) + (
        "ok",
        "passed",
        "fonts_compliant",
        "picture_count",
        "native_ratio",
        "svg_only_blips",
        "runs_missing_size",
    )
        ensure_keys(data, "editability", allowed=allowed)
        checks_raw = ensure_mapping(data.get("checks", {}), "checks")
        checks: dict[str, dict[str, Any]] = {}
        for key, value in checks_raw.items():
            mapping = ensure_mapping(value, f"checks.{key}")
            cleaned = _redact_report_value(dict(mapping), f"checks.{key}")
            if not isinstance(cleaned, dict):
                raise DesignValidationError("必须是对象", field=f"checks.{key}")
            checks[redact_report_text(str(key))] = cleaned
        policy_raw = ensure_mapping(data.get("policy", {}), "policy")
        policy = _redact_report_value(dict(policy_raw), "policy")
        if not isinstance(policy, dict):
            raise DesignValidationError("必须是对象", field="policy")
        report = cls(
            schema_version=ensure_int(
                data.get("schema_version", EDITABILITY_SCHEMA_VERSION), "schema_version"
            ),
            slide_count=ensure_int(data.get("slide_count", 0), "slide_count", minimum=0),
            native_object_count=ensure_int(
                data.get("native_object_count", 0), "native_object_count", minimum=0
            ),
            image_object_count=ensure_int(
                data.get("image_object_count", 0), "image_object_count", minimum=0
            ),
            total_object_count=ensure_int(
                data.get("total_object_count", 0), "total_object_count", minimum=0
            ),
            native_object_ratio=ensure_float(
                data.get("native_object_ratio", 0.0),
                "native_object_ratio",
                minimum=0.0,
                maximum=1.0,
            ),
            picture_area_ratio=ensure_float(
                data.get("picture_area_ratio", 0.0), "picture_area_ratio", minimum=0.0
            ),
            text_shape_count=ensure_int(
                data.get("text_shape_count", 0), "text_shape_count", minimum=0
            ),
            table_count=ensure_int(data.get("table_count", 0), "table_count", minimum=0),
            editable_text_chars=ensure_int(
                data.get("editable_text_chars", 0), "editable_text_chars", minimum=0
            ),
            editable_text_ratio=ensure_float(
                data.get("editable_text_ratio", 0.0),
                "editable_text_ratio",
                minimum=0.0,
                maximum=1.0,
            ),
            non_editable_text_pages=[
                ensure_int(item, f"non_editable_text_pages[{idx}]", minimum=1)
                for idx, item in enumerate(
                    ensure_sequence(
                        data.get("non_editable_text_pages", []), "non_editable_text_pages"
                    )
                )
            ],
            notes_page_count=ensure_int(
                data.get("notes_page_count", 0), "notes_page_count", minimum=0
            ),
            notes_chars=ensure_int(data.get("notes_chars", 0), "notes_chars", minimum=0),
            missing_notes_pages=[
                ensure_int(item, f"missing_notes_pages[{idx}]", minimum=1)
                for idx, item in enumerate(
                    ensure_sequence(data.get("missing_notes_pages", []), "missing_notes_pages")
                )
            ],
            font_family=ensure_str(
                data.get("font_family", ""), "font_family", allow_empty=True
            ),
            fonts=[
                ensure_str(item, f"fonts[{idx}]")
                for idx, item in enumerate(ensure_sequence(data.get("fonts", []), "fonts"))
            ],
            font_runs=ensure_int(data.get("font_runs", 0), "font_runs", minimum=0),
            fonts_missing_ea_cs=ensure_int(
                data.get("fonts_missing_ea_cs", 0), "fonts_missing_ea_cs", minimum=0
            ),
            font_family_violations=ensure_int(
                data.get("font_family_violations", 0), "font_family_violations", minimum=0
            ),
            noncompliant_font_runs=ensure_int(
                data.get("noncompliant_font_runs", 0), "noncompliant_font_runs", minimum=0
            ),
            font_runs_missing_size=ensure_int(
                data.get(
                    "font_runs_missing_size",
                    data.get("runs_missing_size", 0),
                ),
                "font_runs_missing_size",
                minimum=0,
            ),
            min_font_pt=(
                None
                if data.get("min_font_pt") is None
                else ensure_float(data["min_font_pt"], "min_font_pt", minimum=0.0)
            ),
            below_min_font_runs=ensure_int(
                data.get("below_min_font_runs", 0), "below_min_font_runs", minimum=0
            ),
            svg_media_count=ensure_int(
                data.get("svg_media_count", 0), "svg_media_count", minimum=0
            ),
            svg_only_blip_count=ensure_int(
                data.get("svg_only_blip_count", 0), "svg_only_blip_count", minimum=0
            ),
            svg_only_blip_pages=[
                ensure_int(item, f"svg_only_blip_pages[{idx}]", minimum=1)
                for idx, item in enumerate(
                    ensure_sequence(data.get("svg_only_blip_pages", []), "svg_only_blip_pages")
                )
            ],
            external_relationships=ensure_int(
                data.get("external_relationships", 0), "external_relationships", minimum=0
            ),
            external_relationship_targets=[
                ensure_str(item, f"external_relationship_targets[{idx}]")
                for idx, item in enumerate(
                    ensure_sequence(
                        data.get("external_relationship_targets", []),
                        "external_relationship_targets",
                    )
                )
            ],
            theme_style_refs=ensure_int(
                data.get("theme_style_refs", 0), "theme_style_refs", minimum=0
            ),
            policy=policy,
            checks=checks,
            issues=[
                ensure_str(item, f"issues[{idx}]")
                for idx, item in enumerate(ensure_sequence(data.get("issues", []), "issues"))
            ],
        )
        if "ok" in data:
            expected_ok = ensure_bool(data["ok"], "ok")
            if expected_ok != report.ok:
                raise DesignValidationError("ok 与 issues 不一致", field="ok")
        return report


def _local(tag: str) -> str:
    return tag.rsplit("}", 1)[-1]


def _safe_attr(shape: Any, name: str) -> Any:
    try:
        return getattr(shape, name)
    except Exception:
        return None


def _iter_leaf_shapes(shapes: Any) -> list[Any]:
    out: list[Any] = []
    try:
        items = list(shapes)
    except Exception:
        return out
    for shape in items:
        if _safe_attr(shape, "shape_type") == MSO_SHAPE_TYPE.GROUP:
            try:
                children = list(shape.shapes)
            except Exception:
                children = []
            if children:
                out.extend(_iter_leaf_shapes(children))
            else:
                out.append(shape)
        else:
            out.append(shape)
    return out


def _run_faces(run: Any) -> dict[str, str | None]:
    faces: dict[str, str | None] = {"latin": None, "ea": None, "cs": None}
    element = getattr(run, "_r", None)
    if element is None:
        return faces
    r_pr = element.find(qn("a:rPr"))
    if r_pr is None:
        return faces
    for key, tag in (("latin", "a:latin"), ("ea", "a:ea"), ("cs", "a:cs")):
        child = r_pr.find(qn(tag))
        if child is not None:
            typeface = child.get("typeface")
            if typeface and typeface.strip():
                faces[key] = typeface.strip()
    return faces


def _font_matches(name: str | None, required: str) -> bool:
    if name is None:
        return False
    if normalize_font_name(required) == normalize_font_name(FONT_FAMILY):
        return is_font_family_allowed(name)
    return normalize_font_name(name) == normalize_font_name(required)


def _font_matches_allowed(name: str | None, allowed: Sequence[str]) -> bool:
    return any(_font_matches(name, target) for target in allowed)



def _find_child(element: Any, local: str) -> Any | None:
    if element is None:
        return None
    try:
        for child in element:
            if _local(str(getattr(child, "tag", ""))) == local:
                return child
    except Exception:
        return None
    return None


def _children_by_local(element: Any, local: str) -> list[Any]:
    if element is None:
        return []
    out: list[Any] = []
    try:
        for child in element:
            if _local(str(getattr(child, "tag", ""))) == local:
                out.append(child)
    except Exception:
        return []
    return out


def _rpr_size_pt(rpr: Any) -> float | None:
    if rpr is None:
        return None
    raw = rpr.get("sz") if hasattr(rpr, "get") else None
    if raw is None or raw == "":
        return None
    try:
        value = float(raw) / 100.0
    except (TypeError, ValueError):
        return None
    return value if value > 0 else None


def _lvl_size_pt(container: Any, level: int) -> float | None:
    if container is None:
        return None
    levels = [level]
    if level != 0:
        levels.append(0)
    for lvl in levels:
        lvl_elem = _find_child(container, f"lvl{lvl + 1}pPr")
        if lvl_elem is None:
            continue
        size = _rpr_size_pt(_find_child(lvl_elem, "defRPr"))
        if size is not None:
            return size
    def_ppr = _find_child(container, "defPPr")
    if def_ppr is not None:
        size = _rpr_size_pt(_find_child(def_ppr, "defRPr"))
        if size is not None:
            return size
    return None


def _tx_body_lst_size_pt(tx_body: Any, level: int) -> float | None:
    return _lvl_size_pt(_find_child(tx_body, "lstStyle"), level)


def _shape_style_size_pt(shape: Any, level: int) -> float | None:
    element = _safe_attr(shape, "_element")
    if element is None:
        return None
    tx_body = _find_child(element, "txBody")
    size = _tx_body_lst_size_pt(tx_body, level)
    if size is not None:
        return size
    if tx_body is None:
        return None
    for para in _children_by_local(tx_body, "p"):
        p_pr = _find_child(para, "pPr")
        if p_pr is not None:
            size = _rpr_size_pt(_find_child(p_pr, "defRPr"))
            if size is not None:
                return size
        for run_el in _children_by_local(para, "r"):
            size = _rpr_size_pt(_find_child(run_el, "rPr"))
            if size is not None:
                return size
    return None


def _placeholder_info(shape: Any) -> tuple[int | None, str] | None:
    try:
        if not bool(getattr(shape, "is_placeholder", False)):
            return None
        fmt = shape.placeholder_format
        idx_raw = getattr(fmt, "idx", None)
        idx = None
        if isinstance(idx_raw, int) and not isinstance(idx_raw, bool):
            idx = idx_raw
        ptype = getattr(fmt, "type", None)
        name = str(getattr(ptype, "name", ptype) or "").upper()
        return idx, name
    except Exception:
        return None


def _owner_placeholders(owner: Any) -> list[Any]:
    try:
        return list(owner.placeholders)
    except Exception:
        pass
    out: list[Any] = []
    try:
        for shape in owner.shapes:
            try:
                if bool(getattr(shape, "is_placeholder", False)):
                    out.append(shape)
            except Exception:
                continue
    except Exception:
        return []
    return out


def _match_placeholder(owner: Any, idx: int | None, type_name: str) -> Any | None:
    placeholders = _owner_placeholders(owner)
    if idx is not None:
        for shape in placeholders:
            try:
                if shape.placeholder_format.idx == idx:
                    return shape
            except Exception:
                continue
    if type_name:
        for shape in placeholders:
            try:
                ptype = shape.placeholder_format.type
                name = str(getattr(ptype, "name", ptype) or "").upper()
                if name == type_name:
                    return shape
            except Exception:
                continue
    return None


def _master_style_name(type_name: str) -> str:
    name = type_name.upper()
    if name in ("DATE", "FOOTER", "SLIDE_NUMBER", "HEADER", "OTHER", ""):
        return "otherStyle"
    if "TITLE" in name and "SUBTITLE" not in name:
        return "titleStyle"
    return "bodyStyle"


class _FontSizeResolver:
    def __init__(self, prs: PptxPresentation, slide: Any) -> None:
        self._pres_element = _safe_attr(prs, "_element")
        layout = _safe_attr(slide, "slide_layout")
        master = _safe_attr(layout, "slide_master") if layout is not None else None
        self._layout = layout
        self._master = master
        self._default_style = _find_child(self._pres_element, "defaultTextStyle")
        master_element = _safe_attr(master, "_element") if master is not None else None
        self._master_styles = _find_child(master_element, "txStyles")

    def resolve(
        self,
        run: Any,
        paragraph: Any,
        frame: Any,
        placeholder: tuple[int | None, str] | None,
    ) -> float | None:
        run_element = _safe_attr(run, "_r")
        size = _rpr_size_pt(_find_child(run_element, "rPr"))
        if size is not None:
            return size
        paragraph_element = _safe_attr(paragraph, "_p")
        p_pr = _find_child(paragraph_element, "pPr")
        if p_pr is not None:
            size = _rpr_size_pt(_find_child(p_pr, "defRPr"))
            if size is not None:
                return size
        level_raw = _safe_attr(paragraph, "level")
        try:
            level = max(0, min(8, int(level_raw)))
        except (TypeError, ValueError):
            level = 0
        tx_body = _safe_attr(frame, "_txBody")
        size = _tx_body_lst_size_pt(tx_body, level)
        if size is not None:
            return size
        if placeholder is not None:
            idx, type_name = placeholder
            if self._layout is not None:
                layout_ph = _match_placeholder(self._layout, idx, type_name)
                if layout_ph is not None:
                    size = _shape_style_size_pt(layout_ph, level)
                    if size is not None:
                        return size
            if self._master is not None:
                master_ph = _match_placeholder(self._master, idx, type_name)
                if master_ph is not None:
                    size = _shape_style_size_pt(master_ph, level)
                    if size is not None:
                        return size
            if self._master_styles is not None:
                style = _find_child(
                    self._master_styles, _master_style_name(type_name)
                )
                size = _lvl_size_pt(style, level)
                if size is not None:
                    return size
        size = _lvl_size_pt(self._default_style, level)
        if size is not None:
            return size
        return None

def _iter_shape_frames(shape: Any) -> list[Any]:
    frames: list[Any] = []
    if bool(_safe_attr(shape, "has_text_frame")):
        frame = _safe_attr(shape, "text_frame")
        if frame is not None:
            frames.append(frame)
    if bool(_safe_attr(shape, "has_table")):
        table = _safe_attr(shape, "table")
        if table is not None:
            try:
                for row in table.rows:
                    for cell in row.cells:
                        frames.append(cell.text_frame)
            except Exception:
                pass
    return frames


def _shape_text_chars(shape: Any) -> int:
    if bool(_safe_attr(shape, "has_table")):
        table = _safe_attr(shape, "table")
        total = 0
        if table is not None:
            try:
                for row in table.rows:
                    for cell in row.cells:
                        total += len(str(cell.text).strip())
            except Exception:
                return 0
        return total
    if bool(_safe_attr(shape, "has_text_frame")):
        frame = _safe_attr(shape, "text_frame")
        if frame is None:
            return 0
        try:
            return len(str(frame.text).strip())
        except Exception:
            return 0
    return 0


def _part_content_types(
    zf: zipfile.ZipFile, names: set[str]
) -> tuple[dict[str, str], dict[str, str]]:
    defaults: dict[str, str] = {}
    overrides: dict[str, str] = {}
    if "[Content_Types].xml" not in names:
        return defaults, overrides
    try:
        root = ET.fromstring(zf.read("[Content_Types].xml"))
    except (ET.ParseError, KeyError, OSError):
        return defaults, overrides
    for elem in root.iter():
        local = _local(elem.tag)
        if local == "Default":
            ext = (elem.get("Extension") or "").lower()
            ctype = elem.get("ContentType") or ""
            if ext:
                defaults[ext] = ctype
        elif local == "Override":
            part = (elem.get("PartName") or "").lstrip("/")
            ctype = elem.get("ContentType") or ""
            if part:
                overrides[part] = ctype
    return defaults, overrides


def _mime_for(part: str, defaults: dict[str, str], overrides: dict[str, str]) -> str:
    if part in overrides:
        return overrides[part]
    ext = part.rsplit(".", 1)[-1].lower() if "." in part else ""
    return defaults.get(ext, "")


def _rels_source_part(rels_name: str) -> str:
    if rels_name == "_rels/.rels":
        return ""
    directory = posixpath.dirname(rels_name)
    if directory.endswith("_rels"):
        source_dir = posixpath.dirname(directory)
    else:
        source_dir = directory
    file_part = posixpath.basename(rels_name)
    source_name = file_part[:-5] if file_part.endswith(".rels") else file_part
    if not source_dir:
        return source_name
    return posixpath.join(source_dir, source_name)


def _resolve_rel_target(source_part: str, target: str) -> str:
    clean = unquote(target.split("#", 1)[0])
    if clean.startswith("/"):
        return posixpath.normpath(clean.lstrip("/"))
    base_dir = posixpath.dirname(source_part)
    joined = posixpath.join(base_dir, clean) if base_dir else clean
    return posixpath.normpath(joined)


@dataclass(frozen=True)
class _Rel:
    rel_type: str
    target: str
    external: bool


def _scan_package(
    zf: zipfile.ZipFile,
    names: set[str],
    slide_parts: Sequence[tuple[int, str]],
) -> dict[str, Any]:
    defaults, overrides = _part_content_types(zf, names)
    svg_parts: set[str] = {
        name
        for name in names
        if name.lower().endswith(".svg")
        or "svg" in _mime_for(name, defaults, overrides).lower()
    }
    external_entries: list[tuple[str, str, str, str]] = []
    rels_by_source: dict[str, dict[str, _Rel]] = {}
    for name in sorted(names):
        if not name.endswith(".rels"):
            continue
        try:
            root = ET.fromstring(zf.read(name))
        except (ET.ParseError, KeyError, OSError):
            continue
        source_part = _rels_source_part(name)
        source_rels = rels_by_source.setdefault(source_part, {})
        for rel in root.iter():
            if _local(rel.tag) != "Relationship":
                continue
            rid = rel.get("Id") or ""
            target = rel.get("Target") or ""
            rel_type = (rel.get("Type") or "").rsplit("/", 1)[-1]
            external = rel.get("TargetMode") == "External"
            if external:
                external_entries.append(
                    (
                        source_part or "/",
                        rid,
                        rel_type,
                        redact_report_text(target),
                    )
                )
                if rid:
                    source_rels[rid] = _Rel(rel_type, target, True)
                continue
            if rid:
                source_rels[rid] = _Rel(
                    rel_type, _resolve_rel_target(source_part, target), False
                )

    svg_only_events: list[int] = []
    for page_no, slide_part in slide_parts:
        if slide_part not in names:
            continue
        try:
            root = ET.fromstring(zf.read(slide_part))
        except (ET.ParseError, KeyError, OSError):
            continue
        slide_rels = rels_by_source.get(slide_part, {})
        for blip in root.iter():
            if _local(blip.tag) != "blip":
                continue
            rids: list[str] = []
            for node in blip.iter():
                for attr_name, attr_value in node.attrib.items():
                    if _local(attr_name) in ("embed", "link") and attr_value:
                        if attr_value not in rids:
                            rids.append(attr_value)
            has_svg = False
            has_raster = False
            for rid in rids:
                blip_rel = slide_rels.get(rid)
                if blip_rel is None or blip_rel.external:
                    continue
                if blip_rel.rel_type and blip_rel.rel_type != _IMAGE_REL_TYPE:
                    continue
                target = blip_rel.target
                if target in svg_parts or target.lower().endswith(".svg"):
                    has_svg = True
                    continue
                mime = _mime_for(target, defaults, overrides).lower()
                ext = target.rsplit(".", 1)[-1].lower() if "." in target else ""
                is_image_type = mime.startswith("image/")
                if target in names and not mime.startswith("image/svg") and (
                    ext in _RASTER_EXTENSIONS or is_image_type
                ):
                    has_raster = True
            if has_svg and not has_raster:
                svg_only_events.append(page_no)

    external_entries.sort()
    svg_media_count = sum(
        1 for name in names if name.startswith("ppt/media/") and name.lower().endswith(".svg")
    )
    return {
        "svg_only_blip_count": len(svg_only_events),
        "svg_only_blip_pages": sorted(set(svg_only_events)),
        "external_entries": external_entries,
        "svg_media_count": svg_media_count,
    }


def _analyze_deck(
    prs: PptxPresentation,
    path: Path,
    *,
    required_font_family: str,
    min_font_pt: float,
    allowed_font_families: Sequence[str] | None = None,
) -> dict[str, Any]:
    allowed_families = tuple(allowed_font_families or (required_font_family,))
    slides = list(prs.slides)
    if not slides:
        raise DesignInputError("PPTX 不包含任何幻灯片", code="pptx_empty")
    slide_width = float(prs.slide_width or 0)
    slide_height = float(prs.slide_height or 0)
    total_area = slide_width * slide_height * max(1, len(slides))

    native_objects = 0
    image_objects = 0
    total_objects = 0
    picture_area = 0.0
    text_shape_count = 0
    table_count = 0
    editable_text_chars = 0
    notes_page_count = 0
    notes_chars = 0
    missing_notes_pages: list[int] = []
    theme_style_refs = 0
    font_runs = 0
    fonts_missing_ea_cs = 0
    font_family_violations = 0
    noncompliant_font_runs = 0
    below_min_font_runs = 0
    font_runs_missing_size = 0
    min_font: float | None = None
    fonts: set[str] = set()
    non_editable_pages: list[int] = []

    image_types: set[Any] = {MSO_SHAPE_TYPE.PICTURE, MSO_SHAPE_TYPE.LINKED_PICTURE}
    media_type = getattr(MSO_SHAPE_TYPE, "MEDIA", None)
    if media_type is not None:
        image_types.add(media_type)

    for page_no, slide in enumerate(slides, start=1):
        slide_text_chars = 0
        slide_image_area = 0.0
        size_resolver = _FontSizeResolver(prs, slide)
        leaf_shapes = _iter_leaf_shapes(slide.shapes)
        for shape in leaf_shapes:
            total_objects += 1
            shape_type = _safe_attr(shape, "shape_type")
            element = _safe_attr(shape, "_element")
            tag = _local(str(getattr(element, "tag", "")))
            is_image = shape_type in image_types or tag == "pic"
            if is_image:
                image_objects += 1
                width = _safe_attr(shape, "width")
                height = _safe_attr(shape, "height")
                if width is not None and height is not None:
                    try:
                        area = float(width) * float(height)
                        slide_image_area += max(0.0, area)
                    except (TypeError, ValueError):
                        pass
            else:
                native_objects += 1
            if bool(_safe_attr(shape, "has_table")):
                table_count += 1
            if element is not None:
                try:
                    if element.findall(qn("p:style")):
                        theme_style_refs += 1
                except Exception:
                    pass
            chars = _shape_text_chars(shape)
            if chars:
                slide_text_chars += chars
                if bool(_safe_attr(shape, "has_text_frame")):
                    text_shape_count += 1
            placeholder = _placeholder_info(shape)
            for frame in _iter_shape_frames(shape):
                try:
                    paragraphs = list(frame.paragraphs)
                except Exception:
                    paragraphs = []
                for paragraph in paragraphs:
                    try:
                        runs = list(paragraph.runs)
                    except Exception:
                        runs = []
                    for run in runs:
                        text = _safe_attr(run, "text")
                        if not isinstance(text, str) or not text:
                            continue
                        font_runs += 1
                        faces = _run_faces(run)
                        present = [value for value in faces.values() if value]
                        fonts.update(present)
                        family_ok = all(
                            _font_matches_allowed(value, allowed_families)
                            for value in present
                        ) and bool(faces["latin"])
                        ea_ok = _font_matches_allowed(faces["ea"], allowed_families)
                        cs_ok = _font_matches_allowed(faces["cs"], allowed_families)
                        if not (ea_ok and cs_ok):
                            fonts_missing_ea_cs += 1
                        if not family_ok:
                            font_family_violations += 1
                        if not (family_ok and ea_ok and cs_ok):
                            noncompliant_font_runs += 1
                        effective_pt = size_resolver.resolve(
                            run, paragraph, frame, placeholder
                        )
                        if effective_pt is None:
                            font_runs_missing_size += 1
                        else:
                            if min_font is None or effective_pt < min_font:
                                min_font = effective_pt
                            if effective_pt < min_font_pt:
                                below_min_font_runs += 1
        editable_text_chars += slide_text_chars
        picture_area += slide_image_area
        if slide_image_area > 0 and slide_text_chars == 0:
            try:
                slide_area = slide_width * slide_height
                if slide_area > 0 and slide_image_area / slide_area >= 0.5:
                    non_editable_pages.append(page_no)
            except Exception:
                pass
        try:
            has_notes = bool(getattr(slide, "has_notes_slide", False))
        except Exception:
            has_notes = False
        note_text = ""
        if has_notes:
            try:
                note_text = str(slide.notes_slide.notes_text_frame.text or "").strip()
            except Exception:
                note_text = ""
        if note_text:
            notes_page_count += 1
            notes_chars += len(note_text)
        else:
            missing_notes_pages.append(page_no)

    slide_parts: list[tuple[int, str]] = []
    for page_no, slide in enumerate(slides, start=1):
        try:
            part_name = str(slide.part.partname).lstrip("/")
        except Exception:
            part_name = ""
        slide_parts.append((page_no, part_name))

    try:
        with zipfile.ZipFile(path) as zf:
            names = {info.filename for info in zf.infolist()}
            package = _scan_package(zf, names, slide_parts)
    except (OSError, zipfile.BadZipFile) as exc:
        raise DesignInputError("无法读取 PPTX 包", code="pptx_invalid") from exc

    non_editable_pages = sorted(set(non_editable_pages))
    total_objects_safe = total_objects
    native_ratio = native_objects / total_objects_safe if total_objects_safe else 0.0
    picture_ratio = picture_area / total_area if total_area > 0 else 0.0
    editable_text_ratio = (
        0.0
        if editable_text_chars == 0 or len(slides) == 0
        else round(1.0 - len(non_editable_pages) / len(slides), 6)
    )
    sorted_fonts = sorted(fonts)
    if len(sorted_fonts) == 1:
        font_family = sorted_fonts[0]
    elif sorted_fonts:
        font_family = ", ".join(sorted_fonts)
    else:
        font_family = ""
    return {
        "slide_count": len(slides),
        "native_object_count": native_objects,
        "image_object_count": image_objects,
        "total_object_count": total_objects,
        "native_object_ratio": round(native_ratio, 6),
        "picture_area_ratio": round(picture_ratio, 6),
        "text_shape_count": text_shape_count,
        "table_count": table_count,
        "editable_text_chars": editable_text_chars,
        "editable_text_ratio": editable_text_ratio,
        "non_editable_text_pages": non_editable_pages,
        "notes_page_count": notes_page_count,
        "notes_chars": notes_chars,
        "missing_notes_pages": missing_notes_pages,
        "font_family": font_family,
        "fonts": sorted_fonts,
        "font_runs": font_runs,
        "fonts_missing_ea_cs": fonts_missing_ea_cs,
        "font_family_violations": font_family_violations,
        "noncompliant_font_runs": noncompliant_font_runs,
        "font_runs_missing_size": font_runs_missing_size,
        "min_font_pt": round(min_font, 2) if min_font is not None else None,
        "below_min_font_runs": below_min_font_runs,
        "svg_media_count": int(package["svg_media_count"]),
        "svg_only_blip_pages": list(package["svg_only_blip_pages"]),
        "svg_only_blip_count": int(package["svg_only_blip_count"]),
        "external_relationships": len(package["external_entries"]),
        "external_relationship_targets": [
            f"{source}:{rid}:{rel_type}:{target}"
            for source, rid, rel_type, target in package["external_entries"]
        ],
        "theme_style_refs": theme_style_refs,
    }


def _evaluate_checks(
    policy: GatePolicy, metrics: Mapping[str, Any]
) -> tuple[dict[str, dict[str, Any]], list[str]]:
    checks: dict[str, dict[str, Any]] = {}
    issues: list[str] = []

    def record(name: str, ok: bool, details: dict[str, Any], message: str) -> None:
        checks[name] = {"ok": bool(ok), **details}
        if not ok:
            issues.append(f"{name}: {message}")

    ratio = float(metrics["native_object_ratio"])
    record(
        "min_native_object_ratio",
        ratio >= policy.min_native_object_ratio,
        {"actual": ratio, "limit": policy.min_native_object_ratio},
        f"native_object_ratio {ratio:.4f} < {policy.min_native_object_ratio:.4f}",
    )

    editable_chars = int(metrics["editable_text_chars"])
    editable_ratio = float(metrics["editable_text_ratio"])
    suspect_pages = list(metrics["non_editable_text_pages"])
    text_ok = editable_chars > 0 and not suspect_pages
    record(
        "require_all_text_editable",
        (not policy.require_all_text_editable) or text_ok,
        {
            "required": policy.require_all_text_editable,
            "editable_text_chars": editable_chars,
            "editable_text_ratio": editable_ratio,
            "non_editable_text_pages": suspect_pages,
        },
        (
            f"可抽取文本仅 {editable_chars} 字符或存在整页图片非可编辑页 "
            f"{suspect_pages}（比例 {editable_ratio:.4f}）"
        ),
    )

    slide_count = int(metrics["slide_count"])
    notes_page_count = int(metrics["notes_page_count"])
    missing_notes = list(metrics["missing_notes_pages"])
    record(
        "require_notes",
        (not policy.require_notes)
        or (notes_page_count >= slide_count and not missing_notes),
        {
            "required": policy.require_notes,
            "notes_page_count": notes_page_count,
            "slide_count": slide_count,
            "missing_pages": missing_notes,
        },
        f"notes 覆盖 {notes_page_count}/{slide_count} 页",
    )

    family_violations = int(metrics["font_family_violations"])
    allowed_families = list(policy.allowed_families())
    record(
        "require_font_family",
        family_violations == 0,
        {
            "expected": policy.require_font_family,
            "allowed_families": allowed_families,
            "actual": metrics["font_family"],
            "actual_families": list(metrics["fonts"]),
            "fonts": list(metrics["fonts"]),
            "violations": family_violations,
            "font_runs": int(metrics["font_runs"]),
        },
        (
            f"{family_violations} 个 run 缺少或未使用允许字体 {allowed_families!r}，"
            f"detected={metrics['fonts']}"
        ),
    )

    missing_ea = int(metrics["fonts_missing_ea_cs"])
    record(
        "require_ea_font",
        (not policy.require_ea_font) or missing_ea == 0,
        {
            "required": policy.require_ea_font,
            "fonts_missing_ea_cs": missing_ea,
            "font_runs": int(metrics["font_runs"]),
        },
        f"{missing_ea} 个 run 缺少或未统一 ea/cs 字体标签",
    )

    actual_min = metrics["min_font_pt"]
    has_runs = int(metrics["font_runs"]) > 0
    below = int(metrics["below_min_font_runs"])
    missing_size = int(metrics.get("font_runs_missing_size", 0))
    font_limit = policy.effective_min_font_pt()
    if not has_runs:
        min_ok = True
    elif missing_size > 0:
        min_ok = False
    elif actual_min is None:
        min_ok = False
    else:
        min_ok = float(actual_min) >= font_limit and below == 0
    if min_ok:
        min_message = ""
    elif missing_size > 0:
        min_message = (
            f"{missing_size} 个文本 run 字号无法确定（未显式且继承链无字号定义）"
        )
    elif actual_min is None:
        min_message = "文本 run 未显式设置字号，无法验证字号下限"
    else:
        min_message = (
            f"最小字号 {actual_min}pt 低于下限 {font_limit:g}pt"
            f"（mode={policy.font_size_mode}）"
        )
    record(
        "min_font_pt",
        min_ok,
        {
            "actual": actual_min,
            "limit": font_limit,
            "mode": policy.font_size_mode,
            "below_min_runs": below,
            "font_runs_missing_size": missing_size,
            "font_runs": int(metrics["font_runs"]),
        },
        min_message,
    )

    svg_only = int(metrics["svg_only_blip_count"])
    record(
        "forbid_svg_only_blip",
        (not policy.forbid_svg_only_blip) or svg_only == 0,
        {
            "required": policy.forbid_svg_only_blip,
            "svg_only_blip_count": svg_only,
            "svg_only_blip_pages": list(metrics["svg_only_blip_pages"]),
            "svg_media_count": int(metrics["svg_media_count"]),
        },
        f"存在 {svg_only} 个无 PNG fallback 的 SVG-only blip",
    )

    external = int(metrics["external_relationships"])
    record(
        "forbid_external_relationships",
        (not policy.forbid_external_relationships) or external == 0,
        {
            "required": policy.forbid_external_relationships,
            "external_relationships": external,
            "targets": list(metrics["external_relationship_targets"]),
        },
        f"存在 {external} 个外部关系",
    )

    picture_ratio = float(metrics["picture_area_ratio"])
    limit = policy.max_picture_area_ratio
    area_ok = limit is None or picture_ratio <= float(limit) + 1e-9
    record(
        "max_picture_area_ratio",
        area_ok,
        {"actual": picture_ratio, "limit": limit},
        f"图片面积占比 {picture_ratio:.4f} > {limit}",
    )
    return checks, issues


def evaluate_editability(
    pptx: str | Path,
    policy: GatePolicy | Mapping[str, Any] | None = None,
) -> EditabilityReport:
    """只读解析 PPTX 并输出确定性可编辑语义门报告。

    ``policy`` 可为 GatePolicy、其 dict 或 None（默认策略）。缺文件/坏 PPTX/
    空稿显式抛 ``DesignInputError``；本函数绝不修改源文件。
    """
    if not isinstance(pptx, (str, Path)):
        raise DesignInputError("pptx 必须是路径", code="invalid_input")
    path = Path(pptx)
    if not path.is_file():
        raise DesignInputError("PPTX 文件不存在", code="pptx_missing")
    if policy is None:
        resolved_policy = GatePolicy()
    elif isinstance(policy, GatePolicy):
        resolved_policy = policy
    elif isinstance(policy, Mapping):
        resolved_policy = GatePolicy.from_dict(policy)
    else:
        raise DesignInputError(
            "policy 必须是 GatePolicy 或映射", code="invalid_policy"
        )
    try:
        prs = Presentation(str(path))
    except Exception as exc:
        raise DesignInputError(
            "无法解析 PPTX 文件（损坏或非 PPTX）", code="pptx_invalid"
        ) from exc
    metrics = _analyze_deck(
        prs,
        path,
        required_font_family=resolved_policy.require_font_family,
        min_font_pt=resolved_policy.effective_min_font_pt(),
        allowed_font_families=resolved_policy.allowed_families(),
    )
    checks, issues = _evaluate_checks(resolved_policy, metrics)
    return EditabilityReport(
        slide_count=int(metrics["slide_count"]),
        native_object_count=int(metrics["native_object_count"]),
        image_object_count=int(metrics["image_object_count"]),
        total_object_count=int(metrics["total_object_count"]),
        native_object_ratio=float(metrics["native_object_ratio"]),
        picture_area_ratio=float(metrics["picture_area_ratio"]),
        text_shape_count=int(metrics["text_shape_count"]),
        table_count=int(metrics["table_count"]),
        editable_text_chars=int(metrics["editable_text_chars"]),
        editable_text_ratio=float(metrics["editable_text_ratio"]),
        non_editable_text_pages=list(metrics["non_editable_text_pages"]),
        notes_page_count=int(metrics["notes_page_count"]),
        notes_chars=int(metrics["notes_chars"]),
        missing_notes_pages=list(metrics["missing_notes_pages"]),
        font_family=str(metrics["font_family"]),
        fonts=list(metrics["fonts"]),
        font_runs=int(metrics["font_runs"]),
        fonts_missing_ea_cs=int(metrics["fonts_missing_ea_cs"]),
        font_family_violations=int(metrics["font_family_violations"]),
        noncompliant_font_runs=int(metrics["noncompliant_font_runs"]),
        font_runs_missing_size=int(metrics["font_runs_missing_size"]),
        min_font_pt=metrics["min_font_pt"],
        below_min_font_runs=int(metrics["below_min_font_runs"]),
        svg_media_count=int(metrics["svg_media_count"]),
        svg_only_blip_count=int(metrics["svg_only_blip_count"]),
        svg_only_blip_pages=list(metrics["svg_only_blip_pages"]),
        external_relationships=int(metrics["external_relationships"]),
        external_relationship_targets=list(metrics["external_relationship_targets"]),
        theme_style_refs=int(metrics["theme_style_refs"]),
        policy=resolved_policy.to_dict(),
        checks=checks,
        issues=issues,
    )



def _validate_adapter_pages(raw: Any, field_name: str, slide_count: int) -> list[int]:
    seq = ensure_sequence(raw, field_name)
    pages: set[int] = set()
    for idx, item in enumerate(seq):
        page_no = ensure_int(item, f"{field_name}[{idx}]", minimum=1)
        if page_no > slide_count:
            raise DesignInputError(
                f"{field_name} 页码 {page_no} 超出幻灯片数 {slide_count}",
                code="invalid_adapter_report",
            )
        pages.add(page_no)
    return sorted(pages)


def _adapter_missing_notes_pages(
    source: Mapping[str, Any], slide_count: int
) -> list[int]:
    for key in ("missing_notes_pages", "notes_missing_pages"):
        raw = source.get(key)
        if raw is not None:
            return _validate_adapter_pages(raw, key, slide_count)
    present: set[int] | None = None
    for key in ("notes_pages", "pages_with_notes", "notes_page_numbers"):
        raw = source.get(key)
        if raw is not None:
            present = set(_validate_adapter_pages(raw, key, slide_count))
            break
    if present is None:
        raw_map = source.get("notes_by_page")
        if isinstance(raw_map, Sequence) and not isinstance(
            raw_map, (str, bytes, bytearray)
        ):
            if len(raw_map) > slide_count:
                raise DesignInputError(
                    "notes_by_page 长度超出幻灯片数", code="invalid_adapter_report"
                )
            present = {
                idx
                for idx, value in enumerate(raw_map, start=1)
                if isinstance(value, str) and value.strip()
            }
        elif isinstance(raw_map, Mapping):
            present = set()
            for key, value in raw_map.items():
                try:
                    page_no = int(key)
                except (TypeError, ValueError) as exc:
                    raise DesignInputError(
                        "notes_by_page 页码必须是整数", code="invalid_adapter_report"
                    ) from exc
                if page_no < 1 or page_no > slide_count:
                    raise DesignInputError(
                        f"notes_by_page 页码 {page_no} 超出幻灯片数 {slide_count}",
                        code="invalid_adapter_report",
                    )
                if isinstance(value, str) and value.strip():
                    present.add(page_no)
    if present is None:
        return []
    return [page for page in range(1, slide_count + 1) if page not in present]


def _adapter_font_names(source: Mapping[str, Any]) -> list[str]:
    names: set[str] = set()

    def add_raw_fonts(raw: Any) -> None:
        if isinstance(raw, str):
            items: Sequence[Any] = raw.split(",")
        elif isinstance(raw, Sequence) and not isinstance(raw, (bytes, bytearray)):
            items = raw
        else:
            return
        for item in items:
            if isinstance(item, str) and item.strip():
                names.add(item.strip())

    for key in ("fonts", "font_families"):
        add_raw_fonts(source.get(key))
    if not names:
        add_raw_fonts(source.get("font_family"))
    return sorted(names)


def _adapter_optional_int(
    source: Mapping[str, Any], key: str, *, default: int = 0
) -> int:
    if key not in source or source[key] is None:
        return default
    return ensure_int(source[key], key, minimum=0)


def _adapter_optional_float(
    source: Mapping[str, Any], key: str, *, default: float = 0.0
) -> float:
    if key not in source or source[key] is None:
        return default
    return ensure_float(source[key], key, minimum=0.0)

def editability_from_adapter_report(
    adapter_report: Mapping[str, Any],
    policy: GatePolicy | Mapping[str, Any] | None = None,
) -> EditabilityReport:
    """预留 hook：将 AESTH-003 AdapterReport 的风格指标映射为 EditabilityReport。

    AESTH-003 适配器报告已包含 native_object_ratio 等字段，但其 gate 以
    editable_map 为准；本 hook 只消费其已落盘的指标 dict，不 import adapters
    模块（避免与在途分支耦合）。缺字段显式报错，不伪造通过。
    """
    if not isinstance(adapter_report, Mapping):
        raise DesignInputError("adapter_report 必须是对象", code="invalid_input")
    nested_metrics = adapter_report.get("metrics")
    source: Mapping[str, Any] = (
        nested_metrics if isinstance(nested_metrics, Mapping) else adapter_report
    )
    required = (
        "slide_count",
        "native_object_ratio",
        "editable_text_chars",
        "notes_page_count",
        "font_runs",
        "fonts_missing_ea_cs",
        "min_font_pt",
        "external_relationships",
    )
    missing = [key for key in required if key not in source]
    if missing:
        raise DesignInputError(
            "adapter_report 缺少指标字段：" + ", ".join(missing),
            code="invalid_adapter_report",
        )
    if policy is None:
        resolved_policy = GatePolicy()
    elif isinstance(policy, GatePolicy):
        resolved_policy = policy
    elif isinstance(policy, Mapping):
        resolved_policy = GatePolicy.from_dict(policy)
    else:
        raise DesignInputError("policy 必须是 GatePolicy 或映射", code="invalid_policy")
    slide_count = ensure_int(source["slide_count"], "slide_count", minimum=1)
    notes_page_count = ensure_int(source["notes_page_count"], "notes_page_count", minimum=0)
    font_runs = ensure_int(source["font_runs"], "font_runs", minimum=0)
    missing_ea = ensure_int(
        source["fonts_missing_ea_cs"], "fonts_missing_ea_cs", minimum=0
    )
    editable_chars = ensure_int(
        source["editable_text_chars"], "editable_text_chars", minimum=0
    )
    external = ensure_int(source["external_relationships"], "external_relationships", minimum=0)
    native_ratio = ensure_float(
        source["native_object_ratio"], "native_object_ratio", minimum=0.0, maximum=1.0
    )
    min_font_raw = source.get("min_font_pt")
    min_font = (
        None
        if min_font_raw is None
        else ensure_float(min_font_raw, "min_font_pt", minimum=0.0)
    )
    picture_raw = source.get("picture_count", source.get("image_object_count"))
    picture_count = (
        0
        if picture_raw is None
        else ensure_int(picture_raw, "picture_count", minimum=0)
    )
    total_raw = source.get("total_object_count")
    native_count_raw = source.get("native_object_count")
    total_objects = (
        ensure_int(total_raw, "total_object_count", minimum=0)
        if total_raw is not None
        else 0
    )
    native_objects = (
        ensure_int(native_count_raw, "native_object_count", minimum=0)
        if native_count_raw is not None
        else max(0, round(native_ratio * total_objects))
    )
    missing_notes_pages = _adapter_missing_notes_pages(source, slide_count)
    font_names = _adapter_font_names(source)
    if font_runs == 0:
        font_family_violations = 0
    elif not font_names:
        font_family_violations = font_runs
    else:
        allowed_families = resolved_policy.allowed_families()
        bad_fonts = [
            name
            for name in font_names
            if not _font_matches_allowed(name, allowed_families)
        ]
        font_family_violations = font_runs if bad_fonts else 0
    if font_runs > 0:
        reported_noncompliant = source.get("noncompliant_font_runs")
        if reported_noncompliant is not None:
            reported_bad = ensure_int(
                reported_noncompliant, "noncompliant_font_runs", minimum=0
            )
            if reported_bad > 0:
                font_family_violations = max(font_family_violations, reported_bad)
        if (
            source.get("fonts_compliant") is False
            and font_family_violations == 0
            and missing_ea == 0
        ):
            font_family_violations = font_runs
    noncompliant_font_runs = max(missing_ea, font_family_violations)
    if len(font_names) == 1:
        font_family_value = font_names[0]
    elif font_names:
        font_family_value = ", ".join(font_names)
    else:
        font_family_value = ""
    missing_size_raw = source.get(
        "font_runs_missing_size", source.get("runs_missing_size")
    )
    if missing_size_raw is None:
        font_runs_missing_size = (
            font_runs if font_runs > 0 and min_font is None else 0
        )
    else:
        font_runs_missing_size = ensure_int(
            missing_size_raw, "font_runs_missing_size", minimum=0
        )
    below_raw = source.get("below_min_font_runs")
    if below_raw is None:
        below_min_font_runs = (
            1
            if min_font is not None
            and float(min_font) < resolved_policy.effective_min_font_pt()
            else 0
        )
    else:
        below_min_font_runs = ensure_int(
            below_raw, "below_min_font_runs", minimum=0
        )
    mapped_metrics: dict[str, Any] = {
        "slide_count": slide_count,
        "native_object_count": native_objects,
        "image_object_count": picture_count,
        "total_object_count": total_objects,
        "native_object_ratio": round(native_ratio, 6),
        "picture_area_ratio": _adapter_optional_float(source, "picture_area_ratio"),
        "text_shape_count": _adapter_optional_int(source, "text_shape_count"),
        "table_count": _adapter_optional_int(source, "table_count"),
        "editable_text_chars": editable_chars,
        "editable_text_ratio": 1.0 if editable_chars > 0 else 0.0,
        "non_editable_text_pages": [],
        "notes_page_count": notes_page_count,
        "notes_chars": _adapter_optional_int(source, "notes_chars"),
        "missing_notes_pages": missing_notes_pages,
        "font_family": font_family_value,
        "fonts": font_names,
        "font_runs": font_runs,
        "fonts_missing_ea_cs": missing_ea,
        "font_family_violations": font_family_violations,
        "noncompliant_font_runs": noncompliant_font_runs,
        "font_runs_missing_size": font_runs_missing_size,
        "min_font_pt": min_font,
        "below_min_font_runs": below_min_font_runs,
        "svg_media_count": _adapter_optional_int(source, "svg_media_count"),
        "svg_only_blip_count": _adapter_optional_int(source, "svg_only_blip_count"),
        "svg_only_blip_pages": [],
        "external_relationships": external,
        "external_relationship_targets": [],
        "theme_style_refs": _adapter_optional_int(source, "theme_style_refs"),
    }
    checks, issues = _evaluate_checks(resolved_policy, mapped_metrics)
    return EditabilityReport(
        slide_count=slide_count,
        native_object_count=native_objects,
        image_object_count=picture_count,
        total_object_count=total_objects,
        native_object_ratio=round(native_ratio, 6),
        picture_area_ratio=float(mapped_metrics["picture_area_ratio"]),
        text_shape_count=int(mapped_metrics["text_shape_count"]),
        table_count=int(mapped_metrics["table_count"]),
        editable_text_chars=editable_chars,
        editable_text_ratio=float(mapped_metrics["editable_text_ratio"]),
        non_editable_text_pages=[],
        notes_page_count=notes_page_count,
        notes_chars=int(mapped_metrics["notes_chars"]),
        missing_notes_pages=missing_notes_pages,
        font_family=font_family_value,
        fonts=list(font_names),
        font_runs=font_runs,
        fonts_missing_ea_cs=missing_ea,
        font_family_violations=font_family_violations,
        noncompliant_font_runs=noncompliant_font_runs,
        font_runs_missing_size=font_runs_missing_size,
        min_font_pt=min_font,
        below_min_font_runs=below_min_font_runs,
        svg_media_count=int(mapped_metrics["svg_media_count"]),
        svg_only_blip_count=int(mapped_metrics["svg_only_blip_count"]),
        svg_only_blip_pages=[],
        external_relationships=external,
        external_relationship_targets=[],
        theme_style_refs=int(mapped_metrics["theme_style_refs"]),
        policy=resolved_policy.to_dict(),
        checks=checks,
        issues=issues,
    )


def _source_attr(source: Any, key: str, default: Any = None) -> Any:
    if isinstance(source, Mapping):
        return source.get(key, default)
    return getattr(source, key, default)


def design_source_allowed_font_families(source: Any) -> list[str]:
    """Extract the allowed font whitelist from an AESTH-004 design source/stylepack.

    Accepts ``DesignSource``, ``StylePack``, ``TemplateTokens`` or their dict
    forms without importing those modules (avoids coupling/circular imports).
    """
    tokens = _source_attr(source, "tokens", source)
    fonts = _source_attr(tokens, "fonts", None)
    if fonts is None:
        return []
    names: list[str] = []
    if isinstance(fonts, Mapping):
        allowed = fonts.get("allowed")
        if isinstance(allowed, Sequence) and not isinstance(
            allowed, (str, bytes, bytearray)
        ):
            names.extend(
                item.strip()
                for item in allowed
                if isinstance(item, str) and item.strip()
            )
        if not names:
            for key in ("body", "display", "mono"):
                value = fonts.get(key)
                if isinstance(value, str) and value.strip():
                    names.append(value.strip())
    elif isinstance(fonts, Sequence) and not isinstance(
        fonts, (str, bytes, bytearray)
    ):
        names.extend(
            item.strip()
            for item in fonts
            if isinstance(item, str) and item.strip()
        )
    else:
        allowed_obj = _source_attr(fonts, "allowed", None)
        if isinstance(allowed_obj, Sequence) and not isinstance(
            allowed_obj, (str, bytes, bytearray)
        ):
            names.extend(
                item.strip()
                for item in allowed_obj
                if isinstance(item, str) and item.strip()
            )
        if not names:
            for key in ("body", "display", "mono"):
                value = _source_attr(fonts, key, None)
                if isinstance(value, str) and value.strip():
                    names.append(value.strip())
    deduped: list[str] = []
    seen: set[str] = set()
    for name in names:
        normalized = normalize_font_name(name)
        if normalized in seen:
            continue
        seen.add(normalized)
        deduped.append(name)
    return deduped


def design_source_to_gate_policy(
    source: Any,
    *,
    base_policy: GatePolicy | None = None,
    **overrides: Any,
) -> GatePolicy:
    """Build a GatePolicy whose allowed font whitelist comes from design tokens.

    This is the opt-in hook for AESTH-004 template/stylepack sources; CLI
    behavior is unchanged unless callers pass the resulting policy explicitly.
    """
    base = base_policy if isinstance(base_policy, GatePolicy) else GatePolicy()
    values = base.to_dict()
    families = design_source_allowed_font_families(source)
    if families and "allowed_font_families" not in overrides:
        values["allowed_font_families"] = families
    values.update(overrides)
    return GatePolicy.from_dict(values)


__all__ = [
    "DEFAULT_MIN_FONT_PT",
    "DEFAULT_MIN_NATIVE_OBJECT_RATIO",
    "DEFAULT_READING_MIN_FONT_PT",
    "EDITABILITY_SCHEMA_VERSION",
    "NATIVE_MODE_MIN_NATIVE_OBJECT_RATIO",
    "EditabilityReport",
    "GatePolicy",
    "design_source_allowed_font_families",
    "design_source_to_gate_policy",
    "editability_from_adapter_report",
    "evaluate_editability",
]
