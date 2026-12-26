"""Adapter contract aligned with the OSS-003 spike draft.

The types mirror ``adapter_contract_draft.py`` (DesignInputKind, Adapter,
AdapterInput/Output, EditableMap, AdapterReport, AssetRecord, LicenseInfo,
DependencySpec, GatePolicy) as JSON-serializable dataclasses so the
orchestration tier can wire engines without importing unmerged design modules.
"""

from __future__ import annotations

import math
from collections.abc import Sequence
from dataclasses import dataclass, field
from enum import StrEnum
from pathlib import Path
from typing import Any, Literal, Protocol, runtime_checkable

from pptforge.adapters._serde import jsonable


class DesignInputKind(StrEnum):
    CONTENT_IR = "content_ir"
    HTML_BLUEPRINT = "html_blueprint"
    SVG_BLUEPRINT = "svg_blueprint"
    PPTX_TEMPLATE = "pptx_template"
    PAGE_COMPONENTS = "page_components"
    RASTER_PAGE = "raster_page"
    NATIVE_BLUEPRINT = "native_blueprint"


class NativeEditability(StrEnum):
    NATIVE = "native"
    HYBRID = "hybrid"
    VISUAL_ONLY = "visual_only"
    UNKNOWN = "unknown"


@dataclass(frozen=True)
class LicenseInfo:
    spdx: str
    license_file: str | None = None
    notice_file: str | None = None
    source_url: str | None = None
    pinned_commit: str | None = None
    provenance_notes: str = ""
    redistribution_ok: bool = True

    def to_dict(self) -> dict[str, Any]:
        return jsonable(self)


@dataclass(frozen=True)
class DependencySpec:
    name: str
    version: str
    kind: Literal["python", "node", "system", "browser"] = "python"
    required: bool = True
    isolation: Literal["in_process", "venv", "subprocess", "container"] = "in_process"
    license: str = ""
    note: str = ""

    def to_dict(self) -> dict[str, Any]:
        return jsonable(self)


@dataclass
class AdapterCapabilities:
    name: str
    version: str
    accepts: tuple[DesignInputKind, ...]
    outputs: tuple[str, ...] = ("pptx", "editable_map", "assets", "report")
    native_editability: NativeEditability = NativeEditability.HYBRID
    offline: bool = True
    requires_network_by_default: bool = False
    requires_node: bool = False
    requires_browser: bool = False
    requires_soffice: bool = False
    requires_docker: bool = False
    supports_pptx_template: bool = False
    supports_html_blueprint: bool = False
    supports_svg_blueprint: bool = False
    supported_elements: tuple[str, ...] = ()
    unsupported_elements: tuple[str, ...] = ()

    def to_dict(self) -> dict[str, Any]:
        return jsonable(self)


@dataclass
class AdapterInput:
    kind: DesignInputKind
    work_dir: Path
    content_ir: dict[str, Any] | None = None
    html: str | None = None
    svg: str | None = None
    template_pptx: Path | None = None
    components: Sequence[Path] = field(default_factory=list)
    raster_page: Path | None = None
    options: dict[str, Any] = field(default_factory=dict)
    # Privacy/egress permissions are set by the runner; a zero-network adapter
    # never makes network calls regardless of these flags.
    allow_network: bool = False
    allow_external_llm: bool = False
    allow_external_image_api: bool = False
    # Extensions beyond the OSS-003 draft for local native blueprints.
    blueprint: Any = None
    output_dir: Path | None = None

    def __post_init__(self) -> None:
        if not isinstance(self.kind, DesignInputKind):
            self.kind = DesignInputKind(self.kind)
        self.work_dir = Path(self.work_dir)
        if self.template_pptx is not None:
            self.template_pptx = Path(self.template_pptx)
        if self.raster_page is not None:
            self.raster_page = Path(self.raster_page)
        if self.output_dir is not None:
            self.output_dir = Path(self.output_dir)
        self.components = [Path(item) for item in self.components]

    def to_dict(self) -> dict[str, Any]:
        return jsonable(self)


@dataclass
class EditableElement:
    source_ref: str
    kind: Literal[
        "text", "shape", "line", "group", "table", "chart", "image", "svg_picture", "unknown"
    ]
    shape_name: str
    shape_type: str
    native_editable: bool
    bbox_in: tuple[float, float, float, float] | None = None
    text_chars: int = 0
    note: str = ""

    def to_dict(self) -> dict[str, Any]:
        return jsonable(self)


@dataclass
class EditableMap:
    slide_index: int
    elements: list[EditableElement] = field(default_factory=list)

    @property
    def native_ratio(self) -> float:
        total = len(self.elements)
        if not total:
            return 0.0
        return sum(1 for element in self.elements if element.native_editable) / total

    def to_dict(self) -> dict[str, Any]:
        return jsonable(self)


@dataclass
class AssetRecord:
    path: str
    sha256: str
    origin: Literal["local", "user", "generated", "bundled_template", "unknown"] = "local"
    license: str = "UNKNOWN"
    note: str = ""

    def to_dict(self) -> dict[str, Any]:
        return jsonable(self)


@dataclass
class GatePolicy:
    min_native_object_ratio: float = 0.80
    require_all_text_editable: bool = True
    require_notes: bool = True
    require_font_family: str = "Microsoft YaHei"
    require_ea_font: bool = True
    min_font_pt: float = 13.0
    forbid_svg_only_blip: bool = True
    forbid_external_relationships: bool = True
    max_picture_area_ratio: float | None = 0.60
    run_pptforge_static_gate: bool = True
    run_pptforge_ooxml_gate: bool = True
    run_pptforge_visual_gate: bool = True
    allowed_font_families: list[str] = field(default_factory=list)
    font_size_mode: str = "projection"
    reading_min_font_pt: float = 9.0

    def __post_init__(self) -> None:
        if isinstance(self.allowed_font_families, tuple):
            object.__setattr__(
                self, "allowed_font_families", list(self.allowed_font_families)
            )
        if not isinstance(self.allowed_font_families, list) or any(
            not isinstance(item, str) or not item.strip()
            for item in self.allowed_font_families
        ):
            raise ValueError("GatePolicy.allowed_font_families 必须是非空字符串数组")
        if self.font_size_mode not in ("projection", "reading"):
            raise ValueError("GatePolicy.font_size_mode 必须是 projection 或 reading")
        if (
            isinstance(self.reading_min_font_pt, bool)
            or not isinstance(self.reading_min_font_pt, (int, float))
            or not math.isfinite(float(self.reading_min_font_pt))
            or float(self.reading_min_font_pt) <= 0
        ):
            raise ValueError("GatePolicy.reading_min_font_pt 必须是正的有限数")

    def effective_min_font_pt(self) -> float:
        """Effective minimum size threshold: projection uses min_font_pt."""
        if self.font_size_mode == "reading":
            return float(self.reading_min_font_pt)
        return float(self.min_font_pt)

    def allowed_families(self) -> list[str]:
        """Whitelist; empty list falls back to legacy require_font_family."""
        if self.allowed_font_families:
            return list(self.allowed_font_families)
        return [self.require_font_family]

    def to_dict(self) -> dict[str, Any]:
        return jsonable(self)

    @classmethod
    def from_dict(cls, data: Any) -> GatePolicy:
        if not isinstance(data, dict) or not all(isinstance(key, str) for key in data):
            raise ValueError("GatePolicy 必须是 JSON 对象")
        allowed = {
            "min_native_object_ratio",
            "require_all_text_editable",
            "require_notes",
            "require_font_family",
            "require_ea_font",
            "min_font_pt",
            "forbid_svg_only_blip",
            "forbid_external_relationships",
            "max_picture_area_ratio",
            "run_pptforge_static_gate",
            "run_pptforge_ooxml_gate",
            "run_pptforge_visual_gate",
            "allowed_font_families",
            "font_size_mode",
            "reading_min_font_pt",
        }
        unknown = sorted(set(data) - allowed)
        if unknown:
            raise ValueError(f"GatePolicy 存在未知字段：{', '.join(unknown)}")
        float_fields = ("min_native_object_ratio", "min_font_pt", "reading_min_font_pt")
        bool_fields = (
            "require_all_text_editable",
            "require_notes",
            "require_ea_font",
            "forbid_svg_only_blip",
            "forbid_external_relationships",
            "run_pptforge_static_gate",
            "run_pptforge_ooxml_gate",
            "run_pptforge_visual_gate",
        )
        kwargs: dict[str, Any] = {}
        for name in float_fields:
            if name not in data:
                continue
            value = data[name]
            if isinstance(value, bool) or not isinstance(value, (int, float)):
                raise ValueError(f"GatePolicy.{name} 必须是数值")
            number = float(value)
            if not math.isfinite(number):
                raise ValueError(f"GatePolicy.{name} 必须为有限数")
            if number < 0:
                raise ValueError(f"GatePolicy.{name} 不能为负数")
            kwargs[name] = number
        for name in bool_fields:
            if name not in data:
                continue
            if not isinstance(data[name], bool):
                raise ValueError(f"GatePolicy.{name} 必须是布尔值")
            kwargs[name] = data[name]
        if "require_font_family" in data:
            family = data["require_font_family"]
            if not isinstance(family, str) or not family.strip():
                raise ValueError("GatePolicy.require_font_family 必须是非空字符串")
            kwargs["require_font_family"] = family
        if "allowed_font_families" in data:
            raw_families = data["allowed_font_families"]
            if not isinstance(raw_families, list) or any(
                not isinstance(item, str) or not item.strip() for item in raw_families
            ):
                raise ValueError(
                    "GatePolicy.allowed_font_families 必须是非空字符串数组"
                )
            kwargs["allowed_font_families"] = list(raw_families)
        if "font_size_mode" in data:
            mode = data["font_size_mode"]
            if mode not in ("projection", "reading"):
                raise ValueError(
                    "GatePolicy.font_size_mode 必须是 projection 或 reading"
                )
            kwargs["font_size_mode"] = mode
        if "reading_min_font_pt" in data:
            raw_reading = data["reading_min_font_pt"]
            if (
                isinstance(raw_reading, bool)
                or not isinstance(raw_reading, (int, float))
                or not math.isfinite(float(raw_reading))
                or float(raw_reading) <= 0
            ):
                raise ValueError("GatePolicy.reading_min_font_pt 必须大于 0")
            kwargs["reading_min_font_pt"] = float(raw_reading)
        if "max_picture_area_ratio" in data:
            raw = data["max_picture_area_ratio"]
            if raw is None:
                kwargs["max_picture_area_ratio"] = None
            else:
                if isinstance(raw, bool) or not isinstance(raw, (int, float)):
                    raise ValueError("GatePolicy.max_picture_area_ratio 必须是数值或 null")
                number = float(raw)
                if not math.isfinite(number) or number < 0:
                    raise ValueError("GatePolicy.max_picture_area_ratio 必须是非负有限数")
                kwargs["max_picture_area_ratio"] = number
        return cls(**kwargs)


@dataclass
class AdapterReport:
    adapter: str
    adapter_version: str
    engine_license: str
    elapsed_s: float = 0.0
    native_object_ratio: float = 0.0
    editable_text_chars: int = 0
    picture_count: int = 0
    media_count: int = 0
    gate_results: dict[str, Any] = field(default_factory=dict)
    fallback_used: str | None = None
    warnings: list[str] = field(default_factory=list)
    error: str | None = None
    engine: str = ""
    engine_version: str = ""
    engine_source_commit: str = ""
    slide_count: int = 0
    native_object_count: int = 0
    total_object_count: int = 0
    editable_text_ratio: float = 0.0
    text_shape_count: int = 0
    table_count: int = 0
    picture_area_ratio: float = 0.0
    notes_page_count: int = 0
    notes_chars: int = 0
    theme_style_refs: int = 0
    external_relationships: int = 0
    font_family: str = ""
    font_families: list[str] = field(default_factory=list)
    font_runs: int = 0
    fonts_missing_ea_cs: int = 0
    fonts_compliant: bool = True
    min_font_pt: float | None = None
    media_sha256s: list[str] = field(default_factory=list)
    skipped: list[dict[str, Any]] = field(default_factory=list)
    output_path: str = ""
    output_sha256: str = ""
    editable_map_path: str = ""
    report_path: str = ""

    def to_dict(self) -> dict[str, Any]:
        return jsonable(self)

@dataclass
class AdapterOutput:
    pptx_path: Path | None
    editable_map_path: Path | None = None
    editable_map: list[EditableMap] = field(default_factory=list)
    assets: list[AssetRecord] = field(default_factory=list)
    report: AdapterReport | None = None
    success: bool = False
    report_path: Path | None = None

    def to_dict(self) -> dict[str, Any]:
        return jsonable(self)


@runtime_checkable
class Adapter(Protocol):
    capabilities: AdapterCapabilities
    licenses: Sequence[LicenseInfo]
    dependencies: Sequence[DependencySpec]

    def preflight(self) -> dict[str, Any]:
        """Check runtime prerequisites without mutating user content or installing deps."""
        ...

    def convert(self, request: AdapterInput) -> AdapterOutput:
        """Convert a request into native artifacts; errors are explicit exceptions."""
        ...

    def cleanup(self, request: AdapterInput, output: AdapterOutput) -> None:
        """Clean adapter-owned scratch state; delivered artifacts are left intact."""
        ...


DEFAULT_POLICY = GatePolicy()
