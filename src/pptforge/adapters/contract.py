"""Adapter contract aligned with the OSS-003 spike draft.

The types mirror ``adapter_contract_draft.py`` (DesignInputKind, Adapter,
AdapterInput/Output, EditableMap, AdapterReport, AssetRecord, LicenseInfo,
DependencySpec, GatePolicy) as JSON-serializable dataclasses so the
orchestration tier can wire engines without importing unmerged design modules.
"""

from __future__ import annotations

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

    def to_dict(self) -> dict[str, Any]:
        return jsonable(self)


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
    font_runs: int = 0
    fonts_missing_ea_cs: int = 0
    fonts_compliant: bool = True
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
