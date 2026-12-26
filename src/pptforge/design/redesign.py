"""AESTH-007b：一条命令端到端重设计交付流水线（离线主路径）。

旧 PPT / 文档 → STYLE-002 ``DeckOutline`` → 3 风格 HTML + 离线 DOM snapshot
→ AESTH-005a/b 原生可编辑 PPTX → 设计评审 / 可编辑语义门 → 原子交付包。

默认主路径完全离线、无需浏览器：
``outline_from_pptx/outline_from_document`` → ``render_html_deck`` +
``outline_to_snapshot`` → ``convert_html_to_native``（snapshot 输入）。

边界：
- 源文件只读；不联网、不调用 LLM、无时间戳/随机量；
- 不新增依赖、不改 adapters/editability/critics 核心逻辑；
- 交付包写入使用 staging + 备份/回滚，任意硬门失败不产生/不覆盖交付；
- 报告与附录统一脱敏，不写内部绝对路径与源正文。
"""

from __future__ import annotations

import hashlib
import json
import math
import os
import re
import shutil
import tempfile
import zipfile
from collections.abc import Mapping, Sequence
from dataclasses import dataclass, replace
from pathlib import Path
from typing import Any

from pptforge import __version__
from pptforge.design.content_outline import (
    CONTENT_OUTLINE_ENGINE_VERSION,
    ContentOutlineResult,
    UnsupportedElement,
    outline_from_document,
    outline_from_pptx,
)
from pptforge.design.editability import (
    GatePolicy,
    design_source_allowed_font_families,
    design_source_to_gate_policy,
    evaluate_editability,
)
from pptforge.design.errors import (
    DesignInputError,
    DesignValidationError,
    ProfileNotFoundError,
)
from pptforge.design.html_native import (
    HtmlNativeResult,
    HtmlToNativeError,
    convert_html_to_native,
)
from pptforge.design.html_template import (
    HTML_DECK_HEIGHT_PX,
    HTML_DECK_WIDTH_PX,
    HTML_TEMPLATE_ENGINE_VERSION,
    BrandInjection,
    DeckOutline,
    SlideSpec,
    outline_to_snapshot,
    render_html_deck,
    resolve_brand_injection,
)
from pptforge.design.models import DeckDesignReview, DesignProfile
from pptforge.design.profiles import load_profile
from pptforge.design.render import CONTACT_SHEET_NAME, RenderResult, render_deck, validate_dpi
from pptforge.design.report import attach_review_appendix
from pptforge.design.review import review_deck, write_review_json
from pptforge.design.stylepacks import DEFAULT_STYLE_ID, StylePack, get_stylepack
from pptforge.design.template import (
    DesignOrigin,
    DesignSource,
    design_source_to_review_profile,
    resolve_design_source,
)
from pptforge.design.validation import redact_report_text, sanitize_json_value
from pptforge.engine.preview import PreviewUnavailableError
from pptforge.gates.visual import VisualReport, run_visual_gates
from pptforge.theme import FONT_FAMILY

REDESIGN_SCHEMA_VERSION = 1
REDESIGN_ENGINE_VERSION = "1.0.0"
REDESIGN_CONVERSION_REPORT_SCHEMA_VERSION = 1
DEFAULT_RENDER_STYLE = DEFAULT_STYLE_ID
DEFAULT_CANVAS = "wide"
CANVAS_CHOICES: tuple[str, ...] = ("standard", "wide")
CANVAS_SIZES_IN: dict[str, tuple[float, float]] = {
    "standard": (13.333, 7.5),
    "wide": (20.0, 11.25),
}
SUPPORTED_SOURCE_SUFFIXES: tuple[str, ...] = (
    ".pptx",
    ".md",
    ".txt",
    ".docx",
    ".pdf",
)
DOCUMENT_SUFFIXES: tuple[str, ...] = (".md", ".txt", ".docx", ".pdf")

FIXED_PACKAGE_FILES: tuple[str, ...] = (
    "deck.pptx",
    "deck.html",
    "outline.json",
    "design-review.json",
    "editable-map.json",
    "conversion-report.json",
    "report.json",
)
OPTIONAL_CONTACT_SHEET = "contact-sheet.png"
MANAGED_PACKAGE_FILES: tuple[str, ...] = (*FIXED_PACKAGE_FILES, OPTIONAL_CONTACT_SHEET)
PREVIEW_DIR_NAME = "preview"
_PREVIEW_FILE_RE = re.compile(r"^slide-\d+\.png$")
_MAX_WARNING_TEXT = 300
_MAX_LIMITATION_TEXT = 360
_OVERLAP_RETRY_LIMITS: tuple[int, ...] = (24, 18, 12, 8)
_ZIP_FIXED_DATETIME = (1980, 1, 1, 0, 0, 0)


class RedesignError(ValueError):
    """重设计流水线显式失败（输入/参数/质量门/输出）。"""

    def __init__(
        self,
        message: str,
        *,
        code: str = "redesign_error",
        issues: Sequence[str] | None = None,
    ) -> None:
        self.code = code
        self.message = message
        self.issues = [str(item) for item in (issues or [])]
        super().__init__(f"{code}: {message}")


@dataclass(frozen=True)
class RedesignResult:
    """一次成功重设计的交付结果（路径仅供调用方内部使用）。"""

    out_dir: Path
    deck_pptx: Path
    deck_html: Path
    outline_json: Path
    design_review_json: Path
    editable_map_json: Path
    conversion_report_json: Path
    report_json: Path
    preview_dir: Path | None
    contact_sheet: Path | None
    report: dict[str, Any]
    warnings: tuple[str, ...] = ()

    def summary(self) -> dict[str, Any]:
        """控制台/--json 摘要（不含源正文与内部 staging 路径）。"""
        design = self.report.get("design", {})
        outline_info = self.report.get("outline", {})
        quality = self.report.get("quality", {})
        review = self.report.get("review", {})
        preview = self.report.get("preview", {})
        artifacts = self.report.get("artifacts", {})
        return {
            "schema_version": REDESIGN_SCHEMA_VERSION,
            "command": "redesign",
            "ok": self.report.get("status") == "passed",
            "status": self.report.get("status", "passed"),
            "out_dir": str(self.out_dir),
            "source_format": self.report.get("source", {}).get("format"),
            "origin": design.get("origin"),
            "style_id": design.get("render_style"),
            "profile_id": design.get("profile_id"),
            "canvas": design.get("canvas"),
            "slides": outline_info.get("slides"),
            "quality_ok": bool(quality.get("ok", False)),
            "review_verdict": review.get("verdict"),
            "warnings": len(self.warnings),
            "limitations": list(self.report.get("limitations", [])),
            "preview_rendered": bool(preview.get("rendered", False)),
            "artifacts": sorted(artifacts.keys()) if isinstance(artifacts, Mapping) else [],
        }


def _json_text(payload: Any) -> str:
    cleaned = sanitize_json_value(payload, "redesign_report")
    return json.dumps(cleaned, ensure_ascii=False, sort_keys=True, indent=2) + "\n"


def _sha256_file(path: Path) -> str:
    digest = hashlib.sha256()
    with path.open("rb") as handle:
        for chunk in iter(lambda: handle.read(1024 * 1024), b""):
            digest.update(chunk)
    return digest.hexdigest()


def _sha256_text(text: str) -> str:
    return hashlib.sha256(text.encode("utf-8")).hexdigest()


def _strip_control_chars(text: str) -> str:
    return "".join(" " if ord(ch) < 32 or ord(ch) == 127 else ch for ch in text)


def _safe_warning(value: object) -> str:
    text = redact_report_text(_strip_control_chars(str(value)))
    text = redact_report_text(text)
    text = re.sub(r"\s+", " ", _strip_control_chars(text)).strip()
    if len(text) > _MAX_WARNING_TEXT:
        text = text[: _MAX_WARNING_TEXT - 1] + "…"
    return text


def _safe_limitation(value: object) -> str:
    text = redact_report_text(_strip_control_chars(str(value)))
    text = redact_report_text(text)
    text = re.sub(r"\s+", " ", _strip_control_chars(text)).strip()
    if len(text) > _MAX_LIMITATION_TEXT:
        text = text[: _MAX_LIMITATION_TEXT - 1] + "…"
    return text


def _dedupe(items: Sequence[str]) -> list[str]:
    out: list[str] = []
    seen: set[str] = set()
    for item in items:
        if item and item not in seen:
            seen.add(item)
            out.append(item)
    return out


def _validate_source_path(source: str | Path) -> tuple[Path, str]:
    try:
        path = Path(source)
    except (TypeError, ValueError) as exc:
        raise RedesignError("源文件路径非法", code="redesign_source_invalid") from exc
    if not str(path).strip():
        raise RedesignError("源文件路径不能为空", code="redesign_source_invalid")
    try:
        exists = path.exists()
    except OSError as exc:
        raise RedesignError("源文件无法访问", code="redesign_source_unreadable") from exc
    if not exists:
        raise RedesignError("源文件不存在", code="redesign_source_missing")
    if not path.is_file():
        raise RedesignError("源文件必须是普通文件", code="redesign_source_not_file")
    try:
        size = path.stat().st_size
    except OSError as exc:
        raise RedesignError("源文件无法读取", code="redesign_source_unreadable") from exc
    if size <= 0:
        raise RedesignError("源文件为空", code="redesign_source_empty")
    suffix = path.suffix.lower()
    if suffix not in SUPPORTED_SOURCE_SUFFIXES:
        raise RedesignError(
            "不支持的源格式：" + (suffix or "（无扩展名）")
            + "；支持 .pptx / .md / .txt / .docx / .pdf",
            code="redesign_source_unsupported_type",
        )
    return path, suffix.lstrip(".")


def _extract_content(source: Path, source_format: str) -> ContentOutlineResult:
    try:
        if source_format == "pptx":
            return outline_from_pptx(source)
        return outline_from_document(source)
    except FileNotFoundError as exc:
        message = redact_report_text(str(exc)) or "源文件不存在"
        raise RedesignError(message, code="redesign_source_invalid") from exc
    except (ValueError, OSError, DesignValidationError) as exc:
        message = redact_report_text(str(exc)) or "源文件无法解析"
        raise RedesignError(message, code="redesign_source_invalid") from exc


def _resolve_out_paths(
    source_path: Path,
    out_dir: str | Path,
    report_path: str | Path | None,
    *,
    template_path: str | Path | None = None,
) -> tuple[Path, Path | None]:
    if out_dir is None:
        raise RedesignError("输出目录不能为空", code="redesign_output_invalid")
    if isinstance(out_dir, (str, bytes, bytearray)):
        raw_out = (
            out_dir.decode("utf-8", "replace")
            if isinstance(out_dir, (bytes, bytearray))
            else out_dir
        )
        if not raw_out.strip():
            raise RedesignError("输出目录不能为空", code="redesign_output_invalid")
    try:
        out_path = Path(out_dir)
    except (TypeError, ValueError) as exc:
        raise RedesignError("输出目录路径非法", code="redesign_output_invalid") from exc
    if not str(out_path).strip():
        raise RedesignError("输出目录不能为空", code="redesign_output_invalid")
    try:
        if out_path.is_symlink():
            raise RedesignError("输出目录不能是符号链接", code="redesign_output_invalid")
        if out_path.exists() and not out_path.is_dir():
            raise RedesignError("输出路径不是目录", code="redesign_output_invalid")
    except OSError as exc:
        raise RedesignError("无法检查输出目录", code="redesign_output_invalid") from exc
    try:
        source_resolved = source_path.resolve()
        out_resolved = out_path.resolve()
    except OSError as exc:
        raise RedesignError("无法解析输出路径", code="redesign_output_invalid") from exc
    if source_resolved == out_resolved or source_resolved.is_relative_to(out_resolved):
        raise RedesignError(
            "输出目录不能包含源文件（源文件只读）",
            code="redesign_output_contains_source",
        )
    template_resolved: Path | None = None
    if template_path is not None:
        try:
            template = Path(template_path)
        except (TypeError, ValueError) as exc:
            raise RedesignError("模板路径非法", code="redesign_output_invalid") from exc
        if not str(template).strip():
            raise RedesignError("模板路径不能为空", code="redesign_output_invalid")
        try:
            template_resolved = template.resolve()
        except OSError as exc:
            raise RedesignError("无法解析模板路径", code="redesign_output_invalid") from exc
        if template_resolved == out_resolved or template_resolved.is_relative_to(out_resolved):
            raise RedesignError(
                "输出目录不能包含模板文件（模板只读）",
                code="redesign_output_contains_template",
            )
    target: Path | None = None
    if report_path is not None:
        try:
            target = Path(report_path)
        except (TypeError, ValueError) as exc:
            raise RedesignError("--report 路径非法", code="redesign_output_invalid") from exc
        if not str(target).strip():
            raise RedesignError("--report 路径不能为空", code="redesign_output_invalid")
        if target.is_symlink():
            raise RedesignError("--report 不能是符号链接", code="redesign_output_invalid")
        if target.exists() and target.is_dir():
            raise RedesignError(
                "--report 必须是文件路径，不能是目录", code="redesign_output_invalid"
            )
        try:
            target_resolved = target.resolve()
        except OSError as exc:
            raise RedesignError("无法解析 --report 路径", code="redesign_output_invalid") from exc
        if target_resolved == source_resolved:
            raise RedesignError("--report 不能与源文件同路径", code="redesign_output_invalid")
        if template_resolved is not None and target_resolved == template_resolved:
            raise RedesignError(
                "--report 不能与模板同路径（模板只读）", code="redesign_output_invalid"
            )
        if target_resolved == out_resolved or target_resolved.is_relative_to(out_resolved):
            raise RedesignError(
                "--report 不能位于交付目录内（避免重复/覆盖事务冲突）",
                code="redesign_output_invalid",
            )
    return out_path, target


def _preflight_existing_package(out_path: Path) -> None:
    if not out_path.exists():
        return
    for name in MANAGED_PACKAGE_FILES:
        target = out_path / name
        if target.is_symlink():
            raise RedesignError(
                f"输出目标 {name} 是符号链接，拒绝覆盖",
                code="redesign_output_invalid",
            )
        if target.exists() and not target.is_file():
            raise RedesignError(
                f"输出目标 {name} 被非普通文件占用，拒绝覆盖",
                code="redesign_output_invalid",
            )
    preview = out_path / PREVIEW_DIR_NAME
    if preview.is_symlink():
        raise RedesignError(
            "输出目标 preview 是符号链接，拒绝覆盖", code="redesign_output_invalid"
        )
    if preview.exists():
        if not preview.is_dir():
            raise RedesignError(
                "输出目标 preview 被文件占用，拒绝覆盖", code="redesign_output_invalid"
            )
        for child in sorted(preview.iterdir()):
            if child.is_symlink() or not child.is_file():
                raise RedesignError(
                    "输出目录 preview 含非普通文件，拒绝覆盖", code="redesign_output_invalid"
                )
            if child.name != CONTACT_SHEET_NAME and not _PREVIEW_FILE_RE.match(child.name):
                raise RedesignError(
                    "输出目录 preview 含未受管文件，拒绝覆盖", code="redesign_output_invalid"
                )


def _validate_canvas(canvas: str | None) -> str:
    value = DEFAULT_CANVAS if canvas is None else canvas
    if not isinstance(value, str) or value not in CANVAS_CHOICES:
        raise RedesignError(
            f"不支持的画布 {value!r}；可选 {' / '.join(CANVAS_CHOICES)}",
            code="redesign_invalid_canvas",
        )
    return value


def _canvas_mode_for_dims(width_in: float, height_in: float) -> str:
    for mode, (width, height) in CANVAS_SIZES_IN.items():
        if abs(width - width_in) <= 1e-3 and abs(height - height_in) <= 1e-3:
            return mode
    return "custom"


def _resolve_effective_canvas(
    requested: str | None,
    brand_plan: BrandInjection,
) -> tuple[str, float, float, str, str | None]:
    if requested is not None:
        mode = _validate_canvas(requested)
        width, height = CANVAS_SIZES_IN[mode]
        override_note: str | None = None
        if (
            brand_plan.applied
            and brand_plan.canvas_applied
            and brand_plan.canvas_width_in is not None
            and brand_plan.canvas_height_in is not None
        ):
            same = (
                abs(brand_plan.canvas_width_in - width) <= 1e-3
                and abs(brand_plan.canvas_height_in - height) <= 1e-3
            )
            if not same:
                override_note = (
                    "已按显式 --canvas 指定画布输出，未采用模板/源稿品牌画布尺寸"
                    "（详见 design.brand_injection.canvas）。"
                )
        return mode, width, height, mode, override_note
    if (
        brand_plan.applied
        and brand_plan.canvas_applied
        and brand_plan.canvas_width_in is not None
        and brand_plan.canvas_height_in is not None
    ):
        width = float(brand_plan.canvas_width_in)
        height = float(brand_plan.canvas_height_in)
        mode = _canvas_mode_for_dims(width, height)
        converter = mode if mode in CANVAS_SIZES_IN else f"{width:g}x{height:g}"
        return mode, width, height, converter, None
    width, height = CANVAS_SIZES_IN[DEFAULT_CANVAS]
    return DEFAULT_CANVAS, width, height, DEFAULT_CANVAS, None


def _resolve_design(
    *,
    source_path: Path,
    source_format: str,
    style_id: str | None,
    template_path: str | Path | None,
    profile_id: str | None,
) -> tuple[DesignSource, str, StylePack, DesignProfile]:
    design_source = resolve_design_source(
        template_path=template_path,
        source_deck_path=source_path if source_format == "pptx" else None,
        style_id=style_id,
        default_style=DEFAULT_RENDER_STYLE,
    )
    if design_source.style_id is not None:
        render_style_id = design_source.style_id
    elif style_id is not None:
        render_style_id = style_id
    else:
        render_style_id = DEFAULT_RENDER_STYLE
    stylepack = get_stylepack(render_style_id)
    if profile_id is not None:
        try:
            review_profile = load_profile(profile_id)
        except ProfileNotFoundError as exc:
            raise RedesignError(
                f"未知评审 profile：{redact_report_text(profile_id)}",
                code="redesign_invalid_profile",
            ) from exc
    else:
        review_profile = design_source_to_review_profile(design_source)
    return design_source, render_style_id, stylepack, review_profile


def _build_policies(
    design_source: DesignSource,
    review_profile: DesignProfile,
) -> tuple[Any, GatePolicy]:
    from pptforge.adapters.contract import GatePolicy as AdapterGatePolicy

    typography = review_profile.typography_constraints
    effective_min = max(13.0, float(typography.effective_min_font_pt()))
    families = design_source_allowed_font_families(design_source) or [FONT_FAMILY]
    adapter_policy = AdapterGatePolicy(
        min_native_object_ratio=0.80,
        require_all_text_editable=True,
        require_notes=True,
        require_font_family=FONT_FAMILY,
        require_ea_font=True,
        min_font_pt=effective_min,
        forbid_svg_only_blip=True,
        forbid_external_relationships=True,
        max_picture_area_ratio=0.60,
        run_pptforge_static_gate=True,
        run_pptforge_ooxml_gate=True,
        allowed_font_families=list(families),
        font_size_mode=typography.font_size_mode,
        reading_min_font_pt=float(typography.reading_min_font_pt),
    )
    design_policy = design_source_to_gate_policy(
        design_source,
        base_policy=GatePolicy(
            min_native_object_ratio=0.80,
            require_notes=True,
            min_font_pt=effective_min,
        ),
        font_size_mode=typography.font_size_mode,
        reading_min_font_pt=float(typography.reading_min_font_pt),
    )
    return adapter_policy, design_policy


def _paginate_dense_bullets(
    outline: DeckOutline, max_items: int
) -> tuple[DeckOutline, list[dict[str, Any]]]:
    slides: list[SlideSpec] = []
    changes: list[dict[str, Any]] = []
    for source_index, slide in enumerate(outline.slides, start=1):
        if (
            len(slide.elements) == 1
            and slide.elements[0].kind == "bullets"
            and len(slide.elements[0].items) > max_items
        ):
            element = slide.elements[0]
            items = list(element.items)
            page_count = math.ceil(len(items) / max_items)
            base, remainder = divmod(len(items), page_count)
            parts: list[list[str]] = []
            cursor = 0
            for part_index in range(page_count):
                size = base + (1 if part_index < remainder else 0)
                parts.append(items[cursor : cursor + size])
                cursor += size
            for part_index, chunk in enumerate(parts):
                title = (
                    slide.title
                    if part_index == 0
                    else f"{slide.title}（续{part_index + 1}）"
                )
                chunk_element = replace(element, items=tuple(chunk))
                slides.append(
                    replace(slide, title=title, elements=(chunk_element,))
                )
            changes.append(
                {"page": source_index, "items": len(items), "pages": len(parts)}
            )
        else:
            slides.append(slide)
    if not changes:
        return outline, []
    adapted = replace(outline, slides=tuple(slides))
    return adapted, changes


def _is_overlap_quality_error(exc: HtmlToNativeError) -> bool:
    if exc.code not in ("quality_gate_failed", "policy_failed"):
        return False
    joined = "\n".join([exc.message, *exc.issues]).casefold()
    return "文本框重叠" in joined or "overlap" in joined


def _convert_offline(
    outline: DeckOutline,
    *,
    render_style_id: str,
    canvas: str,
    adapter_policy: Any,
    work_root: Path,
    brand_tokens: Any = None,
) -> tuple[DeckOutline, dict[str, Any], HtmlNativeResult, dict[str, Any] | None]:
    def _attempt(
        candidate: DeckOutline, directory: Path
    ) -> tuple[dict[str, Any], HtmlNativeResult]:
        snapshot = outline_to_snapshot(candidate, render_style_id, brand_tokens=brand_tokens)
        result = convert_html_to_native(
            snapshot,
            directory,
            canvas=canvas,
            policy=adapter_policy,
        )
        return snapshot, result

    try:
        snapshot, native = _attempt(outline, work_root / "native")
        return outline, snapshot, native, None
    except HtmlToNativeError as first_error:
        if not _is_overlap_quality_error(first_error):
            raise
        last_error = first_error
        for limit in _OVERLAP_RETRY_LIMITS:
            adapted, changes = _paginate_dense_bullets(outline, limit)
            if not changes:
                continue
            try:
                snapshot, native = _attempt(
                    adapted, work_root / f"native-{limit}"
                )
            except HtmlToNativeError as retry_error:
                last_error = retry_error
                continue
            adaptation = {
                "trigger": "native_overlap_retry",
                "max_items_per_page": limit,
                "slide_count_before": len(outline.slides),
                "slide_count_after": len(adapted.slides),
                "splits": changes,
            }
            return adapted, snapshot, native, adaptation
        raise last_error from None


def _outline_element_kinds(outline: DeckOutline) -> set[str]:
    kinds: set[str] = set()
    for slide in outline.slides:
        for element in slide.elements:
            kinds.add(element.kind)
    return kinds


def _visual_roles(outline: DeckOutline) -> list[str]:
    roles: list[str] = []
    for slide in outline.slides:
        if slide.role in ("cover", "section", "summary"):
            roles.append(slide.role)
        else:
            roles.append("content")
    return roles


def _preview_tools_available() -> bool:
    return shutil.which("soffice") is not None and shutil.which("pdftoppm") is not None


def _render_preview(
    pptx_path: Path,
    preview_out: Path,
    *,
    outline: DeckOutline,
    dpi: int,
) -> tuple[RenderResult, dict[str, Any]]:
    if not _preview_tools_available():
        raise RedesignError(
            "未找到 soffice/pdftoppm，无法执行 --preview（渲染环境不可用）",
            code="redesign_preview_unavailable",
        )
    try:
        rendered = render_deck(pptx_path, preview_out, dpi=dpi)
    except PreviewUnavailableError as exc:
        raise RedesignError(
            f"渲染预览不可用：{redact_report_text(str(exc))}",
            code="redesign_preview_unavailable",
        ) from exc
    except DesignInputError as exc:
        raise RedesignError(
            f"渲染预览失败：{redact_report_text(str(exc))}",
            code="redesign_preview_failed",
        ) from exc
    roles = _visual_roles(outline)
    if len(roles) != len(rendered.pngs):
        raise RedesignError(
            "渲染预览页数与大纲页数不一致",
            code="redesign_preview_failed",
        )
    try:
        visual: VisualReport = run_visual_gates(rendered.pngs, roles=roles)
    except Exception as exc:
        raise RedesignError(
            f"视觉门执行失败：{redact_report_text(str(exc))}",
            code="redesign_preview_failed",
        ) from exc
    pages = [
        {
            "page": item.page,
            "role": roles[item.page - 1],
            "ink_ratio": round(float(item.ink_ratio), 4),
            "max_empty_ratio": round(float(item.max_empty_ratio), 4),
            "issues": [_safe_warning(issue) for issue in item.issues],
        }
        for item in visual.pages
    ]
    contact_sheet = rendered.contact_sheet
    preview_info: dict[str, Any] = {
        "rendered": True,
        "dpi": rendered.dpi,
        "pages": list(rendered.pages),
        "files": [path.name for path in rendered.pngs],
        "contact_sheet": (
            f"{PREVIEW_DIR_NAME}/{contact_sheet.name}"
            if contact_sheet is not None
            else None
        ),
        "persisted": True,
        "visual": {
            "status": "passed" if visual.ok else "issues",
            "ok": bool(visual.ok),
            "blocking": True,
            "issues": [_safe_warning(issue) for issue in visual.issues],
            "pages": pages,
        },
    }
    return rendered, preview_info


def _injected_brand_bits(brand_injection: Mapping[str, Any] | None) -> list[str]:
    if not isinstance(brand_injection, Mapping) or brand_injection.get("applied") is not True:
        return []
    bits: list[str] = []
    palette_source = str(brand_injection.get("palette_source", ""))
    if palette_source in ("brand", "overrides", "brand_repaired", "overrides_repaired"):
        bits.append("主题色")
    font_source = str(brand_injection.get("font_source", ""))
    if font_source in ("brand", "brand_partial"):
        bits.append("字体")
    canvas = brand_injection.get("canvas")
    if isinstance(canvas, Mapping) and canvas.get("applied") is True:
        bits.append("画布")
    return bits


def _design_limitations(
    *,
    design_source: DesignSource,
    render_style_id: str,
    outline: DeckOutline,
    adaptation: Mapping[str, Any] | None,
    preview_info: Mapping[str, Any],
    review_verdict: str,
    brand_injection: Mapping[str, Any] | None = None,
    extra_limitations: Sequence[str] = (),
) -> list[str]:
    limitations: list[str] = []
    bits = _injected_brand_bits(brand_injection)
    injected_text = (
        "/".join(bits)
        if bits
        else "默认安全 tokens（模板品牌 tokens 不可用或对比度不足）"
    )
    if design_source.origin is DesignOrigin.user_template:
        limitations.append(
            "用户模板已按最高优先级解析并注入模板"
            f"{injected_text}到 HTML/PPTX（沿用 {render_style_id} 版式语法）；"
            "未将模板母版/版式几何/主题 XML 与图片资产克隆到输出，"
            "不声称完整套用模板母版。"
        )
    elif design_source.origin is DesignOrigin.source_theme:
        limitations.append(
            f"源稿品牌主题已解析并注入{injected_text}到 HTML/PPTX"
            f"（沿用 {render_style_id} 版式语法）；"
            "未将源稿母版/旧版式几何与图片资产克隆到输出，"
            "不声称保留源稿整体外观。"
        )
    if isinstance(brand_injection, Mapping):
        raw_warnings = brand_injection.get("warnings")
        if isinstance(raw_warnings, Sequence) and not isinstance(
            raw_warnings, (str, bytes, bytearray)
        ):
            for item in raw_warnings:
                if str(item).strip():
                    limitations.append(str(item))
    for item in extra_limitations:
        if str(item).strip():
            limitations.append(str(item))
    kinds = _outline_element_kinds(outline)
    if "image" in kinds:
        limitations.append(
            "图片元素按 STYLE-002 占位框+相对路径文本呈现，未内嵌源图片二进制；"
            "源图片引用保留于 outline/HTML，源资产未导出。"
        )
    if "chart" in kinds:
        limitations.append(
            "图表按 STYLE-002 统一柱/条形原生形状重绘，原图表类型不保留；分类/系列/数值已保留。"
        )
    if adaptation:
        limitations.append(
            "检测到超密要点页，已按确定性续页拆分以满足原生文本框无重叠门禁；"
            f"页数由 {adaptation['slide_count_before']} 变为 {adaptation['slide_count_after']}，"
            "文本/数字/notes 全量保留。"
        )
    visual = preview_info.get("visual")
    if isinstance(visual, Mapping) and visual.get("status") == "not_run":
        limitations.append(
            "未请求 --preview：未生成渲染 PNG/contact sheet，视觉门未执行（未声称通过）。"
        )
    elif isinstance(visual, Mapping) and visual.get("ok") is False:
        limitations.append(
            "渲染视觉门（--preview）未通过：视觉门在 --preview 下为阻断门禁，"
            "不提交交付包，不声称质量门通过。"
        )
    if review_verdict == "needs_human":
        limitations.append(
            "离线 HeuristicCritic 不覆盖纯视觉审美，review verdict=needs_human 需人工签收；"
            "设计评审为离线结构性参考，不阻断交付（硬门为 adapter static/OOXML/semantic/"
            "policy 与可编辑语义门）。"
        )
    elif review_verdict == "fail":
        limitations.append(
            "离线 HeuristicCritic 设计评审 verdict=fail（启发式红线/严重发现，"
            "可能包含对 STYLE-002 表格/装饰形状的假阳性）；设计评审不阻断交付，"
            "需人工复核 design-review.json。"
        )
    return [_safe_limitation(item) for item in _dedupe(limitations)]


def _design_warnings(
    design_source: DesignSource,
    render_style_id: str,
    content: ContentOutlineResult,
    conversion: Mapping[str, Any],
    adaptation: Mapping[str, Any] | None,
    preview_info: Mapping[str, Any],
    brand_injection: Mapping[str, Any] | None = None,
) -> list[str]:
    warnings: list[str] = []
    for notice in design_source.notices:
        if notice.level == "warning":
            warnings.append(notice.message)
    if design_source.origin is DesignOrigin.user_template:
        warnings.append(
            f"用户模板已注入主题色/字体/画布 tokens（渲染风格 {render_style_id}）；"
            "母版/版式未继承（详见 limitations）"
        )
    elif design_source.origin is DesignOrigin.source_theme:
        warnings.append(
            f"源稿品牌主题色/字体/画布已注入渲染（渲染风格 {render_style_id}）；"
            "母版/旧版式未继承（详见 limitations）"
        )
    if isinstance(brand_injection, Mapping):
        raw_warnings = brand_injection.get("warnings")
        if isinstance(raw_warnings, Sequence) and not isinstance(
            raw_warnings, (str, bytes, bytearray)
        ):
            warnings.extend(_safe_warning(item) for item in raw_warnings)
    warnings.extend(content.warnings)
    conv_warnings = conversion.get("warnings", [])
    if isinstance(conv_warnings, list):
        warnings.extend(str(item) for item in conv_warnings)
    if adaptation:
        warnings.append(
            f"超密要点页已续页拆分（上限 {adaptation['max_items_per_page']} 条/页）："
            f"{adaptation['slide_count_before']} → {adaptation['slide_count_after']} 页"
        )
    visual = preview_info.get("visual")
    if isinstance(visual, Mapping) and visual.get("ok") is False:
        issues = visual.get("issues", [])
        count = len(issues) if isinstance(issues, list) else 0
        warnings.append(f"渲染视觉门存在 {count} 项阻断问题（详见 quality.visual）")
    return _dedupe([_safe_warning(item) for item in warnings if str(item).strip()])


def _warning_summary(
    content: ContentOutlineResult,
    conversion: Mapping[str, Any],
    adaptation: Mapping[str, Any] | None,
    preview_info: Mapping[str, Any],
    total_warnings: int,
) -> dict[str, Any]:
    by_reason: dict[str, int] = {}
    by_source_kind: dict[str, int] = {}
    for item in content.unsupported:
        by_reason[item.reason] = by_reason.get(item.reason, 0) + 1
        by_source_kind[item.source_kind] = by_source_kind.get(item.source_kind, 0) + 1
    conv_warnings = conversion.get("warnings", [])
    conv_count = len(conv_warnings) if isinstance(conv_warnings, list) else 0
    visual = preview_info.get("visual", {})
    visual_issues = visual.get("issues", []) if isinstance(visual, Mapping) else []
    visual_count = len(visual_issues) if isinstance(visual_issues, list) else 0
    accounted = (
        len(content.unsupported)
        + conv_count
        + visual_count
        + (1 if adaptation else 0)
    )
    return {
        "total": total_warnings,
        "unsupported": {
            "total": len(content.unsupported),
            "by_reason": dict(sorted(by_reason.items())),
            "by_source_kind": dict(sorted(by_source_kind.items())),
            "note": (
                "未映射源元素逐条记录于 content.unsupported（脱敏 source_kind/reason/detail）；"
                "正文/数字/notes 以 adapter semantic 门枚举校验为准，不从 warning 数量推断。"
            ),
        },
        "conversion_warning_count": conv_count,
        "adaptation_count": 1 if adaptation else 0,
        "visual_issue_count": visual_count,
        "design_notice_count": max(0, total_warnings - accounted),
    }


def _build_report(
    *,
    source_format: str,
    source_sha: str,
    source_bytes: int,
    design_source: DesignSource,
    render_style_id: str,
    render_stylepack: StylePack,
    review_profile: DesignProfile,
    canvas: str,
    canvas_width_in: float | None,
    canvas_height_in: float | None,
    brand_injection: Mapping[str, Any],
    outline: DeckOutline,
    outline_sha: str,
    content: ContentOutlineResult,
    adaptation: Mapping[str, Any] | None,
    conversion: Mapping[str, Any],
    editability: Any,
    review_verdict: str,
    review_summary: Mapping[str, Any],
    preview_info: Mapping[str, Any],
    limitations: Sequence[str],
    warnings: Sequence[str],
    artifacts: Mapping[str, Any],
) -> dict[str, Any]:
    gates = conversion.get("gates", {})
    gates_map = gates if isinstance(gates, Mapping) else {}
    quality_gates = {
        "static_ok": bool(gates_map.get("static_ok", False)),
        "ooxml_ok": bool(gates_map.get("ooxml_ok", False)),
        "semantic_ok": bool(gates_map.get("semantic_ok", False)),
        "policy_ok": bool(gates_map.get("adapter_policy_ok", False)),
        "editability_ok": bool(editability.ok),
    }
    visual_info = preview_info.get("visual", {})
    visual_rendered = bool(preview_info.get("rendered"))
    visual_ok = visual_info.get("ok") if isinstance(visual_info, Mapping) else None
    blocking_ok = all(quality_gates.values()) and (
        visual_ok is True if visual_rendered else True
    )
    blocking_gates = [
        "adapter.static",
        "adapter.ooxml",
        "adapter.semantic",
        "adapter.policy",
        "editability",
    ]
    if visual_rendered:
        blocking_gates.append("visual")
    content_source = content.provenance.get("source", {})
    content_source_map = content_source if isinstance(content_source, Mapping) else {}
    outline_roles = [slide.role for slide in outline.slides]
    report: dict[str, Any] = {
        "schema_version": REDESIGN_SCHEMA_VERSION,
        "engine_version": REDESIGN_ENGINE_VERSION,
        "command": "redesign",
        "status": "passed" if blocking_ok else "failed",
        "versions": {
            "pptforge": __version__,
            "redesign_engine": REDESIGN_ENGINE_VERSION,
            "content_outline_engine": CONTENT_OUTLINE_ENGINE_VERSION,
            "html_template_engine": HTML_TEMPLATE_ENGINE_VERSION,
            "stylepack": render_stylepack.version,
        },
        "source": {
            "format": source_format,
            "sha256": source_sha,
            "bytes": source_bytes,
            "source_slides": content_source_map.get("slide_count")
            or content_source_map.get("section_count"),
        },
        "design": {
            "origin": str(design_source.origin),
            "style_id": design_source.style_id,
            "style_version": design_source.style_version,
            "render_style": render_style_id,
            "render_style_version": render_stylepack.version,
            "profile_id": review_profile.profile_id,
            "profile_version": review_profile.version,
            "canvas": {
                "mode": canvas,
                "width_in": (
                    canvas_width_in if canvas_width_in is not None else CANVAS_SIZES_IN[canvas][0]
                ),
                "height_in": (
                    canvas_height_in
                    if canvas_height_in is not None
                    else CANVAS_SIZES_IN[canvas][1]
                ),
            },
            "brand_injection": dict(brand_injection),
            "design_source": design_source.to_dict(),
            "notices": [notice.to_dict() for notice in design_source.notices],
        },
        "outline": {
            "slides": len(outline.slides),
            "roles": outline_roles,
            "sha256": outline_sha,
            "adapted": bool(adaptation),
            "adaptations": list(adaptation["splits"]) if adaptation else [],
            "html_canvas_px": {
                "width": HTML_DECK_WIDTH_PX,
                "height": HTML_DECK_HEIGHT_PX,
            },
        },
        "content": {
            "source": dict(content_source_map),
            "warnings": [_safe_warning(item) for item in content.warnings],
            "unsupported": [
                item.to_dict()
                for item in content.unsupported
                if isinstance(item, UnsupportedElement)
            ],
        },
        "conversion": {
            "schema_version": REDESIGN_CONVERSION_REPORT_SCHEMA_VERSION,
            "output_sha256": conversion.get("output_sha256"),
            "native_ratio": conversion.get("native_ratio"),
            "text_editable": conversion.get("text_editable"),
            "editable_text_ratio": conversion.get("editable_text_ratio"),
            "editable_text_chars": conversion.get("editable_text_chars"),
            "image_layers": conversion.get("image_layers", []),
            "gates": dict(gates_map),
            "skipped": conversion.get("skipped", []),
            "warnings": conversion.get("warnings", []),
            "metrics": conversion.get("metrics", {}),
            "canvas": conversion.get("canvas", {}),
            "font_policy": conversion.get("font_policy", {}),
        },
        "quality": {
            "ok": blocking_ok,
            "blocking": True,
            "blocking_gates": blocking_gates,
            "static": {"ok": quality_gates["static_ok"]},
            "ooxml": {"ok": quality_gates["ooxml_ok"]},
            "semantic": {"ok": quality_gates["semantic_ok"]},
            "policy": {"ok": quality_gates["policy_ok"]},
            "editability": {
                "ok": bool(editability.ok),
                "native_object_ratio": editability.native_object_ratio,
                "editable_text_ratio": editability.editable_text_ratio,
                "notes_page_count": editability.notes_page_count,
                "missing_notes_pages": list(editability.missing_notes_pages),
                "min_font_pt": editability.min_font_pt,
                "fonts": list(editability.fonts),
                "font_family_violations": editability.font_family_violations,
                "issues": list(editability.issues),
                "policy": editability.policy,
            },
            "design_review": {
                "ok": review_verdict != "fail",
                "verdict": review_verdict,
                "blocking": False,
                "advisory": True,
                "heuristic_needs_human": review_verdict == "needs_human",
            },
            "visual": dict(preview_info.get("visual", {})),
        },
        "review": dict(review_summary),
        "preview": dict(preview_info),
        "artifacts": dict(artifacts),
        "limitations": list(limitations),
        "warnings": list(warnings),
        "warnings_summary": _warning_summary(
            content, conversion, adaptation, preview_info, len(warnings)
        ),
    }
    return report


def _write_package_files(
    *,
    work_root: Path,
    final_outline: DeckOutline,
    html_deck: Any,
    native: HtmlNativeResult,
    review_json_path: Path,
    conversion_report: Mapping[str, Any],
    report: dict[str, Any],
    rendered: RenderResult | None,
) -> tuple[Path, dict[str, Any]]:
    pkg = work_root / "pkg"
    pkg.mkdir(parents=True, exist_ok=False)
    deck_pptx = pkg / "deck.pptx"
    shutil.copyfile(native.pptx_path, deck_pptx)
    deck_html = pkg / "deck.html"
    deck_html.write_text(html_deck.html, encoding="utf-8", newline="\n")
    outline_json = pkg / "outline.json"
    outline_json.write_text(
        json.dumps(final_outline.to_dict(), ensure_ascii=False, sort_keys=True, indent=2) + "\n",
        encoding="utf-8",
        newline="\n",
    )
    design_review = pkg / "design-review.json"
    try:
        raw_review_payload = json.loads(review_json_path.read_text(encoding="utf-8"))
        if not isinstance(raw_review_payload, Mapping):
            raise RedesignError("review 输出结构非法", code="redesign_output_error")
        cleaned_review_payload = sanitize_json_value(raw_review_payload, "design_review")
        if not isinstance(cleaned_review_payload, Mapping):
            raise RedesignError("review 脱敏结果结构非法", code="redesign_output_error")
        sanitized_review = DeckDesignReview.from_dict(dict(cleaned_review_payload))
        design_review.write_text(
            _json_text(sanitized_review.to_dict()),
            encoding="utf-8",
            newline="\n",
        )
    except RedesignError:
        raise
    except (OSError, json.JSONDecodeError, DesignValidationError, ValueError) as exc:
        raise RedesignError(
            f"review 输出脱敏校验失败：{redact_report_text(str(exc))}",
            code="redesign_output_error",
        ) from exc
    if native.editable_map_path is None or not native.editable_map_path.is_file():
        raise RedesignError("原生转换未产出 editable_map.json", code="redesign_output_error")
    editable_map = pkg / "editable-map.json"
    shutil.copyfile(native.editable_map_path, editable_map)
    conversion_report_json = pkg / "conversion-report.json"
    conversion_report_json.write_text(
        _json_text(dict(conversion_report)),
        encoding="utf-8",
        newline="\n",
    )
    if rendered is not None:
        preview_dir = pkg / PREVIEW_DIR_NAME
        preview_dir.mkdir()
        for png in rendered.pngs:
            shutil.copyfile(png, preview_dir / png.name)
        if rendered.contact_sheet is not None:
            shutil.copyfile(rendered.contact_sheet, preview_dir / rendered.contact_sheet.name)
            shutil.copyfile(rendered.contact_sheet, pkg / OPTIONAL_CONTACT_SHEET)
        else:
            raise RedesignError("预览未生成 contact sheet", code="redesign_preview_failed")
    artifacts: dict[str, Any] = {}
    for key, name in (
        ("deck", "deck.pptx"),
        ("html", "deck.html"),
        ("outline", "outline.json"),
        ("design_review", "design-review.json"),
        ("editable_map", "editable-map.json"),
        ("conversion_report", "conversion-report.json"),
    ):
        path = pkg / name
        artifacts[key] = {
            "path": name,
            "sha256": _sha256_file(path),
            "bytes": path.stat().st_size,
        }
    artifacts["report"] = {"path": "report.json"}
    if rendered is not None:
        preview_files = []
        for item in sorted((pkg / PREVIEW_DIR_NAME).iterdir()):
            preview_files.append(
                {
                    "path": f"{PREVIEW_DIR_NAME}/{item.name}",
                    "sha256": _sha256_file(item),
                    "bytes": item.stat().st_size,
                }
            )
        artifacts["preview"] = {"path": PREVIEW_DIR_NAME, "files": preview_files}
        sheet = pkg / OPTIONAL_CONTACT_SHEET
        artifacts["contact_sheet"] = {
            "path": OPTIONAL_CONTACT_SHEET,
            "sha256": _sha256_file(sheet),
            "bytes": sheet.stat().st_size,
        }
    else:
        artifacts["preview"] = None
        artifacts["contact_sheet"] = None
    report["artifacts"] = artifacts
    report_path = pkg / "report.json"
    report_path.write_text(_json_text(report), encoding="utf-8", newline="\n")
    return pkg, report


def _ensure_parents(path: Path) -> list[Path]:
    missing: list[Path] = []
    cursor = path
    while not cursor.exists():
        missing.append(cursor)
        if cursor.parent == cursor:
            break
        cursor = cursor.parent
    created: list[Path] = []
    for directory in reversed(missing):
        try:
            directory.mkdir()
        except FileExistsError:
            continue
        created.append(directory)
    return created


def _cleanup_created_dirs(dirs: Sequence[Path]) -> None:
    for directory in reversed(dirs):
        try:
            directory.rmdir()
        except OSError:
            pass


def _canonicalize_pptx_zip(pptx_path: Path) -> str:
    """Canonicalize PPTX zip entries (fixed timestamp/order/attrs) and return sha256."""
    try:
        with zipfile.ZipFile(pptx_path, "r") as source:
            infos = source.infolist()
            names = [info.filename for info in infos]
            if len(set(names)) != len(names):
                raise RedesignError(
                    "原生 PPTX ZIP 含重复条目，无法规范化",
                    code="redesign_output_error",
                )
            entries = {
                info.filename: (info.compress_type, source.read(info.filename))
                for info in infos
            }
    except RedesignError:
        raise
    except (OSError, zipfile.BadZipFile) as exc:
        raise RedesignError(
            f"原生 PPTX 无法读取以规范化：{redact_report_text(str(exc))}",
            code="redesign_output_error",
        ) from exc
    if "[Content_Types].xml" not in entries:
        raise RedesignError(
            "原生 PPTX 缺少 [Content_Types].xml，无法规范化",
            code="redesign_output_error",
        )
    try:
        fd, tmp_name = tempfile.mkstemp(
            prefix=f".{pptx_path.name}.", suffix=".canon", dir=str(pptx_path.parent)
        )
        os.close(fd)
    except OSError as exc:
        raise RedesignError(
            f"创建 PPTX 规范化临时文件失败：{redact_report_text(str(exc))}",
            code="redesign_output_error",
        ) from exc
    tmp_path = Path(tmp_name)
    try:
        with zipfile.ZipFile(tmp_path, "w") as target:
            for name in sorted(entries):
                compress_type, data = entries[name]
                info = zipfile.ZipInfo(filename=name, date_time=_ZIP_FIXED_DATETIME)
                info.compress_type = compress_type
                info.create_system = 0
                info.external_attr = 0o644 << 16
                info.internal_attr = 0
                info.comment = b""
                target.writestr(info, data)
        with zipfile.ZipFile(tmp_path, "r") as verify:
            bad = verify.testzip()
            if bad is not None:
                raise RedesignError(
                    f"PPTX 规范化校验失败：条目 {bad} 损坏",
                    code="redesign_output_error",
                )
        os.replace(tmp_path, pptx_path)
    except RedesignError:
        try:
            tmp_path.unlink()
        except OSError:
            pass
        raise
    except BaseException as exc:
        try:
            tmp_path.unlink()
        except OSError:
            pass
        if isinstance(exc, OSError):
            raise RedesignError(
                f"PPTX 规范化写入失败：{redact_report_text(str(exc))}",
                code="redesign_output_error",
            ) from exc
        raise
    return _sha256_file(pptx_path)


def _write_report_temp(source_report: Path, report_target: Path) -> Path:
    """在 report 目标同目录以 O_EXCL 唯一临时文件写入副本（不跟随预置 symlink）。"""
    try:
        fd, temp_name = tempfile.mkstemp(
            prefix=f".{report_target.name}.redesign-",
            suffix=".tmp",
            dir=str(report_target.parent),
        )
    except OSError as exc:
        raise RedesignError(
            f"创建报告临时文件失败：{redact_report_text(str(exc))}",
            code="redesign_output_error",
        ) from exc
    temp_path = Path(temp_name)
    try:
        out_handle = os.fdopen(fd, "wb")
    except BaseException:
        try:
            os.close(fd)
        except OSError:
            pass
        try:
            temp_path.unlink()
        except OSError:
            pass
        raise
    try:
        with out_handle:
            with source_report.open("rb") as in_handle:
                shutil.copyfileobj(in_handle, out_handle)
            out_handle.flush()
            os.fchmod(out_handle.fileno(), 0o644)
            os.fsync(out_handle.fileno())
    except BaseException:
        try:
            temp_path.unlink()
        except OSError:
            pass
        raise
    return temp_path


def _commit_package(
    pkg: Path,
    out_path: Path,
    report_target: Path | None,
) -> None:
    _preflight_existing_package(out_path)
    if report_target is not None:
        if report_target.is_symlink():
            raise RedesignError("--report 不能是符号链接", code="redesign_output_invalid")
        if report_target.exists() and not report_target.is_file():
            raise RedesignError(
                "--report 必须是普通文件路径", code="redesign_output_invalid"
            )
    created_dirs: list[Path] = []
    commit_stage: Path | None = None
    backup_out: Path | None = None
    report_backup: Path | None = None
    report_backup_dir: Path | None = None
    report_tmp: Path | None = None
    committed = False
    preserve_out_backup = False
    placed: list[Path] = []
    backups: list[tuple[Path, Path]] = []
    out_existed = out_path.exists()
    try:
        created_dirs.extend(_ensure_parents(out_path))
        commit_stage = Path(
            tempfile.mkdtemp(prefix=".redesign-commit-", dir=str(out_path.parent))
        )
        staged_pkg = commit_stage / "pkg"
        shutil.copytree(pkg, staged_pkg)
        backup_out = Path(
            tempfile.mkdtemp(prefix=".redesign-backup-", dir=str(out_path.parent))
        )
        out_path.mkdir(exist_ok=True)
        package_files = [name for name in MANAGED_PACKAGE_FILES if (staged_pkg / name).exists()]
        if not (staged_pkg / PREVIEW_DIR_NAME).exists():
            package_files = [name for name in package_files if name != OPTIONAL_CONTACT_SHEET]
        managed_targets: list[tuple[str, Path, Path]] = []
        for name in MANAGED_PACKAGE_FILES:
            managed_targets.append((name, out_path / name, staged_pkg / name))
        managed_targets.append(
            (PREVIEW_DIR_NAME, out_path / PREVIEW_DIR_NAME, staged_pkg / PREVIEW_DIR_NAME)
        )
        for name, target, staged in managed_targets:
            if target.exists() or target.is_symlink():
                bak = backup_out / name
                os.replace(target, bak)
                backups.append((target, bak))
            if name in package_files or (
                name == PREVIEW_DIR_NAME and staged.exists()
            ):
                os.replace(staged, target)
                placed.append(target)
        if report_target is not None:
            created_dirs.extend(_ensure_parents(report_target.parent))
            report_tmp = _write_report_temp(pkg / "report.json", report_target)
            if report_target.exists() or report_target.is_symlink():
                report_backup_dir = Path(
                    tempfile.mkdtemp(
                        prefix=f".{report_target.name}.redesign-bak-",
                        dir=str(report_target.parent),
                    )
                )
                report_backup = report_backup_dir / report_target.name
                os.replace(report_target, report_backup)
            os.replace(report_tmp, report_target)
            report_tmp = None
            placed.append(report_target)
        committed = True
    except BaseException as exc:
        for target in reversed(placed):
            try:
                if target.is_dir() and not target.is_symlink():
                    shutil.rmtree(target)
                elif target.exists() or target.is_symlink():
                    target.unlink()
            except OSError:
                pass
        for target, bak in reversed(backups):
            try:
                if bak.exists() or bak.is_symlink():
                    os.replace(bak, target)
            except OSError:
                if bak.exists() or bak.is_symlink():
                    preserve_out_backup = True
        if report_backup is not None and (
            report_backup.exists() or report_backup.is_symlink()
        ):
            try:
                os.replace(report_backup, report_target)  # type: ignore[arg-type]
            except OSError:
                pass
        if not out_existed:
            try:
                if out_path.exists():
                    out_path.rmdir()
            except OSError:
                pass
        backup_note = ""
        if preserve_out_backup and backup_out is not None:
            backup_note = f"；旧交付文件恢复失败，已保留备份目录：{backup_out}"
        if report_backup_dir is not None and report_backup is not None and (
            report_backup.exists() or report_backup.is_symlink()
        ):
            backup_note += f"；旧 report 备份保留于：{report_backup}"
        if isinstance(exc, RedesignError):
            if backup_note:
                raise RedesignError(
                    f"{exc.message}{backup_note}",
                    code=exc.code,
                    issues=exc.issues,
                ) from exc
            raise
        if isinstance(exc, OSError):
            raise RedesignError(
                f"写入交付包失败：{redact_report_text(str(exc))}{backup_note}",
                code="redesign_output_error",
            ) from exc
        if backup_note:
            raise RedesignError(
                f"写入交付包失败：{type(exc).__name__}{backup_note}",
                code="redesign_output_error",
            ) from exc
        raise
    finally:
        if report_tmp is not None:
            try:
                report_tmp.unlink()
            except OSError:
                pass
        if report_backup_dir is not None and (
            committed
            or report_backup is None
            or not (report_backup.exists() or report_backup.is_symlink())
        ):
            shutil.rmtree(report_backup_dir, ignore_errors=True)
        if backup_out is not None and not preserve_out_backup:
            shutil.rmtree(backup_out, ignore_errors=True)
        if commit_stage is not None:
            shutil.rmtree(commit_stage, ignore_errors=True)
        preserve_report_backup = (
            not committed
            and report_backup_dir is not None
            and report_backup is not None
            and (report_backup.exists() or report_backup.is_symlink())
        )
        if not committed and not preserve_report_backup and not preserve_out_backup:
            _cleanup_created_dirs(created_dirs)


def _require_report_quality_ok(report: Mapping[str, Any]) -> None:
    quality = report.get("quality")
    if (
        not isinstance(quality, Mapping)
        or quality.get("ok") is not True
        or report.get("status") != "passed"
    ):
        raise RedesignError(
            "质量门未通过：report quality.ok/status 不为通过状态",
            code="quality_gate_failed",
        )


def redesign_source(
    source: str | Path,
    out_dir: str | Path,
    *,
    style_id: str | None = None,
    template_path: str | Path | None = None,
    canvas: str | None = None,
    preview: bool = False,
    profile: str | None = None,
    dpi: int = 110,
    report_path: str | Path | None = None,
) -> RedesignResult:
    """旧 PPT / 文档 → DeckOutline → 3 风格 HTML/原生 PPTX → 评审/门禁 → 原子交付包。

    默认离线主路径（``outline_to_snapshot`` 直接喂给 ``convert_html_to_native``），
    无浏览器/Playwright 依赖；可选 ``preview=True`` 用 render/preview 生成 PNG/contact sheet。
    """
    requested_canvas = canvas
    if requested_canvas is not None:
        _validate_canvas(requested_canvas)
    try:
        validated_dpi = validate_dpi(dpi)
    except DesignInputError as exc:
        raise RedesignError(str(exc), code="redesign_invalid_dpi") from exc
    source_path, source_format = _validate_source_path(source)
    if style_id is not None:
        get_stylepack(style_id)
    out_path, report_target = _resolve_out_paths(
        source_path, out_dir, report_path, template_path=template_path
    )
    _preflight_existing_package(out_path)
    if preview and not _preview_tools_available():
        raise RedesignError(
            "未找到 soffice/pdftoppm，无法执行 --preview（渲染环境不可用）",
            code="redesign_preview_unavailable",
        )
    source_sha = _sha256_file(source_path)
    source_bytes = source_path.stat().st_size

    work_root = Path(tempfile.mkdtemp(prefix="pptforge-redesign-"))
    try:
        content = _extract_content(source_path, source_format)
        design_source, render_style_id, stylepack, review_profile = _resolve_design(
            source_path=source_path,
            source_format=source_format,
            style_id=style_id,
            template_path=template_path,
            profile_id=profile,
        )
        brand_tokens = (
            design_source
            if design_source.origin
            in (DesignOrigin.user_template, DesignOrigin.source_theme)
            else None
        )
        try:
            brand_plan = resolve_brand_injection(
                render_style_id, brand_tokens=brand_tokens
            )
        except (DesignValidationError, ValueError) as exc:
            raise RedesignError(
                f"品牌 token 注入解析失败：{redact_report_text(str(exc))}",
                code="redesign_brand_token_invalid",
            ) from exc
        canvas_mode, canvas_width, canvas_height, converter_canvas, canvas_override_note = (
            _resolve_effective_canvas(requested_canvas, brand_plan)
        )
        brand_injection = brand_plan.to_dict()
        brand_injection["effective_canvas"] = {
            "mode": canvas_mode,
            "width_in": canvas_width,
            "height_in": canvas_height,
        }
        if canvas_override_note is not None:
            brand_canvas_info = brand_injection.get("canvas")
            if isinstance(brand_canvas_info, dict):
                brand_canvas_info["applied"] = False
                brand_canvas_info["reason"] = "explicit_canvas_override"
        adapter_policy, design_policy = _build_policies(design_source, review_profile)
        final_outline, _snapshot, native, adaptation = _convert_offline(
            content.outline,
            render_style_id=render_style_id,
            canvas=converter_canvas,
            adapter_policy=adapter_policy,
            work_root=work_root,
            brand_tokens=brand_tokens,
        )
        raw_conversion_report = native.report
        if not isinstance(raw_conversion_report, Mapping):
            raise RedesignError(
                "原生转换报告结构非法（缺少 gates 映射）",
                code="quality_gate_failed",
            )
        gates = raw_conversion_report.get("gates")
        if not isinstance(gates, Mapping):
            raise RedesignError(
                "原生转换报告缺少 gates 映射，拒绝跳过硬门",
                code="quality_gate_failed",
            )
        required_gate_names = (
            "static_ok",
            "ooxml_ok",
            "semantic_ok",
            "adapter_policy_ok",
            "editability_ok",
        )
        failed = [name for name in required_gate_names if gates.get(name) is not True]
        if failed:
            warning_items = raw_conversion_report.get("warnings", [])
            warnings_source = (
                [str(item) for item in warning_items[:5]]
                if isinstance(warning_items, Sequence)
                and not isinstance(warning_items, (str, bytes))
                else []
            )
            raise RedesignError(
                "原生转换质量门未通过：" + ", ".join(failed),
                code="quality_gate_failed",
                issues=warnings_source,
            )
        conversion_report = dict(raw_conversion_report)
        conversion_report["output_sha256"] = _canonicalize_pptx_zip(native.pptx_path)
        editability = evaluate_editability(native.pptx_path, policy=design_policy)
        if not editability.ok:
            raise RedesignError(
                "可编辑语义门未通过",
                code="quality_gate_failed",
                issues=list(editability.issues),
            )
        try:
            html_deck = render_html_deck(
                final_outline,
                render_style_id,
                brand_tokens=brand_tokens,
                canvas=(canvas_width, canvas_height),
            )
        except (DesignValidationError, ValueError) as exc:
            raise RedesignError(
                f"HTML 渲染失败：{redact_report_text(str(exc))}",
                code="redesign_render_failed",
            ) from exc
        try:
            review = review_deck(native.pptx_path, profile=review_profile)
        except Exception as exc:
            raise RedesignError(
                f"设计评审失败：{redact_report_text(str(exc))}",
                code="redesign_review_failed",
            ) from exc
        rendered: RenderResult | None = None
        if preview:
            rendered, preview_info = _render_preview(
                native.pptx_path,
                work_root / PREVIEW_DIR_NAME,
                outline=final_outline,
                dpi=validated_dpi,
            )
        else:
            preview_info = {
                "rendered": False,
                "dpi": validated_dpi,
                "pages": [],
                "files": [],
                "contact_sheet": None,
                "persisted": False,
                "visual": {
                    "status": "not_run",
                    "ok": None,
                    "blocking": False,
                    "issues": [],
                    "pages": [],
                },
            }
        if preview and preview_info.get("visual", {}).get("ok") is not True:
            visual_info = preview_info.get("visual", {})
            issues = visual_info.get("issues", [])
            raise RedesignError(
                f"渲染视觉门未通过（{len(issues)} 项问题；--preview 下视觉门为阻断门禁）",
                code="quality_gate_failed",
                issues=[str(item) for item in issues[:10]],
            )
        limitations = _design_limitations(
            design_source=design_source,
            render_style_id=render_style_id,
            outline=final_outline,
            adaptation=adaptation,
            preview_info=preview_info,
            review_verdict=review.verdict,
            brand_injection=brand_injection,
            extra_limitations=(
                (canvas_override_note,) if canvas_override_note is not None else ()
            ),
        )
        warnings = _design_warnings(
            design_source,
            render_style_id,
            content,
            conversion_report,
            adaptation,
            preview_info,
            brand_injection=brand_injection,
        )
        if review.verdict == "fail":
            warnings.append(
                "设计评审 verdict=fail（离线 heuristic 可能假阳性，详见 design-review.json；"
                "不阻断交付，需人工复核）"
            )
        outline_text = json.dumps(
            final_outline.to_dict(), ensure_ascii=False, sort_keys=True, indent=2
        ) + "\n"
        outline_sha = _sha256_text(outline_text)
        review_summary = {
            "profile_id": review.profile_id,
            "profile_version": review.profile_version,
            "verdict": review.verdict,
            "total_score": review.total_score,
            "confidence": review.confidence,
            "redlines": list(review.redlines),
            "findings": len(review.findings),
            "critical_findings": sum(
                1 for item in review.findings if item.severity in ("redline", "critical")
            ),
            "needs_human_reasons": list(review.needs_human_reasons),
            "input_sha256": review.input_sha256,
        }
        appendix: dict[str, Any] = {
            "command": "redesign",
            "schema_version": REDESIGN_SCHEMA_VERSION,
            "design_source": design_source.to_dict(),
            "brand_injection": brand_injection,
            "provenance": {
                "source_format": source_format,
                "source_sha256": source_sha,
                "outline_sha256": outline_sha,
                "render_style": render_style_id,
                "render_style_version": stylepack.version,
                "profile_id": review_profile.profile_id,
                "canvas": canvas_mode,
                "canvas_size": {
                    "width_in": canvas_width,
                    "height_in": canvas_height,
                },
                "engine_version": REDESIGN_ENGINE_VERSION,
                "content_outline": content.provenance.get("source", {}),
            },
            "limitations": list(limitations),
            "warnings_count": len(warnings),
            "editability": editability.to_dict(),
            "semantic_gate": {
                "required": True,
                "ok": editability.ok,
                "issues": list(editability.issues),
            },
            "render": {
                "rendered": bool(preview_info.get("rendered")),
                "dpi": preview_info.get("dpi"),
                "pages": list(preview_info.get("pages", [])),
                "files": (
                    list(preview_info.get("files", []))
                    if preview_info.get("rendered")
                    else []
                ),
                "contact_sheet": preview_info.get("contact_sheet"),
                "persisted": bool(preview_info.get("persisted")),
                "visual": preview_info.get("visual", {}),
            },
            "adaptations": list(adaptation["splits"]) if adaptation else [],
        }
        final_review = attach_review_appendix(review, appendix)
        review_json_path = work_root / "design-review.json"
        write_review_json(final_review, review_json_path)
        report = _build_report(
            source_format=source_format,
            source_sha=source_sha,
            source_bytes=source_bytes,
            design_source=design_source,
            render_style_id=render_style_id,
            render_stylepack=stylepack,
            review_profile=review_profile,
            canvas=canvas_mode,
            canvas_width_in=canvas_width,
            canvas_height_in=canvas_height,
            brand_injection=brand_injection,
            outline=final_outline,
            outline_sha=outline_sha,
            content=content,
            adaptation=adaptation,
            conversion=conversion_report,
            editability=editability,
            review_verdict=review.verdict,
            review_summary=review_summary,
            preview_info=preview_info,
            limitations=limitations,
            warnings=warnings,
            artifacts={},
        )
        _require_report_quality_ok(report)
        _pkg, report = _write_package_files(
            work_root=work_root,
            final_outline=final_outline,
            html_deck=html_deck,
            native=native,
            review_json_path=review_json_path,
            conversion_report=conversion_report,
            report=report,
            rendered=rendered,
        )
        _require_report_quality_ok(report)
        _commit_package(_pkg, out_path, report_target)
        preview_dir = (
            out_path / PREVIEW_DIR_NAME if preview_info.get("rendered") else None
        )
        contact_sheet = (
            out_path / OPTIONAL_CONTACT_SHEET if preview_info.get("rendered") else None
        )
        return RedesignResult(
            out_dir=out_path,
            deck_pptx=out_path / "deck.pptx",
            deck_html=out_path / "deck.html",
            outline_json=out_path / "outline.json",
            design_review_json=out_path / "design-review.json",
            editable_map_json=out_path / "editable-map.json",
            conversion_report_json=out_path / "conversion-report.json",
            report_json=out_path / "report.json",
            preview_dir=preview_dir,
            contact_sheet=contact_sheet,
            report=report,
            warnings=tuple(warnings),
        )
    finally:
        shutil.rmtree(work_root, ignore_errors=True)


__all__ = [
    "CANVAS_CHOICES",
    "CANVAS_SIZES_IN",
    "DEFAULT_CANVAS",
    "DEFAULT_RENDER_STYLE",
    "FIXED_PACKAGE_FILES",
    "MANAGED_PACKAGE_FILES",
    "OPTIONAL_CONTACT_SHEET",
    "PREVIEW_DIR_NAME",
    "REDESIGN_ENGINE_VERSION",
    "REDESIGN_SCHEMA_VERSION",
    "RedesignError",
    "RedesignResult",
    "SUPPORTED_SOURCE_SUFFIXES",
    "redesign_source",
]
