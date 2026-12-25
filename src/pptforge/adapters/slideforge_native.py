"""SlideForge native adapter: deterministic blueprint -> native PPTX.

Uses the vendored MIT ``pptx_kit`` (SlideForge commit ``ba6f64a``) as the
native OOXML construction base. The adapter is fully local/offline: no
network, no LLM, no external image API. All shapes get ``<p:style>`` removed,
all runs use ``Microsoft YaHei`` latin/ea/cs, and speaker notes are written.
Unsupported blueprint elements (currently ``charts``) are recorded in the
report/editable map as skipped rather than silently dropped.
"""

from __future__ import annotations

import hashlib
import json
import os
import platform
import shutil
import tempfile
import time
import zipfile
from collections.abc import Mapping
from datetime import datetime
from pathlib import Path
from typing import Any, Literal

from PIL import Image, UnidentifiedImageError
from pptx import Presentation
from pptx.enum.dml import MSO_LINE_DASH_STYLE
from pptx.enum.shapes import MSO_SHAPE_TYPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.oxml.ns import qn
from pptx.presentation import Presentation as PptxPresentation
from pptx.util import Inches

from pptforge.adapters._vendor.slideforge import (
    LICENSE_SPDX,
    SOURCE_COMMIT,
    SOURCE_URL,
)
from pptforge.adapters._vendor.slideforge import (
    pptx_kit as K,
)
from pptforge.adapters.blueprint import (
    NativeDeckBlueprint,
    NativePageBlueprint,
    NativeRect,
)
from pptforge.adapters.contract import (
    AdapterCapabilities,
    AdapterInput,
    AdapterOutput,
    AdapterReport,
    AssetRecord,
    DependencySpec,
    DesignInputKind,
    EditableElement,
    EditableMap,
    LicenseInfo,
    NativeEditability,
)
from pptforge.adapters.errors import (
    AdapterInputError,
    AdapterOutputError,
    AdapterQualityError,
    BlueprintValidationError,
)
from pptforge.engine.theme_xml import apply_theme_xml
from pptforge.gates.checks import run_gates
from pptforge.gates.ooxml import validate_pptx_package
from pptforge.theme import DEFAULT_THEME, FONT_FAMILY, Theme

ADAPTER_NAME = "slideforge_native"
ADAPTER_VERSION = "0.1.0"
ENGINE_NAME = "SlideForge pptx_kit"
ENGINE_VERSION = SOURCE_COMMIT[:7]

_VENDOR_DIR = Path(__file__).resolve().parent / "_vendor" / "slideforge"
_LICENSE_FILE = _VENDOR_DIR / "LICENSE"
_NOTICE_FILE = _VENDOR_DIR / "NOTICE"

_EMU_PER_INCH = 914400
_EDMAP_SCHEMA_VERSION = 1
_ZIP_FIXED_DATETIME = (1980, 1, 1, 0, 0, 0)
_CORE_FIXED_DATETIME = datetime(2000, 1, 1, 0, 0, 0)
_NOTES_FONT_SIZE_PT = float(DEFAULT_THEME.scale.footnote)
_NOTES_FONT_COLOR = "#" + DEFAULT_THEME.palette.ink
_CHART_SKIP_REASON = "pptx_kit 无原生图表构造器，NativeChart 本轮显式跳过"

ElementKind = Literal["text", "shape", "line", "table", "image", "chart"]


def _map_align(value: str) -> PP_ALIGN:
    if value == "center":
        return PP_ALIGN.CENTER
    if value == "right":
        return PP_ALIGN.RIGHT
    return PP_ALIGN.LEFT


def _map_valign(value: str) -> MSO_ANCHOR:
    if value == "middle":
        return MSO_ANCHOR.MIDDLE
    if value == "bottom":
        return MSO_ANCHOR.BOTTOM
    return MSO_ANCHOR.TOP


def _round_bbox(values: tuple[float, float, float, float]) -> tuple[float, float, float, float]:
    return (
        round(float(values[0]), 4),
        round(float(values[1]), 4),
        round(float(values[2]), 4),
        round(float(values[3]), 4),
    )


def _name_shape(shape: Any, name: str, alt: str = "") -> None:
    shape.name = name
    if not alt:
        return
    for nv_tag in ("p:nvSpPr", "p:nvPicPr", "p:nvCxnSpPr", "p:nvGraphicFramePr"):
        nv = shape._element.find(qn(nv_tag))
        if nv is None:
            continue
        cnv = nv.find(qn("p:cNvPr"))
        if cnv is not None:
            cnv.set("descr", alt)
        break


def _strip_theme_style(shape: Any) -> None:
    element = shape._element
    for style in element.findall(qn("p:style")):
        element.remove(style)


def _shape_text_chars(shape: Any) -> int:
    if getattr(shape, "has_table", False):
        total = 0
        for row in shape.table.rows:
            for cell in row.cells:
                total += len(cell.text.strip())
        return total
    if getattr(shape, "has_text_frame", False):
        return len(shape.text_frame.text.strip())
    return 0


def _bbox_in(shape: Any) -> tuple[float, float, float, float] | None:
    values = (shape.left, shape.top, shape.width, shape.height)
    if any(value is None for value in values):
        return None
    left, top, width, height = (float(value) for value in values)
    return _round_bbox(
        (left / _EMU_PER_INCH, top / _EMU_PER_INCH, width / _EMU_PER_INCH, height / _EMU_PER_INCH)
    )


def _iter_runs(shape: Any) -> list[Any]:
    frames: list[Any] = []
    if getattr(shape, "has_text_frame", False):
        frames.append(shape.text_frame)
    if getattr(shape, "has_table", False):
        for row in shape.table.rows:
            for cell in row.cells:
                frames.append(cell.text_frame)
    runs: list[Any] = []
    for frame in frames:
        for paragraph in frame.paragraphs:
            runs.extend(paragraph.runs)
    return runs


def _run_font_ok(run: Any) -> bool:
    if run.font.name != FONT_FAMILY:
        return False
    rpr = run._r.find(qn("a:rPr"))
    if rpr is None:
        return False
    for tag in ("a:latin", "a:ea", "a:cs"):
        element = rpr.find(qn(tag))
        if element is None or element.get("typeface") != FONT_FAMILY:
            return False
    return True


def _apply_shape_text(
    shape: Any,
    text: str,
    *,
    size_pt: float,
    color: str,
    bold: bool,
    align: str,
    valign: str,
) -> None:
    frame = shape.text_frame
    frame.word_wrap = True
    frame.vertical_anchor = _map_valign(valign)
    frame.margin_left = Inches(0.05)
    frame.margin_right = Inches(0.05)
    frame.margin_top = Inches(0.02)
    frame.margin_bottom = Inches(0.02)
    for index, line in enumerate(text.split("\n")):
        paragraph = frame.paragraphs[0] if index == 0 else frame.add_paragraph()
        paragraph.alignment = _map_align(align)
        run = paragraph.add_run()
        run.text = line
        K.set_run_font(
            run,
            font_name=FONT_FAMILY,
            size=size_pt,
            color=K.rgb(color),
            bold=bold,
        )


def _element_from_shape(
    source_ref: str,
    kind: ElementKind,
    shape: Any,
    *,
    native_editable: bool = True,
    note: str = "",
) -> EditableElement:
    is_picture = shape.shape_type == MSO_SHAPE_TYPE.PICTURE
    return EditableElement(
        source_ref=source_ref,
        kind=kind,
        shape_name=str(shape.name),
        shape_type=str(shape.shape_type),
        native_editable=bool(native_editable and not is_picture),
        bbox_in=_bbox_in(shape),
        text_chars=_shape_text_chars(shape),
        note=note,
    )


def _source_ref(element: Any, default: str) -> str:
    value = getattr(element, "source_ref", None)
    return str(value) if value is not None else default


def _resolve_image_path(raw: str, base_dir: Path) -> Path:
    path = Path(raw)
    if not path.is_absolute():
        path = base_dir / path
    return path.resolve()


def _resolve_and_check_images(
    blueprint: NativeDeckBlueprint, base_dir: Path
) -> dict[tuple[int, int], Path]:
    resolved: dict[tuple[int, int], Path] = {}
    checked: dict[Path, None] = {}
    for page_index, page in enumerate(blueprint.pages, start=1):
        for image_index, image in enumerate(page.images):
            path = _resolve_image_path(image.path, base_dir)
            if not path.is_file():
                raise BlueprintValidationError(
                    f"图片文件不存在或不是普通文件：{image.path}（解析为 {path}）"
                )
            if path not in checked:
                try:
                    with Image.open(path) as im:
                        im.verify()
                except (OSError, ValueError, UnidentifiedImageError) as exc:
                    raise BlueprintValidationError(
                        f"图片无法读取或格式不受支持：{image.path}（解析为 {path}）：{exc}"
                    ) from exc
                checked[path] = None
            resolved[(page_index, image_index)] = path
    return resolved


def _collect_assets(
    blueprint: NativeDeckBlueprint, image_paths: dict[tuple[int, int], Path]
) -> list[AssetRecord]:
    seen: set[Path] = set()
    records: list[AssetRecord] = []
    for page_index, page in enumerate(blueprint.pages, start=1):
        for image_index in range(len(page.images)):
            path = image_paths[(page_index, image_index)]
            if path in seen:
                continue
            seen.add(path)
            records.append(
                AssetRecord(
                    path=str(path),
                    sha256=_sha256_file(path),
                    origin="local",
                    license="UNKNOWN",
                    note="blueprint local image",
                )
            )
    return records


def _build_page(
    slide: Any,
    blueprint: NativeDeckBlueprint,
    page: NativePageBlueprint,
    page_index: int,
    image_paths: dict[tuple[int, int], Path],
) -> tuple[EditableMap, list[dict[str, Any]], list[str]]:
    width_in = float(blueprint.width_in)
    height_in = float(blueprint.height_in)
    elements: list[EditableElement] = []
    skipped: list[dict[str, Any]] = []
    warnings: list[str] = []

    def rect_in(rect: NativeRect) -> tuple[float, float, float, float]:
        return blueprint.rect_in_inches(rect)

    background_ref = f"p{page_index}.background"
    background = K.add_box(
        slide,
        0.0,
        0.0,
        width_in,
        height_in,
        fill=K.rgb(page.background),
        line_color=None,
        radius=0.0,
        shadow=False,
    )
    _name_shape(background, background_ref)
    elements.append(_element_from_shape(background_ref, "shape", background))

    for index, shape in enumerate(page.shapes):
        ref = _source_ref(shape, f"p{page_index}.shape[{index}]")
        x, y, w, h = rect_in(shape.rect)
        fill = K.rgb(shape.fill) if shape.fill is not None else None
        line = K.rgb(shape.line_color) if shape.line_color is not None else None
        if shape.kind == "circle":
            diameter = min(w, h)
            cx = x + w / 2.0
            cy = y + h / 2.0
            obj = K.add_circle_badge(
                slide,
                cx,
                cy,
                diameter,
                text="",
                fill=fill,
                text_color=K.rgb(shape.text_color),
                border=line,
                border_pt=shape.line_width_pt,
                shadow=shape.shadow,
            )
            if shape.dashed and line is not None:
                obj.line.dash_style = MSO_LINE_DASH_STYLE.DASH
        else:
            if shape.radius is not None:
                radius = float(shape.radius)
            elif shape.kind == "pill":
                radius = 0.5
            elif shape.kind == "rounded_rect":
                radius = 0.08
            else:
                radius = 0.0
            obj = K.add_box(
                slide,
                x,
                y,
                w,
                h,
                fill=fill,
                line_color=line,
                line_pt=shape.line_width_pt,
                dashed=shape.dashed,
                radius=radius,
                shadow=shape.shadow,
            )
        if shape.fill_alpha is not None and shape.fill is not None:
            K.set_solid_alpha(obj, shape.fill, int(round(shape.fill_alpha)))
        if shape.gradient:
            K.set_linear_gradient(
                obj,
                [(stop.position, stop.color) for stop in shape.gradient],
                angle_deg=shape.gradient_angle_deg,
            )
        if shape.text and shape.text.strip():
            _apply_shape_text(
                obj,
                shape.text,
                size_pt=shape.font_size_pt,
                color=shape.text_color,
                bold=shape.bold,
                align=shape.align,
                valign=shape.valign,
            )
        _name_shape(obj, ref)
        elements.append(_element_from_shape(ref, "shape", obj))

    for index, line_item in enumerate(page.lines):
        ref = _source_ref(line_item, f"p{page_index}.line[{index}]")
        x1, y1 = blueprint.point_in_inches(line_item.x1, line_item.y1)
        x2, y2 = blueprint.point_in_inches(line_item.x2, line_item.y2)
        obj = K.add_line_seg(
            slide,
            x1,
            y1,
            x2,
            y2,
            color=K.rgb(line_item.color),
            width_pt=line_item.width_pt,
            dashed=line_item.dashed,
        )
        _name_shape(obj, ref)
        elements.append(_element_from_shape(ref, "line", obj))

    for index, image in enumerate(page.images):
        ref = _source_ref(image, f"p{page_index}.image[{index}]")
        x, y, w, h = rect_in(image.rect)
        image_path = image_paths[(page_index, index)]
        if image.fit == "cover":
            obj = K.add_image_slot(
                slide,
                x,
                y,
                w,
                h,
                img_path=image_path,
                fit="cover",
                shape="rect",
                border_color=None,
                shadow=False,
            )
        else:
            obj = K.add_picture_fit(
                slide, image_path, x, y, w, h, fit=image.fit
            )
        _name_shape(obj, ref, alt=image.alt)
        elements.append(
            _element_from_shape(ref, "image", obj, native_editable=False)
        )

    for index, table in enumerate(page.tables):
        ref = _source_ref(table, f"p{page_index}.table[{index}]")
        x, y, w, h = rect_in(table.rect)
        obj = K.add_table_matrix(
            slide,
            x,
            y,
            w,
            h,
            table.headers,
            table.rows,
            col_ratios=table.col_ratios,
            header_fill=K.rgb(table.header_fill),
            stripe_fill=K.rgb(table.stripe_fill),
            font_size=table.font_size_pt,
            header_size=table.header_size_pt,
        )
        _name_shape(obj, ref)
        elements.append(_element_from_shape(ref, "table", obj))

    for index, block in enumerate(page.text_blocks):
        ref = _source_ref(block, f"p{page_index}.text[{index}]")
        x, y, w, h = rect_in(block.rect)
        obj = K.add_text(
            slide,
            x,
            y,
            w,
            h,
            block.text,
            size=block.font_size_pt,
            color=K.rgb(block.color),
            bold=block.bold,
            align=_map_align(block.align),
            valign=_map_valign(block.valign),
            line_sp=block.line_spacing,
            font_name=FONT_FAMILY,
        )
        _name_shape(obj, ref)
        elements.append(_element_from_shape(ref, "text", obj))

    if page.title is not None:
        title_ref = f"p{page_index}.title"
        title_box = page.effective_title_box(width_in, height_in, blueprint.units)
        x, y, w, h = rect_in(title_box)
        obj = K.add_text(
            slide,
            x,
            y,
            w,
            h,
            page.title,
            size=page.title_size_pt,
            color=K.rgb(page.title_color),
            bold=True,
            align=PP_ALIGN.LEFT,
            valign=MSO_ANCHOR.TOP,
            line_sp=1.1,
            font_name=FONT_FAMILY,
        )
        _name_shape(obj, title_ref)
        elements.append(_element_from_shape(title_ref, "text", obj))

    if page.subtitle is not None and page.subtitle.strip():
        subtitle_ref = f"p{page_index}.subtitle"
        subtitle_box = page.effective_subtitle_box(width_in, height_in, blueprint.units)
        x, y, w, h = rect_in(subtitle_box)
        obj = K.add_text(
            slide,
            x,
            y,
            w,
            h,
            page.subtitle,
            size=page.subtitle_size_pt,
            color=K.rgb(page.subtitle_color),
            bold=False,
            align=PP_ALIGN.LEFT,
            valign=MSO_ANCHOR.TOP,
            line_sp=1.15,
            font_name=FONT_FAMILY,
        )
        _name_shape(obj, subtitle_ref)
        elements.append(_element_from_shape(subtitle_ref, "text", obj))

    for index, chart in enumerate(page.charts):
        ref = _source_ref(chart, f"p{page_index}.chart[{index}]")
        bbox: tuple[float, float, float, float] | None = None
        if chart.rect is not None:
            bbox = _round_bbox(rect_in(chart.rect))
        note = f"skipped: {_CHART_SKIP_REASON}"
        elements.append(
            EditableElement(
                source_ref=ref,
                kind="chart",
                shape_name="",
                shape_type="skipped",
                native_editable=False,
                bbox_in=bbox,
                text_chars=0,
                note=note,
            )
        )
        skipped.append(
            {
                "slide_index": page_index,
                "source_ref": ref,
                "kind": "chart",
                "reason": _CHART_SKIP_REASON,
                "bbox_in": list(bbox) if bbox is not None else None,
            }
        )
        warnings.append(
            f"第{page_index}页：跳过不支持的图表元素 {ref}（{_CHART_SKIP_REASON}）"
        )

    if page.notes:
        notes_frame = slide.notes_slide.notes_text_frame
        notes_frame.text = page.notes
        for paragraph in notes_frame.paragraphs:
            for run in paragraph.runs:
                K.set_run_font(
                    run,
                    font_name=FONT_FAMILY,
                    size=_NOTES_FONT_SIZE_PT,
                    color=K.rgb(_NOTES_FONT_COLOR),
                    bold=False,
                )

    return (
        EditableMap(slide_index=page_index, elements=elements),
        skipped,
        warnings,
    )


def _render_deck(
    blueprint: NativeDeckBlueprint,
    image_paths: dict[tuple[int, int], Path],
    destination: Path,
) -> tuple[list[EditableMap], list[dict[str, Any]], list[str]]:
    K.set_default_font(FONT_FAMILY)
    prs = K.create_deck(float(blueprint.width_in), float(blueprint.height_in))
    maps: list[EditableMap] = []
    skipped: list[dict[str, Any]] = []
    warnings: list[str] = []
    for page_index, page in enumerate(blueprint.pages, start=1):
        slide = K.add_blank_slide(prs)
        try:
            page_map, page_skipped, page_warnings = _build_page(
                slide, blueprint, page, page_index, image_paths
            )
        except (OSError, UnidentifiedImageError) as exc:
            raise BlueprintValidationError(
                f"第{page_index}页图片或元素渲染失败：{exc}"
            ) from exc
        maps.append(page_map)
        skipped.extend(page_skipped)
        warnings.extend(page_warnings)
    for slide in prs.slides:
        for shape in slide.shapes:
            _strip_theme_style(shape)
    apply_theme_xml(prs, Theme())
    properties = prs.core_properties
    properties.title = blueprint.title
    properties.author = blueprint.author or "PPTForge"
    properties.last_modified_by = "PPTForge"
    properties.revision = 1
    properties.created = _CORE_FIXED_DATETIME
    properties.modified = _CORE_FIXED_DATETIME
    prs.save(str(destination))
    return maps, skipped, warnings


def _normalize_pptx_zip(path: Path) -> None:
    """Normalize zip member timestamps so identical blueprints are byte-stable."""
    temp_path = path.with_name(f".{path.name}.normalized")
    try:
        with (
            zipfile.ZipFile(path, "r") as source,
            zipfile.ZipFile(temp_path, "w") as target,
        ):
            for info in source.infolist():
                fixed = zipfile.ZipInfo(filename=info.filename, date_time=_ZIP_FIXED_DATETIME)
                fixed.compress_type = info.compress_type
                fixed.create_system = 0
                fixed.external_attr = 0o644 << 16
                fixed.internal_attr = 0
                fixed.comment = info.comment
                target.writestr(fixed, source.read(info.filename))
        os.replace(temp_path, path)
    except BaseException:
        if temp_path.exists():
            temp_path.unlink()
        raise


def _sha256_file(path: Path) -> str:
    digest = hashlib.sha256()
    with path.open("rb") as handle:
        for chunk in iter(lambda: handle.read(1024 * 1024), b""):
            digest.update(chunk)
    return digest.hexdigest()


def _package_stats(path: Path) -> tuple[int, int]:
    media_count = 0
    external_relationships = 0
    with zipfile.ZipFile(path) as archive:
        for info in archive.infolist():
            if info.filename.startswith("ppt/media/"):
                media_count += 1
            if info.filename.endswith(".rels"):
                text = archive.read(info.filename).decode("utf-8", "ignore")
                external_relationships += text.count('TargetMode="External"')
    return external_relationships, media_count


def _analyze_deck(
    prs: PptxPresentation, pptx_path: Path
) -> dict[str, Any]:
    slide_count = len(prs.slides)
    slide_width = float(prs.slide_width or 0)
    slide_height = float(prs.slide_height or 0)
    total_slide_area = slide_width * slide_height * max(1, slide_count)
    total_objects = 0
    native_objects = 0
    picture_count = 0
    picture_area = 0.0
    text_shape_count = 0
    table_count = 0
    editable_text_chars = 0
    notes_page_count = 0
    notes_chars = 0
    theme_style_refs = 0
    font_runs = 0
    missing_font_runs = 0

    for slide in prs.slides:
        for shape in slide.shapes:
            total_objects += 1
            is_picture = shape.shape_type == MSO_SHAPE_TYPE.PICTURE
            if is_picture:
                picture_count += 1
                if shape.width is not None and shape.height is not None:
                    picture_area += float(shape.width) * float(shape.height)
            else:
                native_objects += 1
            if getattr(shape, "has_table", False):
                table_count += 1
            if shape._element.findall(qn("p:style")):
                theme_style_refs += 1
            chars = _shape_text_chars(shape)
            if chars:
                editable_text_chars += chars
                if getattr(shape, "has_text_frame", False):
                    text_shape_count += 1
            for run in _iter_runs(shape):
                font_runs += 1
                if not _run_font_ok(run):
                    missing_font_runs += 1
        if slide.has_notes_slide:
            notes_frame = slide.notes_slide.notes_text_frame
            note_text = notes_frame.text.strip()
            if note_text:
                notes_page_count += 1
                notes_chars += len(note_text)
            for paragraph in notes_frame.paragraphs:
                for run in paragraph.runs:
                    font_runs += 1
                    if not _run_font_ok(run):
                        missing_font_runs += 1

    external_relationships, media_count = _package_stats(pptx_path)
    native_ratio = native_objects / total_objects if total_objects else 0.0
    picture_area_ratio = picture_area / total_slide_area if total_slide_area else 0.0
    return {
        "slide_count": slide_count,
        "total_object_count": total_objects,
        "native_object_count": native_objects,
        "native_object_ratio": round(native_ratio, 6),
        "text_shape_count": text_shape_count,
        "table_count": table_count,
        "editable_text_chars": editable_text_chars,
        "editable_text_ratio": 1.0,
        "picture_count": picture_count,
        "picture_area_ratio": round(picture_area_ratio, 6),
        "media_count": media_count,
        "notes_page_count": notes_page_count,
        "notes_chars": notes_chars,
        "theme_style_refs": theme_style_refs,
        "external_relationships": external_relationships,
        "font_runs": font_runs,
        "fonts_missing_ea_cs": missing_font_runs,
    }


def _missing_parents(directory: Path) -> list[Path]:
    missing: list[Path] = []
    current = directory
    while not current.exists():
        missing.append(current)
        if current.parent == current:
            break
        current = current.parent
    return missing


def _prepare_output_dir(output_dir: str | Path) -> Path:
    out = Path(output_dir)
    if out.name in ("", ".", "..") or out == Path(out.anchor):
        raise AdapterOutputError(f"非法输出目录：{output_dir!r}")
    if out.exists() or out.is_symlink():
        raise AdapterOutputError(f"输出目录已存在，拒绝覆盖：{out}")
    return out


def _normalize_blueprint(
    raw: Any,
    base_dir: str | Path | None,
    output_dir: Path,
) -> tuple[NativeDeckBlueprint, Path]:
    if isinstance(raw, NativeDeckBlueprint):
        blueprint = raw
        resolved_base = Path(base_dir) if base_dir is not None else output_dir.parent
    elif isinstance(raw, Mapping):
        blueprint = NativeDeckBlueprint.from_dict(dict(raw))
        resolved_base = Path(base_dir) if base_dir is not None else output_dir.parent
    elif isinstance(raw, (str, Path)):
        path = Path(raw)
        if not path.is_absolute() and not path.is_file() and base_dir is not None:
            candidate = Path(base_dir) / path
            if candidate.is_file():
                path = candidate
        blueprint = NativeDeckBlueprint.load(path)
        resolved_base = Path(base_dir) if base_dir is not None else path.parent
    else:
        raise AdapterInputError(
            f"不支持的 blueprint 类型：{type(raw).__name__}"
            "（期望 NativeDeckBlueprint/dict/JSON 路径）"
        )
    problems = blueprint.validate()
    if problems:
        raise BlueprintValidationError("Blueprint 校验失败：" + "；".join(problems))
    return blueprint, resolved_base


def _json_text(payload: Any) -> str:
    return json.dumps(payload, ensure_ascii=False, sort_keys=True, indent=2) + "\n"


class SlideForgeNativeAdapter:
    """Native PPTX adapter backed by vendored SlideForge ``pptx_kit``."""

    capabilities = AdapterCapabilities(
        name=ADAPTER_NAME,
        version=ADAPTER_VERSION,
        accepts=(DesignInputKind.NATIVE_BLUEPRINT,),
        outputs=("pptx", "editable_map", "assets", "report"),
        native_editability=NativeEditability.NATIVE,
        offline=True,
        requires_network_by_default=False,
        requires_node=False,
        requires_browser=False,
        requires_soffice=False,
        requires_docker=False,
        supports_pptx_template=False,
        supports_html_blueprint=False,
        supports_svg_blueprint=False,
        supported_elements=(
            "background",
            "title",
            "subtitle",
            "text",
            "shape",
            "line",
            "image",
            "table",
            "notes",
        ),
        unsupported_elements=("chart",),
    )
    licenses: tuple[LicenseInfo, ...] = (
        LicenseInfo(
            spdx=LICENSE_SPDX,
            license_file=str(_LICENSE_FILE),
            notice_file=str(_NOTICE_FILE),
            source_url=SOURCE_URL,
            pinned_commit=SOURCE_COMMIT,
            provenance_notes=(
                "受控 vendor 仅 scripts/pptx_kit.py；不含 render_pptx.py（PyMuPDF AGPL）、"
                "generate_components.py（外部图像 API）与任何品牌/模板资产；"
                "仅做 lint/typing 格式化与等价常量替换。"
            ),
            redistribution_ok=True,
        ),
    )
    dependencies: tuple[DependencySpec, ...] = (
        DependencySpec(
            name="python-pptx",
            version=">=1.0.0",
            kind="python",
            required=True,
            isolation="in_process",
            license="MIT",
            note="native PPTX package construction",
        ),
        DependencySpec(
            name="Pillow",
            version=">=12.1.0",
            kind="python",
            required=True,
            isolation="in_process",
            license="MIT-CMU",
            note="local image verification and fit/crop helpers",
        ),
        DependencySpec(
            name="SlideForge pptx_kit (vendored)",
            version=ENGINE_VERSION,
            kind="python",
            required=True,
            isolation="in_process",
            license="MIT",
            note="src/pptforge/adapters/_vendor/slideforge/pptx_kit.py",
        ),
    )

    @staticmethod
    def preflight() -> dict[str, Any]:
        problems: list[str] = []
        dependency_versions: dict[str, str] = {}
        try:
            import pptx as pptx_module

            dependency_versions["python-pptx"] = str(
                getattr(pptx_module, "__version__", "unknown")
            )
        except Exception as exc:  # pragma: no cover - defensive
            problems.append(f"python-pptx 不可用：{exc}")
        try:
            import PIL as pil_module

            dependency_versions["Pillow"] = str(
                getattr(pil_module, "__version__", "unknown")
            )
        except Exception as exc:  # pragma: no cover - defensive
            problems.append(f"Pillow 不可用：{exc}")
        if not _LICENSE_FILE.is_file():
            problems.append(f"缺少 vendored LICENSE：{_LICENSE_FILE}")
        if not _NOTICE_FILE.is_file():
            problems.append(f"缺少 vendored NOTICE：{_NOTICE_FILE}")
        if not hasattr(K, "create_deck"):
            problems.append("vendored pptx_kit 缺少 create_deck")
        return {
            "ok": not problems,
            "adapter": ADAPTER_NAME,
            "adapter_version": ADAPTER_VERSION,
            "engine": ENGINE_NAME,
            "engine_version": ENGINE_VERSION,
            "engine_license": LICENSE_SPDX,
            "source_url": SOURCE_URL,
            "source_commit": SOURCE_COMMIT,
            "python": platform.python_version(),
            "dependencies": dependency_versions,
            "font_family": FONT_FAMILY,
            "offline": True,
            "network_required": False,
            "problems": problems,
        }

    def build(
        self,
        blueprint: NativeDeckBlueprint | Mapping[str, Any] | str | Path,
        output_dir: str | Path,
        *,
        base_dir: str | Path | None = None,
        options: Mapping[str, Any] | None = None,
    ) -> AdapterOutput:
        started = time.monotonic()
        if base_dir is None and options is not None and options.get("base_dir") is not None:
            base_dir = Path(str(options["base_dir"]))
        out = _prepare_output_dir(output_dir)
        bp, resolved_base = _normalize_blueprint(blueprint, base_dir, out)
        problems = bp.validate()
        if problems:
            raise BlueprintValidationError("Blueprint 校验失败：" + "；".join(problems))
        image_paths = _resolve_and_check_images(bp, resolved_base)
        assets = _collect_assets(bp, image_paths)

        parent = out.parent
        missing_parents = _missing_parents(parent)
        try:
            parent.mkdir(parents=True, exist_ok=True)
        except OSError as exc:
            raise AdapterOutputError(f"无法创建输出父目录 {parent}：{exc}") from exc

        stage: Path | None = None
        committed = False
        try:
            stage = Path(tempfile.mkdtemp(prefix=f".{out.name}.stage-", dir=str(parent)))
            deck_stage = stage / "deck.pptx"
            editable_maps, skipped, warnings = _render_deck(
                bp, image_paths, deck_stage
            )
            _normalize_pptx_zip(deck_stage)
            deck_sha = _sha256_file(deck_stage)

            prs = Presentation(str(deck_stage))
            metrics = _analyze_deck(prs, deck_stage)
            static_report = run_gates(prs)
            ooxml_report = validate_pptx_package(deck_stage)
            semantic_issues: list[str] = []
            if metrics["fonts_missing_ea_cs"] > 0:
                semantic_issues.append(
                    f"字体不合规：{metrics['fonts_missing_ea_cs']}/{metrics['font_runs']} "
                    f"个 run 缺少 {FONT_FAMILY} latin/ea/cs"
                )
            if metrics["theme_style_refs"] > 0:
                semantic_issues.append(
                    f"<p:style> 未清零：{metrics['theme_style_refs']} 个形状仍引用主题样式"
                )
            if metrics["external_relationships"] > 0:
                semantic_issues.append(
                    f"存在外部关系：{metrics['external_relationships']} 个"
                )
            semantic_ok = not semantic_issues
            gate_results: dict[str, Any] = {
                "static": {
                    "ok": static_report.ok,
                    "issues": list(static_report.issues),
                },
                "ooxml": {
                    "ok": ooxml_report.ok,
                    "issues": list(ooxml_report.issues),
                },
                "semantic": {
                    "ok": semantic_ok,
                    "issues": semantic_issues,
                    "font_family": FONT_FAMILY,
                    "font_runs": metrics["font_runs"],
                    "fonts_missing_ea_cs": metrics["fonts_missing_ea_cs"],
                    "theme_style_refs": metrics["theme_style_refs"],
                    "external_relationships": metrics["external_relationships"],
                    "editable_text_ratio": metrics["editable_text_ratio"],
                    "native_object_ratio": metrics["native_object_ratio"],
                    "skipped_count": len(skipped),
                },
            }
            blocking = [
                *static_report.issues,
                *ooxml_report.issues,
                *semantic_issues,
            ]
            if blocking:
                raise AdapterQualityError(
                    "SlideForge 原生适配器输出未通过质量门", blocking
                )

            final_pptx = out / "deck.pptx"
            final_map = out / "editable_map.json"
            final_report = out / "report.json"
            editable_map_payload = {
                "schema_version": _EDMAP_SCHEMA_VERSION,
                "adapter": ADAPTER_NAME,
                "adapter_version": ADAPTER_VERSION,
                "slides": [item.to_dict() for item in editable_maps],
            }
            (stage / "editable_map.json").write_text(
                _json_text(editable_map_payload), encoding="utf-8"
            )

            elapsed = round(time.monotonic() - started, 4)
            report = AdapterReport(
                adapter=ADAPTER_NAME,
                adapter_version=ADAPTER_VERSION,
                engine=ENGINE_NAME,
                engine_version=ENGINE_VERSION,
                engine_license=LICENSE_SPDX,
                engine_source_commit=SOURCE_COMMIT,
                elapsed_s=elapsed,
                slide_count=metrics["slide_count"],
                native_object_ratio=metrics["native_object_ratio"],
                native_object_count=metrics["native_object_count"],
                total_object_count=metrics["total_object_count"],
                editable_text_ratio=metrics["editable_text_ratio"],
                editable_text_chars=metrics["editable_text_chars"],
                text_shape_count=metrics["text_shape_count"],
                table_count=metrics["table_count"],
                picture_count=metrics["picture_count"],
                picture_area_ratio=metrics["picture_area_ratio"],
                media_count=metrics["media_count"],
                notes_page_count=metrics["notes_page_count"],
                notes_chars=metrics["notes_chars"],
                theme_style_refs=metrics["theme_style_refs"],
                external_relationships=metrics["external_relationships"],
                font_family=FONT_FAMILY,
                font_runs=metrics["font_runs"],
                fonts_missing_ea_cs=metrics["fonts_missing_ea_cs"],
                fonts_compliant=metrics["fonts_missing_ea_cs"] == 0,
                skipped=list(skipped),
                output_path=str(final_pptx),
                output_sha256=deck_sha,
                editable_map_path=str(final_map),
                report_path=str(final_report),
                gate_results=gate_results,
                fallback_used=None,
                warnings=list(warnings),
                error=None,
            )
            (stage / "report.json").write_text(
                _json_text(report.to_dict()), encoding="utf-8"
            )
            if out.exists() or out.is_symlink():
                raise AdapterOutputError(f"输出目录在构建期间被创建，拒绝覆盖：{out}")
            os.rename(stage, out)
            stage = None
            committed = True
        finally:
            if stage is not None and stage.exists():
                shutil.rmtree(stage, ignore_errors=True)
            if not committed:
                for directory in missing_parents:
                    try:
                        directory.rmdir()
                    except OSError:
                        break
        return AdapterOutput(
            pptx_path=out / "deck.pptx",
            editable_map_path=out / "editable_map.json",
            editable_map=editable_maps,
            assets=assets,
            report=report,
            success=True,
            report_path=out / "report.json",
        )

    def convert(self, request: AdapterInput) -> AdapterOutput:
        if not isinstance(request, AdapterInput):
            raise AdapterInputError(
                f"convert() 需要 AdapterInput，收到 {type(request).__name__}"
            )
        if request.kind not in (
            DesignInputKind.NATIVE_BLUEPRINT,
            DesignInputKind.CONTENT_IR,
        ):
            raise AdapterInputError(
                "SlideForgeNativeAdapter 仅支持 kind=native_blueprint（或携带 "
                f"NativeDeckBlueprint 的 content_ir），收到 {request.kind.value!r}；"
                "HTML/IR 请先转换为 NativeDeckBlueprint"
            )
        raw_blueprint = (
            request.blueprint if request.blueprint is not None else request.content_ir
        )
        if raw_blueprint is None:
            raise AdapterInputError(
                "AdapterInput 缺少 blueprint（或 content_ir 中的 NativeDeckBlueprint）"
            )
        options = dict(request.options or {})
        base_dir_value = options.get("base_dir")
        base_dir = (
            Path(base_dir_value)
            if base_dir_value is not None
            else Path(request.work_dir)
        )
        target = request.output_dir
        if target is None and options.get("output_dir") is not None:
            target = Path(str(options["output_dir"]))
        if target is None:
            work = Path(request.work_dir)
            if work.exists():
                if not work.is_dir():
                    raise AdapterOutputError(f"work_dir 不是目录：{work}")
                target = work / "slideforge_native"
            else:
                target = work
        return self.build(raw_blueprint, target, base_dir=base_dir)

    def cleanup(self, request: AdapterInput, output: AdapterOutput) -> None:
        """No-op: the adapter keeps no scratch state and never deletes delivered output."""
        del request, output


def build_from_blueprint(
    blueprint: NativeDeckBlueprint | Mapping[str, Any] | str | Path,
    output_dir: str | Path,
    *,
    base_dir: str | Path | None = None,
    options: Mapping[str, Any] | None = None,
) -> AdapterOutput:
    """Build a native deck atomically from a blueprint (module-level convenience)."""
    return SlideForgeNativeAdapter().build(
        blueprint, output_dir, base_dir=base_dir, options=options
    )
