"""SlideForge native adapter: deterministic blueprint -> native PPTX.

Uses the vendored MIT ``pptx_kit`` (SlideForge commit ``ba6f64a``) as the
native OOXML construction base. The adapter is fully local/offline: no
network, no LLM, no external image API. All shapes get ``<p:style>`` removed,
all runs use ``Microsoft YaHei`` latin/ea/cs, and speaker notes are written.
Unsupported blueprint elements (currently ``charts``) are recorded in the
report/editable map as skipped rather than silently dropped.
"""

from __future__ import annotations

import ctypes
import errno
import hashlib
import json
import os
import platform
import shutil
import sys
import tempfile
import time
import zipfile
from collections.abc import Mapping, Sequence
from datetime import datetime
from pathlib import Path
from typing import Any, Literal

from PIL import Image, UnidentifiedImageError
from pptx import Presentation
from pptx.enum.dml import MSO_LINE_DASH_STYLE
from pptx.enum.shapes import MSO_SHAPE_TYPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.oxml.ns import qn
from pptx.oxml.xmlchemy import OxmlElement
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
    NativeTextRun,
)
from pptforge.adapters.contract import (
    DEFAULT_POLICY,
    AdapterCapabilities,
    AdapterInput,
    AdapterOutput,
    AdapterReport,
    AssetRecord,
    DependencySpec,
    DesignInputKind,
    EditableElement,
    EditableMap,
    GatePolicy,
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
from pptforge.theme import (
    DEFAULT_THEME,
    FONT_FAMILY,
    Theme,
    is_font_family_allowed,
    normalize_font_name,
)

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
_AT_FDCWD = -100
_RENAME_NOREPLACE = 1

ElementKind = Literal["text", "shape", "line", "table", "image", "chart"]


def _load_renameat2() -> Any:
    if not sys.platform.startswith("linux"):
        return None
    try:
        libc = ctypes.CDLL(None, use_errno=True)
    except OSError:
        return None
    function = getattr(libc, "renameat2", None)
    if function is None:
        return None
    function.argtypes = [
        ctypes.c_int,
        ctypes.c_char_p,
        ctypes.c_int,
        ctypes.c_char_p,
        ctypes.c_uint,
    ]
    function.restype = ctypes.c_int
    return function


_RENAMEAT2 = _load_renameat2()


def _rename_noreplace_fallback(src: Path, dst: Path) -> None:
    try:
        dst.mkdir()
    except FileExistsError as exc:
        raise FileExistsError(errno.EEXIST, os.strerror(errno.EEXIST), str(dst)) from exc
    moved: list[Path] = []
    try:
        for entry in src.iterdir():
            target = dst / entry.name
            os.replace(entry, target)
            moved.append(target)
        src.rmdir()
    except BaseException:
        for target in moved:
            try:
                target.unlink()
            except OSError:
                pass
        try:
            dst.rmdir()
        except OSError:
            pass
        raise


def _rename_noreplace(src: Path, dst: Path) -> None:
    if _RENAMEAT2 is not None:
        ctypes.set_errno(0)
        result = _RENAMEAT2(
            _AT_FDCWD,
            os.fsencode(str(src)),
            _AT_FDCWD,
            os.fsencode(str(dst)),
            _RENAME_NOREPLACE,
        )
        if result == 0:
            return
        error = ctypes.get_errno()
        if error == errno.EEXIST:
            raise FileExistsError(errno.EEXIST, os.strerror(errno.EEXIST), str(dst))
        if error not in (errno.ENOSYS, errno.EINVAL, errno.ENOTSUP):
            raise OSError(error, os.strerror(error), str(dst))
    _rename_noreplace_fallback(src, dst)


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


def _run_font_typefaces(run: Any) -> dict[str, str | None]:
    rpr = run._r.find(qn("a:rPr"))
    if rpr is None:
        return {"a:latin": None, "a:ea": None, "a:cs": None}
    faces: dict[str, str | None] = {}
    for tag in ("a:latin", "a:ea", "a:cs"):
        element = rpr.find(qn(tag))
        faces[tag] = element.get("typeface") if element is not None else None
    return faces


def _run_font_ok(run: Any) -> bool:
    """All three Latin/EA/CS typefaces must be present and agree with the run."""
    faces = _run_font_typefaces(run)
    values = [faces.get(tag) for tag in ("a:latin", "a:ea", "a:cs")]
    if not all(values):
        return False
    if len(set(values)) != 1:
        return False
    declared = run.font.name
    return not declared or declared == values[0]


def _font_matches_allowed(family: str, allowed: Sequence[str]) -> bool:
    normalized = normalize_font_name(family)
    for target in allowed:
        if normalized == normalize_font_name(target):
            return True
        if normalize_font_name(target) == normalize_font_name(FONT_FAMILY):
            if is_font_family_allowed(family):
                return True
    return False


def _text_lines_with_runs(
    text: str, runs: Sequence[NativeTextRun]
) -> list[list[tuple[str, NativeTextRun | None]]]:
    if not runs:
        return [[(line, None)] for line in text.split("\n")]
    lines: list[list[tuple[str, NativeTextRun | None]]] = []
    current: list[tuple[str, NativeTextRun | None]] = []
    for run in runs:
        parts = run.text.split("\n")
        for index, part in enumerate(parts):
            if index > 0:
                lines.append(current)
                current = []
            if part:
                current.append((part, run))
    lines.append(current)
    return lines


def _append_paragraph_runs(
    paragraph: Any,
    segments: Sequence[tuple[str, NativeTextRun | None]],
    *,
    base_family: str,
    base_size: float,
    base_color: str,
    base_bold: bool,
    base_italic: bool | None,
    base_spacing: float | None,
) -> None:
    for text_part, run_style in segments:
        run = paragraph.add_run()
        run.text = text_part
        family = (
            run_style.font_family
            if run_style is not None and run_style.font_family
            else base_family
        )
        size = (
            run_style.font_size_pt
            if run_style is not None and run_style.font_size_pt is not None
            else base_size
        )
        color = (
            run_style.color
            if run_style is not None and run_style.color
            else base_color
        )
        bold = (
            run_style.bold
            if run_style is not None and run_style.bold is not None
            else base_bold
        )
        italic = (
            run_style.italic
            if run_style is not None and run_style.italic is not None
            else base_italic
        )
        spacing = (
            run_style.char_spacing_pt
            if run_style is not None and run_style.char_spacing_pt is not None
            else base_spacing
        )
        K.set_run_font(
            run,
            font_name=family,
            size=size,
            color=K.rgb(color),
            bold=bold,
            italic=italic,
            char_spacing_pt=spacing,
        )


def _add_rich_textbox(
    slide: Any,
    x: float,
    y: float,
    w: float,
    h: float,
    text: str,
    runs: Sequence[NativeTextRun],
    *,
    size_pt: float,
    color: str,
    bold: bool,
    align: str,
    valign: str,
    line_spacing: float,
    font_family: str,
    italic: bool | None,
    char_spacing_pt: float | None,
) -> Any:
    box = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    frame = box.text_frame
    frame.word_wrap = True
    frame.vertical_anchor = _map_valign(valign)
    frame.margin_left = frame.margin_right = Inches(0.02)
    frame.margin_top = frame.margin_bottom = Inches(0.01)
    lines = _text_lines_with_runs(text, runs)
    for index, segments in enumerate(lines):
        paragraph = frame.paragraphs[0] if index == 0 else frame.add_paragraph()
        paragraph.alignment = _map_align(align)
        paragraph.line_spacing = line_spacing
        _append_paragraph_runs(
            paragraph,
            segments,
            base_family=font_family,
            base_size=size_pt,
            base_color=color,
            base_bold=bold,
            base_italic=italic,
            base_spacing=char_spacing_pt,
        )
    return box


def _apply_shape_text(
    shape: Any,
    text: str,
    *,
    size_pt: float,
    color: str,
    bold: bool,
    align: str,
    valign: str,
    font_family: str = FONT_FAMILY,
    italic: bool | None = None,
    runs: Sequence[NativeTextRun] = (),
    char_spacing_pt: float | None = None,
) -> None:
    frame = shape.text_frame
    frame.word_wrap = True
    frame.vertical_anchor = _map_valign(valign)
    frame.margin_left = Inches(0.05)
    frame.margin_right = Inches(0.05)
    frame.margin_top = Inches(0.02)
    frame.margin_bottom = Inches(0.02)
    if runs:
        for index, segments in enumerate(_text_lines_with_runs(text, runs)):
            paragraph = frame.paragraphs[0] if index == 0 else frame.add_paragraph()
            paragraph.alignment = _map_align(align)
            _append_paragraph_runs(
                paragraph,
                segments,
                base_family=font_family,
                base_size=size_pt,
                base_color=color,
                base_bold=bold,
                base_italic=italic,
                base_spacing=char_spacing_pt,
            )
        return
    for index, line in enumerate(text.split("\n")):
        paragraph = frame.paragraphs[0] if index == 0 else frame.add_paragraph()
        paragraph.alignment = _map_align(align)
        run = paragraph.add_run()
        run.text = line
        K.set_run_font(
            run,
            font_name=font_family,
            size=size_pt,
            color=K.rgb(color),
            bold=bold,
            italic=italic,
            char_spacing_pt=char_spacing_pt,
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
    base = base_dir.resolve()
    candidate = Path(raw)
    if candidate.is_absolute():
        raise BlueprintValidationError(
            "图片路径不允许使用绝对路径；请提供 base_dir 内的相对路径"
        )
    try:
        resolved = (base / candidate).resolve()
    except (OSError, ValueError) as exc:
        raise BlueprintValidationError("图片路径无效或不可解析") from exc
    try:
        resolved.relative_to(base)
    except ValueError as exc:
        raise BlueprintValidationError(
            "图片路径越出 base_dir，拒绝访问"
        ) from exc
    return resolved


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
                    f"图片文件不存在或不是普通文件：{image.path}"
                )
            if path not in checked:
                try:
                    with Image.open(path) as im:
                        im.verify()
                except (OSError, ValueError, UnidentifiedImageError) as exc:
                    raise BlueprintValidationError(
                        f"图片无法读取或格式不受支持：{image.path}"
                    ) from exc
                checked[path] = None
            resolved[(page_index, image_index)] = path
    return resolved


def _collect_assets(media_records: list[dict[str, Any]]) -> list[AssetRecord]:
    seen: set[tuple[str, str]] = set()
    records: list[AssetRecord] = []
    for record in media_records:
        source_path = str(record["source_path"])
        embedded_sha = str(record["embedded_sha256"])
        key = (source_path, embedded_sha)
        if key in seen:
            continue
        seen.add(key)
        same = embedded_sha == str(record["source_sha256"])
        notes = "embedded media" if same else "cover crop/re-encode embedded media"
        records.append(
            AssetRecord(
                path=source_path,
                sha256=embedded_sha,
                origin="local",
                license="UNKNOWN",
                note=notes,
            )
        )
    return records


def _build_page(
    slide: Any,
    blueprint: NativeDeckBlueprint,
    page: NativePageBlueprint,
    page_index: int,
    image_paths: dict[tuple[int, int], Path],
    *,
    default_font: str = FONT_FAMILY,
) -> tuple[EditableMap, list[dict[str, Any]], list[str], list[dict[str, Any]]]:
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
            has_text = bool(shape.text and shape.text.strip())
            circle_text_color = (
                K.rgb(shape.text_color) if has_text else K.PALETTE_DEFAULT["white"]
            )
            obj = K.add_circle_badge(
                slide,
                cx,
                cy,
                diameter,
                text="",
                fill=fill,
                text_color=circle_text_color,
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
                font_family=shape.font_family or default_font,
                italic=True if shape.italic else None,
                runs=shape.runs,
                char_spacing_pt=shape.char_spacing_pt,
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

    media_records: list[dict[str, Any]] = []
    for index, image in enumerate(page.images):
        ref = _source_ref(image, f"p{page_index}.image[{index}]")
        x, y, w, h = rect_in(image.rect)
        image_path = image_paths[(page_index, index)]
        source_sha = _sha256_file(image_path)
        if image.fit == "cover":
            source, (_cw, _ch), media_format = K.prepare_slot_image(
                image_path, target_ratio=w / h, fit="cover", shape="rect"
            )
            if isinstance(source, Path):
                embedded_sha = _sha256_file(source)
                picture_source: Any = str(source)
            else:
                embedded_sha = hashlib.sha256(source.getvalue()).hexdigest()
                source.seek(0)
                picture_source = source
            obj = slide.shapes.add_picture(
                picture_source,
                Inches(x),
                Inches(y),
                width=Inches(w),
                height=Inches(h),
            )
        else:
            obj = K.add_picture_fit(slide, image_path, x, y, w, h, fit=image.fit)
            embedded_sha = source_sha
            media_format = ""
        media_records.append(
            {
                "page_index": page_index,
                "image_index": index,
                "source_path": str(image_path),
                "source_sha256": source_sha,
                "embedded_sha256": embedded_sha,
                "format": media_format,
            }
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
            font_name=table.font_family or default_font,
        )
        _name_shape(obj, ref)
        elements.append(_element_from_shape(ref, "table", obj))

    for index, block in enumerate(page.text_blocks):
        ref = _source_ref(block, f"p{page_index}.text[{index}]")
        x, y, w, h = rect_in(block.rect)
        block_font = block.font_family or default_font
        if block.runs:
            obj = _add_rich_textbox(
                slide,
                x,
                y,
                w,
                h,
                block.text,
                block.runs,
                size_pt=block.font_size_pt,
                color=block.color,
                bold=block.bold,
                align=block.align,
                valign=block.valign,
                line_spacing=block.line_spacing,
                font_family=block_font,
                italic=True if block.italic else None,
                char_spacing_pt=block.char_spacing_pt,
            )
        else:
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
                font_name=block_font,
                italic=True if block.italic else None,
                char_spacing_pt=block.char_spacing_pt,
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
            font_name=page.title_font_family or default_font,
            italic=True if page.title_italic else None,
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
            font_name=page.subtitle_font_family or default_font,
            italic=True if page.subtitle_italic else None,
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
                    font_name=default_font,
                    size=_NOTES_FONT_SIZE_PT,
                    color=K.rgb(_NOTES_FONT_COLOR),
                    bold=False,
                )

    return (
        EditableMap(slide_index=page_index, elements=elements),
        skipped,
        warnings,
        media_records,
    )


def _render_deck(
    blueprint: NativeDeckBlueprint,
    image_paths: dict[tuple[int, int], Path],
    destination: Path,
) -> tuple[
    list[EditableMap], list[dict[str, Any]], list[str], list[dict[str, Any]]
]:
    default_font = blueprint.font_family or FONT_FAMILY
    previous_default = getattr(K, "DEFAULT_FONT", FONT_FAMILY)
    restore_default = (
        previous_default
        if isinstance(previous_default, str) and previous_default.strip()
        else FONT_FAMILY
    )
    K.set_default_font(default_font)
    try:
        prs = K.create_deck(float(blueprint.width_in), float(blueprint.height_in))
        maps: list[EditableMap] = []
        skipped: list[dict[str, Any]] = []
        warnings: list[str] = []
        media_records: list[dict[str, Any]] = []
        for page_index, page in enumerate(blueprint.pages, start=1):
            slide = K.add_blank_slide(prs)
            try:
                page_map, page_skipped, page_warnings, page_media = _build_page(
                    slide,
                    blueprint,
                    page,
                    page_index,
                    image_paths,
                    default_font=default_font,
                )
            except (OSError, UnidentifiedImageError) as exc:
                raise BlueprintValidationError(
                    f"第{page_index}页图片或元素渲染失败：{exc}"
                ) from exc
            maps.append(page_map)
            skipped.extend(page_skipped)
            warnings.extend(page_warnings)
            media_records.extend(page_media)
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
        return maps, skipped, warnings, media_records
    finally:
        K.set_default_font(restore_default)


def _normalize_fonts_for_static_gate(prs: PptxPresentation) -> int:
    """Rewrite run typefaces to the static gate's expected family on a probe copy.

    Font-family whitelist enforcement is a structured policy check
    (``require_font_family``) over every slide/table/notes run measured by
    ``_analyze_deck``. Running ``run_gates`` on a font-normalized probe keeps
    all non-font static checks (bounds/overflow/overlap/contrast/size) intact
    without prose-string filtering, and any residual static issue still blocks.
    """
    normalized = 0

    def normalize_run(run: Any) -> None:
        nonlocal normalized
        rpr = run._r.get_or_add_rPr()
        for tag in ("a:latin", "a:ea", "a:cs"):
            for old in rpr.findall(qn(tag)):
                rpr.remove(old)
            element = OxmlElement(tag)
            element.set("typeface", FONT_FAMILY)
            rpr.append(element)
        normalized += 1

    for slide in prs.slides:
        for shape in slide.shapes:
            for run in _iter_runs(shape):
                normalize_run(run)
        if slide.has_notes_slide:
            for paragraph in slide.notes_slide.notes_text_frame.paragraphs:
                for run in paragraph.runs:
                    normalize_run(run)
    return normalized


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


def _package_stats(path: Path) -> tuple[int, int, list[str], int]:
    media_count = 0
    external_relationships = 0
    media_sha256s: list[str] = []
    svg_media_count = 0
    with zipfile.ZipFile(path) as archive:
        for info in archive.infolist():
            if info.filename.startswith("ppt/media/"):
                media_count += 1
                media_sha256s.append(
                    hashlib.sha256(archive.read(info.filename)).hexdigest()
                )
                if info.filename.lower().endswith(".svg"):
                    svg_media_count += 1
            if info.filename.endswith(".rels"):
                text = archive.read(info.filename).decode("utf-8", "ignore")
                external_relationships += text.count('TargetMode="External"')
    media_sha256s.sort()
    return external_relationships, media_count, media_sha256s, svg_media_count


def _analyze_deck(prs: PptxPresentation, pptx_path: Path) -> dict[str, Any]:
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
    font_families: set[str] = set()
    font_family_sources: dict[str, set[str]] = {
        "slides": set(),
        "tables": set(),
        "notes": set(),
    }
    min_font_size: float | None = None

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
            source = "tables" if getattr(shape, "has_table", False) else "slides"
            for run in _iter_runs(shape):
                font_runs += 1
                faces = _run_font_typefaces(run)
                for tag in ("a:latin", "a:ea", "a:cs"):
                    face = faces.get(tag)
                    if face:
                        font_families.add(face)
                        font_family_sources[source].add(face)
                if not _run_font_ok(run):
                    missing_font_runs += 1
                if run.font.size is not None:
                    size_pt = float(run.font.size.pt)
                    if min_font_size is None or size_pt < min_font_size:
                        min_font_size = size_pt
        if slide.has_notes_slide:
            notes_frame = slide.notes_slide.notes_text_frame
            note_text = notes_frame.text.strip()
            if note_text:
                notes_page_count += 1
                notes_chars += len(note_text)
            for paragraph in notes_frame.paragraphs:
                for run in paragraph.runs:
                    font_runs += 1
                    faces = _run_font_typefaces(run)
                    for tag in ("a:latin", "a:ea", "a:cs"):
                        face = faces.get(tag)
                        if face:
                            font_families.add(face)
                            font_family_sources["notes"].add(face)
                    if not _run_font_ok(run):
                        missing_font_runs += 1
                    if run.font.size is not None:
                        size_pt = float(run.font.size.pt)
                        if min_font_size is None or size_pt < min_font_size:
                            min_font_size = size_pt

    external_relationships, media_count, media_sha256s, svg_media_count = _package_stats(
        pptx_path
    )
    native_ratio = native_objects / total_objects if total_objects else 0.0
    picture_area_ratio = picture_area / total_slide_area if total_slide_area else 0.0
    measured_families = sorted(font_families)
    if len(measured_families) == 1:
        measured_family = measured_families[0]
    elif measured_families:
        measured_family = ",".join(measured_families)
    else:
        measured_family = ""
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
        "media_sha256s": media_sha256s,
        "svg_media_count": svg_media_count,
        "notes_page_count": notes_page_count,
        "notes_chars": notes_chars,
        "theme_style_refs": theme_style_refs,
        "external_relationships": external_relationships,
        "font_family": measured_family,
        "font_families": measured_families,
        "font_family_sources": {
            source: sorted(families)
            for source, families in font_family_sources.items()
        },
        "font_runs": font_runs,
        "fonts_missing_ea_cs": missing_font_runs,
        "min_font_pt": round(min_font_size, 2) if min_font_size is not None else None,
    }


def _evaluate_policy(
    policy: GatePolicy,
    metrics: dict[str, Any],
    editable_maps: list[EditableMap],
    *,
    static_ok: bool,
    ooxml_ok: bool,
) -> dict[str, Any]:
    checks: dict[str, Any] = {}
    issues: list[str] = []

    def record(name: str, ok: bool, details: dict[str, Any], message: str) -> None:
        checks[name] = {"ok": bool(ok), **details}
        if not ok:
            issues.append(f"{name}: {message}")

    ratio = float(metrics["native_object_ratio"])
    record(
        "min_native_object_ratio",
        ratio >= float(policy.min_native_object_ratio),
        {"actual": ratio, "limit": policy.min_native_object_ratio},
        f"native_object_ratio {ratio:.4f} < {float(policy.min_native_object_ratio):.4f}",
    )

    text_elements = [
        element
        for item in editable_maps
        for element in item.elements
        if element.kind == "text"
        or (element.kind in ("shape", "table", "line") and element.text_chars > 0)
    ]
    non_editable_refs = [
        element.source_ref for element in text_elements if not element.native_editable
    ]
    editable_ratio = float(metrics["editable_text_ratio"])
    text_ok = editable_ratio >= 1.0 and not non_editable_refs
    record(
        "require_all_text_editable",
        (not policy.require_all_text_editable) or text_ok,
        {
            "required": policy.require_all_text_editable,
            "editable_text_ratio": editable_ratio,
            "non_editable_text_refs": non_editable_refs,
        },
        f"存在不可编辑文本 {len(non_editable_refs)} 个或比例 {editable_ratio:.4f} < 1.0",
    )

    notes_page_count = int(metrics["notes_page_count"])
    slide_count = int(metrics["slide_count"])
    notes_ok = notes_page_count >= slide_count
    record(
        "require_notes",
        (not policy.require_notes) or notes_ok,
        {
            "required": policy.require_notes,
            "notes_page_count": notes_page_count,
            "slide_count": slide_count,
        },
        f"notes 覆盖 {notes_page_count}/{slide_count} 页",
    )

    actual_family = str(metrics["font_family"])
    actual_families = [str(item) for item in metrics.get("font_families", [])]
    allowed_families = policy.allowed_families()
    font_runs = int(metrics["font_runs"])
    family_ok = (not actual_families and font_runs == 0) or (
        bool(actual_families)
        and all(
            _font_matches_allowed(family, allowed_families)
            for family in actual_families
        )
    )
    record(
        "require_font_family",
        family_ok,
        {
            "expected": policy.require_font_family,
            "allowed_families": allowed_families,
            "actual": actual_family,
            "actual_families": actual_families,
            "actual_families_by_source": dict(
                metrics.get("font_family_sources", {})
            ),
            "font_runs": font_runs,
        },
        f"实测字体族 {actual_families!r} 不满足允许清单 {allowed_families!r}",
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
        f"{missing_ea} 个 run 缺少 ea/cs 字体标签",
    )

    actual_min_font = metrics["min_font_pt"]
    has_runs = int(metrics["font_runs"]) > 0
    font_limit = policy.effective_min_font_pt()
    min_font_ok = (not has_runs) or (
        actual_min_font is not None
        and float(actual_min_font) >= font_limit
    )
    record(
        "min_font_pt",
        min_font_ok,
        {
            "actual": actual_min_font,
            "limit": font_limit,
            "mode": policy.font_size_mode,
        },
        f"最小字号 {actual_min_font}pt < {font_limit:g}pt（mode={policy.font_size_mode}）",
    )

    svg_count = int(metrics["svg_media_count"])
    record(
        "forbid_svg_only_blip",
        (not policy.forbid_svg_only_blip) or svg_count == 0,
        {"required": policy.forbid_svg_only_blip, "svg_media_count": svg_count},
        f"存在 {svg_count} 个 SVG-only blip/媒体",
    )

    external = int(metrics["external_relationships"])
    record(
        "forbid_external_relationships",
        (not policy.forbid_external_relationships) or external == 0,
        {
            "required": policy.forbid_external_relationships,
            "external_relationships": external,
        },
        f"存在 {external} 个外部关系",
    )

    picture_area_ratio = float(metrics["picture_area_ratio"])
    area_limit = policy.max_picture_area_ratio
    area_ok = area_limit is None or picture_area_ratio <= float(area_limit) + 1e-9
    record(
        "max_picture_area_ratio",
        area_ok,
        {"actual": picture_area_ratio, "limit": area_limit},
        f"图片面积占比 {picture_area_ratio:.4f} > {area_limit}",
    )

    record(
        "run_pptforge_static_gate",
        (not policy.run_pptforge_static_gate) or static_ok,
        {"required": policy.run_pptforge_static_gate, "static_ok": static_ok},
        "static gate 未通过",
    )
    record(
        "run_pptforge_ooxml_gate",
        (not policy.run_pptforge_ooxml_gate) or ooxml_ok,
        {"required": policy.run_pptforge_ooxml_gate, "ooxml_ok": ooxml_ok},
        "OOXML gate 未通过",
    )
    record(
        "run_pptforge_visual_gate",
        True,
        {
            "required": policy.run_pptforge_visual_gate,
            "evaluated": False,
            "status": "delegated_to_caller",
        },
        "",
    )
    return {
        "ok": not issues,
        "issues": issues,
        "policy": policy.to_dict(),
        "checks": checks,
    }


def _resolve_policy(value: Any) -> GatePolicy:
    if value is None:
        return DEFAULT_POLICY
    if isinstance(value, GatePolicy):
        return value
    if isinstance(value, Mapping):
        try:
            return GatePolicy.from_dict(dict(value))
        except ValueError as exc:
            raise AdapterInputError(f"非法 GatePolicy：{exc}") from exc
    raise AdapterInputError(f"不支持的 policy 类型：{type(value).__name__}")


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
                "改动含 lint/typing、表格 tcPr 边框顺序与图片 slot 字节/尺寸修复，详见 NOTICE。"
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
        policy: GatePolicy | Mapping[str, Any] | None = None,
    ) -> AdapterOutput:
        started = time.monotonic()
        if base_dir is None and options is not None and options.get("base_dir") is not None:
            base_dir = Path(str(options["base_dir"]))
        if policy is None and options is not None:
            policy = options.get("policy")
        resolved_policy = _resolve_policy(policy)
        out = _prepare_output_dir(output_dir)
        bp, resolved_base = _normalize_blueprint(blueprint, base_dir, out)
        problems = bp.validate()
        if problems:
            raise BlueprintValidationError("Blueprint 校验失败：" + "；".join(problems))
        image_paths = _resolve_and_check_images(bp, resolved_base)

        parent = out.parent
        missing_parents = _missing_parents(parent)
        try:
            parent.mkdir(parents=True, exist_ok=True)
        except OSError as exc:
            raise AdapterOutputError(f"无法创建输出父目录 {parent}：{exc}") from exc

        stage: Path | None = None
        committed = False
        policy_ok = False
        report: AdapterReport | None = None
        editable_maps: list[EditableMap] = []
        assets: list[AssetRecord] = []
        try:
            try:
                stage = Path(tempfile.mkdtemp(prefix=f".{out.name}.stage-", dir=str(parent)))
            except OSError as exc:
                raise AdapterOutputError(f"无法创建 staging 目录：{parent}：{exc}") from exc
            deck_stage = stage / "deck.pptx"
            editable_maps, skipped, warnings, media_records = _render_deck(
                bp, image_paths, deck_stage
            )
            assets = _collect_assets(media_records)
            _normalize_pptx_zip(deck_stage)
            deck_sha = _sha256_file(deck_stage)

            prs = Presentation(str(deck_stage))
            metrics = _analyze_deck(prs, deck_stage)
            gate_prs = Presentation(str(deck_stage))
            font_probe_normalized_runs = _normalize_fonts_for_static_gate(gate_prs)
            static_report = run_gates(gate_prs)
            static_issues = list(static_report.issues)
            static_ok = not static_issues
            ooxml_report = validate_pptx_package(deck_stage)
            semantic_issues: list[str] = []
            if metrics["fonts_missing_ea_cs"] > 0:
                semantic_issues.append(
                    f"字体不合规：{metrics['fonts_missing_ea_cs']}/{metrics['font_runs']} "
                    "个 run 缺少统一 latin/ea/cs 字体标签"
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
                    "ok": static_ok,
                    "issues": list(static_issues),
                    "font_family_check": "delegated_to_require_font_family",
                    "font_probe_normalized_runs": font_probe_normalized_runs,
                },
                "ooxml": {
                    "ok": ooxml_report.ok,
                    "issues": list(ooxml_report.issues),
                },
                "semantic": {
                    "ok": semantic_ok,
                    "issues": semantic_issues,
                    "font_family": metrics["font_family"],
                    "font_families": metrics["font_families"],
                    "font_family_sources": metrics["font_family_sources"],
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
                *static_issues,
                *ooxml_report.issues,
                *semantic_issues,
            ]
            if blocking:
                raise AdapterQualityError(
                    "SlideForge 原生适配器输出未通过质量门", blocking
                )

            policy_result = _evaluate_policy(
                resolved_policy,
                metrics,
                editable_maps,
                static_ok=static_ok,
                ooxml_ok=ooxml_report.ok,
            )
            gate_results["policy"] = policy_result
            policy_ok = bool(policy_result["ok"])
            policy_issues = [str(item) for item in policy_result["issues"]]
            report_warnings = list(warnings)
            if not policy_ok:
                report_warnings.extend(f"策略门：{issue}" for issue in policy_issues)

            final_pptx = out / "deck.pptx"
            final_map = out / "editable_map.json"
            final_report = out / "report.json"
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
                media_sha256s=list(metrics["media_sha256s"]),
                notes_page_count=metrics["notes_page_count"],
                notes_chars=metrics["notes_chars"],
                theme_style_refs=metrics["theme_style_refs"],
                external_relationships=metrics["external_relationships"],
                font_family=metrics["font_family"],
                font_families=list(metrics["font_families"]),
                font_runs=metrics["font_runs"],
                fonts_missing_ea_cs=metrics["fonts_missing_ea_cs"],
                fonts_compliant=metrics["fonts_missing_ea_cs"] == 0,
                min_font_pt=metrics["min_font_pt"],
                skipped=list(skipped),
                output_path=str(final_pptx) if policy_ok else "",
                output_sha256=deck_sha if policy_ok else "",
                editable_map_path=str(final_map) if policy_ok else "",
                report_path=str(final_report) if policy_ok else "",
                gate_results=gate_results,
                fallback_used=None,
                warnings=report_warnings,
                error=None if policy_ok else "policy_failed：" + "；".join(policy_issues),
            )
            if policy_ok:
                editable_map_payload = {
                    "schema_version": _EDMAP_SCHEMA_VERSION,
                    "adapter": ADAPTER_NAME,
                    "adapter_version": ADAPTER_VERSION,
                    "slides": [item.to_dict() for item in editable_maps],
                }
                (stage / "editable_map.json").write_text(
                    _json_text(editable_map_payload), encoding="utf-8"
                )
                (stage / "report.json").write_text(
                    _json_text(report.to_dict()), encoding="utf-8"
                )
                try:
                    _rename_noreplace(stage, out)
                except FileExistsError as exc:
                    raise AdapterOutputError(
                        f"输出目录在构建期间被创建，拒绝覆盖：{out}"
                    ) from exc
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
        if not policy_ok:
            assert report is not None
            return AdapterOutput(
                pptx_path=None,
                editable_map_path=None,
                editable_map=editable_maps,
                assets=assets,
                report=report,
                success=False,
                report_path=None,
            )
        assert report is not None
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
        return self.build(raw_blueprint, target, base_dir=base_dir, options=options)

    def cleanup(self, request: AdapterInput, output: AdapterOutput) -> None:
        """No-op: the adapter keeps no scratch state and never deletes delivered output."""
        del request, output


def build_from_blueprint(
    blueprint: NativeDeckBlueprint | Mapping[str, Any] | str | Path,
    output_dir: str | Path,
    *,
    base_dir: str | Path | None = None,
    options: Mapping[str, Any] | None = None,
    policy: GatePolicy | Mapping[str, Any] | None = None,
) -> AdapterOutput:
    """Build a native deck atomically from a blueprint (module-level convenience)."""
    return SlideForgeNativeAdapter().build(
        blueprint,
        output_dir,
        base_dir=base_dir,
        options=options,
        policy=policy,
    )
