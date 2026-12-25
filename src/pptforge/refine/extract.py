"""Extract auditable ContentIR from an existing PPTX without modifying it."""

from __future__ import annotations

import colorsys
import hashlib
import math
import re
import zipfile
from pathlib import Path
from typing import Any

from pptx import Presentation
from pptx.enum.dml import MSO_FILL_TYPE
from pptx.enum.shapes import MSO_SHAPE, MSO_SHAPE_TYPE
from pptx.oxml import etree as oxml_etree
from pptx.oxml.ns import qn
from pptx.presentation import Presentation as PptxPresentation

from pptforge.gates.background import (
    BG_ABSENT,
    BG_SOLID,
    BG_SOLID_REF,
    p_bg_state,
)
from pptforge.refine.ir import (
    _ALIGNMENTS,
    _TEXT_ANCHORS,
    ChartSeriesData,
    ContentIR,
    MediaAsset,
    SourceElement,
    SourceSlide,
    TableCellStyle,
    TextParagraph,
    TextRun,
    _theme_style_problem,
)

_EMU_PER_INCH = 914400
_ALLOWED_COLOR_TRANSFORMS = {"tint", "shade", "lumMod", "lumOff", "satMod"}
_HEX_COLOR_RE = re.compile(r"^[0-9A-Fa-f]{6}$")
_SCHEME_COLOR_ALIASES = {
    "tx1": "dk1",
    "bg1": "lt1",
    "tx2": "dk2",
    "bg2": "lt2",
    "dk1": "tx1",
    "lt1": "bg1",
    "dk2": "tx2",
    "lt2": "bg2",
}


def _local_name(tag: str) -> str:
    return tag.rsplit("}", 1)[-1]


def _rgb_tuple(hex_color: str) -> tuple[float, float, float]:
    return (
        int(hex_color[0:2], 16) / 255.0,
        int(hex_color[2:4], 16) / 255.0,
        int(hex_color[4:6], 16) / 255.0,
    )


def _rgb_hex(rgb: tuple[float, ...]) -> str:
    return "".join(f"{max(0, min(255, round(channel * 255))):02X}" for channel in rgb)


def _apply_color_transform(
    hex_color: str, tag: str, value: float
) -> str:
    rgb = _rgb_tuple(hex_color)
    if tag == "tint":
        factor = max(0.0, value / 100000.0)
        return _rgb_hex(tuple(channel * factor + (1.0 - factor) for channel in rgb))
    if tag == "shade":
        factor = max(0.0, value / 100000.0)
        return _rgb_hex(tuple(channel * factor for channel in rgb))
    hue, lightness, saturation = colorsys.rgb_to_hls(*rgb)
    if tag == "lumMod":
        lightness = max(0.0, min(1.0, lightness * value / 100000.0))
    elif tag == "lumOff":
        lightness = max(0.0, min(1.0, lightness + value / 100000.0))
    elif tag == "satMod":
        saturation = max(0.0, min(1.0, saturation * value / 100000.0))
    return _rgb_hex(colorsys.hls_to_rgb(hue, lightness, saturation))


def _parse_color_xml(
    color_el, theme_colors: dict[str, str]
) -> tuple[str | None, str | None]:
    """Resolve an explicit DrawingML color element to sRGB hex.

    Supports srgbClr/schemeClr/sysClr plus a deterministic subset of color
    transforms. Alpha transparency and unknown color models remain explicitly
    unsupported instead of being silently dropped.
    """
    tag = _local_name(color_el.tag)
    if tag == "srgbClr":
        raw = (color_el.get("val") or "").strip()
        base: str | None = (
            raw.upper() if _HEX_COLOR_RE.fullmatch(raw) else None
        )
        if base is None:
            return None, "颜色缺少合法 sRGB 值"
    elif tag == "schemeClr":
        key = (color_el.get("val") or "").strip()
        candidates = [key]
        alias = _SCHEME_COLOR_ALIASES.get(key)
        if alias:
            candidates.append(alias)
        base = next(
            (
                candidate_color
                for candidate in candidates
                if (candidate_color := theme_colors.get(candidate)) is not None
            ),
            None,
        )
        if base is None:
            return None, f"主题色无法解析：{key!r}"
        if not _HEX_COLOR_RE.fullmatch(base):
            return None, f"主题色值非法：{key!r}"
    elif tag == "sysClr":
        raw = (color_el.get("lastClr") or "").strip()
        base = raw.upper() if _HEX_COLOR_RE.fullmatch(raw) else None
        if base is None:
            return None, "系统色缺少 lastClr，暂不支持无损重建"
    else:
        return None, f"颜色类型暂不支持无损重建：{tag}"
    color = base
    for child in color_el:
        child_name = _local_name(child.tag)
        if child_name == "alpha":
            return None, "透明度等颜色效果暂不支持无损重建"
        if child_name not in _ALLOWED_COLOR_TRANSFORMS:
            return None, f"颜色变换暂不支持无损重建：{child_name}"
        raw_value = child.get("val")
        try:
            value = float(raw_value) if raw_value is not None else None
        except ValueError:
            value = None
        if value is None or not math.isfinite(value):
            return None, f"颜色变换 {child_name} 缺少合法数值"
        try:
            color = _apply_color_transform(color, child_name, value)
        except ValueError:
            return None, f"颜色值非法，无法应用变换：{child_name}"
    return color, None


def _fallback_run_rgb(run) -> str | None:
    try:
        rgb = run.font.color.rgb
        if rgb is not None:
            return str(rgb).upper()
    except Exception:
        return None
    return None


def _run_color_result(
    run, theme_colors: dict[str, str]
) -> tuple[str | None, str | None]:
    rPr = run._r.find(qn("a:rPr"))
    if rPr is not None:
        solid = rPr.find(qn("a:solidFill"))
        if solid is not None and len(solid) == 1:
            value, reason = _parse_color_xml(solid[0], theme_colors)
            if reason is None and value is not None:
                return value, None
            return _fallback_run_rgb(run), reason
    return _fallback_run_rgb(run), None


def _run_color_hex(run, theme_colors: dict[str, str]) -> str | None:
    return _run_color_result(run, theme_colors)[0]


def _sha256_bytes(data: bytes) -> str:
    return hashlib.sha256(data).hexdigest()


def _inches(value) -> float | None:
    if value is None:
        return None
    return round(float(value) / _EMU_PER_INCH, 4)


_Transform = tuple[float, float, float, float]


def _bbox(shape, transform: _Transform | None = None) -> dict[str, Any]:
    left = getattr(shape, "left", None)
    top = getattr(shape, "top", None)
    width = getattr(shape, "width", None)
    height = getattr(shape, "height", None)
    if (
        transform is not None
        and left is not None
        and top is not None
        and width is not None
        and height is not None
    ):
        sx, tx, sy, ty = transform
        left = sx * float(left) + tx
        top = sy * float(top) + ty
        width = sx * float(width)
        height = sy * float(height)
    return {
        "left_in": _inches(left),
        "top_in": _inches(top),
        "width_in": _inches(width),
        "height_in": _inches(height),
    }


def _group_child_transform(
    shape, parent: _Transform | None
) -> _Transform:
    base = parent or (1.0, 0.0, 1.0, 0.0)
    try:
        xfrm = shape._element.grpSpPr.xfrm
        off_x = float(xfrm.off.x)
        off_y = float(xfrm.off.y)
        ext_cx = float(xfrm.ext.cx)
        ext_cy = float(xfrm.ext.cy)
        ch_x = float(xfrm.chOff.x)
        ch_y = float(xfrm.chOff.y)
        ch_cx = float(xfrm.chExt.cx)
        ch_cy = float(xfrm.chExt.cy)
    except Exception:
        return base
    if ch_cx <= 0 or ch_cy <= 0:
        return base
    scale_x = ext_cx / ch_cx
    scale_y = ext_cy / ch_cy
    psx, ptx, psy, pty = base
    return (
        psx * scale_x,
        psx * (off_x - ch_x * scale_x) + ptx,
        psy * scale_y,
        psy * (off_y - ch_y * scale_y) + pty,
    )


def _paragraph_meta(
    para,
    theme_colors: dict[str, str] | None = None,
    format_issues: list[str] | None = None,
) -> dict[str, Any]:
    pPr = para._p.pPr
    if pPr is None:
        return {}
    colors = theme_colors or {}
    meta: dict[str, Any] = {}
    issues = format_issues if format_issues is not None else []

    def note_issue(message: str) -> None:
        if format_issues is not None:
            issues.append(message)
    alignment = pPr.get("algn")
    if alignment in _ALIGNMENTS:
        meta["alignment"] = alignment
    for attr, field_name in (
        ("marL", "left_indent_in"),
        ("indent", "hanging_indent_in"),
    ):
        raw = pPr.get(attr)
        if raw is None:
            continue
        try:
            value = float(raw) / _EMU_PER_INCH
        except ValueError:
            continue
        if math.isfinite(value):
            meta[field_name] = round(value, 6)
    bullet_none = pPr.find(qn("a:buNone"))
    bullet_auto = pPr.find(qn("a:buAutoNum"))
    bullet_char = pPr.find(qn("a:buChar"))
    bullet_mode_count = sum(
        1
        for present in (
            bullet_none is not None,
            bullet_auto is not None,
            bullet_char is not None,
        )
        if present
    )
    if bullet_mode_count > 1:
        note_issue("项目符号模式冲突，按 buNone/buAutoNum/buChar 优先级保留")
    if bullet_none is not None:
        meta["bullet_none"] = True
    elif bullet_auto is not None:
        auto_type = bullet_auto.get("type")
        if auto_type:
            meta["bullet_auto_num_type"] = auto_type
        else:
            meta["bullet_auto_num_type"] = "arabicPeriod"
            note_issue("项目符号编号类型缺失，按 arabicPeriod 近似")
        start_raw = bullet_auto.get("start")
        if start_raw is not None:
            try:
                start_value = int(start_raw)
            except ValueError:
                start_value = 0
            if start_value >= 1:
                meta["bullet_auto_num_start"] = start_value
            else:
                note_issue("项目符号起始编号非法，未保留")
    elif bullet_char is not None:
        char_value = bullet_char.get("char")
        if char_value:
            meta["bullet_char"] = char_value
        else:
            note_issue("项目符号字符缺失，未保留")
    bullet_font = None if bullet_none is not None else pPr.find(qn("a:buFont"))
    if bullet_font is not None:
        font_value = bullet_font.get("typeface")
        if font_value:
            meta["bullet_font"] = font_value
        else:
            note_issue("项目符号字体缺失，未保留")
    bullet_size = (
        None if bullet_none is not None else pPr.find(qn("a:buSzPct"))
    )
    if bullet_size is not None:
        raw = bullet_size.get("val")
        try:
            bullet_pct = float(raw) / 1000.0 if raw is not None else 0.0
        except ValueError:
            bullet_pct = 0.0
        if math.isfinite(bullet_pct) and bullet_pct > 0:
            meta["bullet_size_pct"] = round(bullet_pct, 2)
        else:
            note_issue("项目符号大小非法，未保留")
    bullet_color = (
        None if bullet_none is not None else pPr.find(qn("a:buClr"))
    )
    if bullet_color is not None:
        if len(bullet_color) == 1:
            color_hex, reason = _parse_color_xml(bullet_color[0], colors)
            if reason is None and color_hex:
                meta["bullet_color_hex"] = color_hex
            else:
                note_issue(
                    f"项目符号颜色未保留：{reason or '颜色无法解析'}"
                )
        else:
            note_issue("项目符号颜色结构无法重建，未保留")
    ln_spc = pPr.find(qn("a:lnSpc"))
    if ln_spc is not None:
        pct = ln_spc.find(qn("a:spcPct"))
        if pct is not None:
            raw = pct.get("val")
            try:
                spacing_pct = float(raw) / 1000.0 if raw is not None else None
            except ValueError:
                spacing_pct = None
            if (
                spacing_pct is not None
                and math.isfinite(spacing_pct)
                and spacing_pct > 0
            ):
                meta["line_spacing_pct"] = round(spacing_pct, 2)
        else:
            pts = ln_spc.find(qn("a:spcPts"))
            if pts is not None:
                raw = pts.get("val")
                try:
                    spacing_pt = float(raw) / 100.0 if raw is not None else None
                except ValueError:
                    spacing_pt = None
                if (
                    spacing_pt is not None
                    and math.isfinite(spacing_pt)
                    and spacing_pt > 0
                ):
                    meta["line_spacing_pt"] = round(spacing_pt, 2)
    for field_name, tag in (
        ("space_before_pt", "a:spcBef"),
        ("space_after_pt", "a:spcAft"),
    ):
        spacing = pPr.find(qn(tag))
        if spacing is None:
            continue
        pts = spacing.find(qn("a:spcPts"))
        if pts is not None:
            raw = pts.get("val")
            try:
                spacing_pt = float(raw) / 100.0 if raw is not None else None
            except ValueError:
                spacing_pt = None
            if (
                spacing_pt is not None
                and math.isfinite(spacing_pt)
                and spacing_pt >= 0
            ):
                meta[field_name] = round(spacing_pt, 2)
            continue
        pct = spacing.find(qn("a:spcPct"))
        if pct is not None:
            raw = pct.get("val")
            try:
                spacing_pct = float(raw) / 1000.0 if raw is not None else None
            except ValueError:
                spacing_pct = None
            if (
                spacing_pct is not None
                and math.isfinite(spacing_pct)
                and spacing_pct >= 0
            ):
                pct_field = field_name.replace("_pt", "_pct")
                meta[pct_field] = round(spacing_pct, 2)
    return meta


def _extract_paragraphs(
    text_frame,
    theme_colors: dict[str, str] | None = None,
    *,
    preserve_formatting: bool = False,
    format_issues: list[str] | None = None,
) -> list[TextParagraph]:
    paragraphs: list[TextParagraph] = []
    colors = theme_colors or {}
    for para in text_frame.paragraphs:
        runs: list[TextRun] = []
        for run in para.runs:
            if preserve_formatting:
                color_hex, color_reason = _run_color_result(run, colors)
                if color_reason and format_issues is not None:
                    format_issues.append(f"文本颜色近似重建：{color_reason}")
            else:
                legacy_color: str | None = None
                try:
                    rgb = run.font.color.rgb
                    if rgb is not None:
                        legacy_color = str(rgb)
                except Exception:
                    legacy_color = None
                color_hex = legacy_color
            size_pt: float | None = None
            if run.font.size is not None:
                size_pt = round(float(run.font.size.pt), 2)
            runs.append(
                TextRun(
                    text=run.text,
                    bold=run.font.bold,
                    italic=run.font.italic,
                    font_name=run.font.name,
                    size_pt=size_pt,
                    color_hex=color_hex,
                )
            )
        if preserve_formatting:
            paragraphs.append(
                TextParagraph(
                    text=para.text,
                    runs=runs,
                    level=int(para.level),
                    **_paragraph_meta(para, colors, format_issues),
                )
            )
        else:
            paragraphs.append(
                TextParagraph(text=para.text, runs=runs, level=int(para.level))
            )
    return paragraphs


def _text_body_meta(shape) -> dict[str, Any]:
    try:
        tx_body = shape._element.txBody
        if tx_body is None:
            return {}
        body_pr = tx_body.bodyPr
    except Exception:
        return {}
    meta: dict[str, Any] = {}
    anchor = body_pr.get("anchor")
    if anchor in _TEXT_ANCHORS:
        meta["text_anchor"] = anchor
    for field_name, attr in (
        ("text_margin_left_in", "lIns"),
        ("text_margin_right_in", "rIns"),
        ("text_margin_top_in", "tIns"),
        ("text_margin_bottom_in", "bIns"),
    ):
        raw = body_pr.get(attr)
        if raw is None:
            continue
        try:
            value = float(raw) / _EMU_PER_INCH
        except ValueError:
            continue
        if math.isfinite(value):
            meta[field_name] = round(value, 6)
    return meta


def _extract_table(shape) -> list[list[str]]:
    table = shape.table
    rows: list[list[str]] = []
    for row_idx in range(len(table.rows)):
        row: list[str] = []
        for col_idx in range(len(table.columns)):
            cell = table.cell(row_idx, col_idx)
            row.append("" if cell.is_spanned else cell.text)
        rows.append(row)
    return rows


def _table_cell_styles(
    shape, theme_colors: dict[str, str] | None = None
) -> list[list[TableCellStyle]]:
    colors = theme_colors or {}
    table = shape.table
    styles: list[list[TableCellStyle]] = []
    for row_idx in range(len(table.rows)):
        row_styles: list[TableCellStyle] = []
        for col_idx in range(len(table.columns)):
            cell = table.cell(row_idx, col_idx)
            style = TableCellStyle()
            tc = cell._tc
            tc_pr = tc.find(qn("a:tcPr"))
            if tc_pr is not None:
                solid = tc_pr.find(qn("a:solidFill"))
                if solid is not None and len(solid) == 1:
                    fill_hex, reason = _parse_color_xml(solid[0], colors)
                    if reason is None and fill_hex:
                        style.fill_hex = fill_hex.upper()
            frame = cell.text_frame
            paras = list(frame.paragraphs)
            if paras:
                para = paras[0]
                p_pr = para._p.pPr
                if p_pr is not None:
                    alignment = p_pr.get("algn")
                    if alignment in _ALIGNMENTS:
                        style.alignment = alignment
                runs = list(para.runs)
                if runs:
                    run = runs[0]
                    style.font_name = run.font.name
                    if run.font.size is not None:
                        style.font_size_pt = round(float(run.font.size.pt), 2)
                    style.bold = run.font.bold
                    style.italic = run.font.italic
                    color_hex, _reason = _run_color_result(run, colors)
                    if color_hex:
                        style.color_hex = color_hex.upper()
            row_styles.append(style)
        styles.append(row_styles)
    return styles


def _table_meta(shape) -> dict[str, Any]:
    table = shape.table
    col_widths = [
        round(float(column.width) / _EMU_PER_INCH, 4) for column in table.columns
    ]
    row_heights = [
        round(float(row.height) / _EMU_PER_INCH, 4) for row in table.rows
    ]
    merged: list[list[int]] = []
    for row_idx in range(len(table.rows)):
        for col_idx in range(len(table.columns)):
            cell = table.cell(row_idx, col_idx)
            if cell.is_merge_origin and (cell.span_height > 1 or cell.span_width > 1):
                merged.append(
                    [row_idx, col_idx, int(cell.span_height), int(cell.span_width)]
                )
    tbl_pr = table._tbl.tblPr
    style_id: str | None = None
    flags: dict[str, bool] = {
        attr: False
        for attr in (
            "firstRow",
            "bandRow",
            "firstCol",
            "lastCol",
            "bandCol",
            "lastRow",
            "rtl",
        )
    }
    if tbl_pr is not None:
        style_el = tbl_pr.find(qn("a:tableStyleId"))
        if style_el is not None and style_el.text and style_el.text.strip():
            style_id = style_el.text.strip()
        for attr in list(flags):
            raw = (tbl_pr.get(attr) or "").strip().lower()
            flags[attr] = raw in ("1", "true", "on")
    return {
        "table_col_widths_in": col_widths,
        "table_row_heights_in": row_heights,
        "table_merged_cells": merged,
        "table_style_id": style_id,
        "table_style_flags": flags,
    }


def _chart_title(chart) -> str | None:
    try:
        if chart.has_title and chart.chart_title is not None:
            text = str(chart.chart_title.text_frame.text).strip()
            return text or None
    except Exception:
        return None
    return None


def _extract_chart(shape) -> dict:
    chart = shape.chart
    chart_type = str(chart.chart_type)
    categories: list[str] = []
    series: list[ChartSeriesData] = []
    try:
        plots = list(chart.plots)
        if plots:
            categories = [str(category) for category in plots[0].categories]
    except Exception:
        categories = []
    for chart_series in chart.series:
        try:
            label = str(chart_series.name)
        except Exception:
            label = ""
        try:
            values = [float(value) for value in chart_series.values]
        except Exception:
            values = []
        series.append(ChartSeriesData(label=label, values=values))
    chart_font_name: str | None = None
    chart_font_size_pt: float | None = None
    try:
        tx_pr = chart._chartSpace.find(qn("c:txPr"))
        if tx_pr is not None:
            def_rpr = tx_pr.find(".//" + qn("a:defRPr"))
            if def_rpr is not None:
                raw_sz = def_rpr.get("sz")
                if raw_sz is not None:
                    try:
                        parsed = float(raw_sz) / 100.0
                    except ValueError:
                        parsed = 0.0
                    if math.isfinite(parsed) and parsed > 0:
                        chart_font_size_pt = round(parsed, 2)
                latin = def_rpr.find(qn("a:latin"))
                if latin is not None:
                    typeface = latin.get("typeface")
                    if typeface and typeface.strip():
                        chart_font_name = typeface.strip()
    except Exception:
        pass
    if chart_font_name is None:
        try:
            chart_font_name = chart.font.name
        except Exception:
            chart_font_name = None
    if chart_font_size_pt is None:
        try:
            size = chart.font.size
            if size is not None:
                chart_font_size_pt = round(float(size.pt), 2)
        except Exception:
            chart_font_size_pt = None
    return {
        "chart_type": chart_type,
        "chart_title": _chart_title(chart),
        "chart_categories": categories,
        "chart_series": series,
        "chart_font_name": chart_font_name,
        "chart_font_size_pt": chart_font_size_pt,
    }


def _media_index(source: Path) -> list[MediaAsset]:
    assets: list[MediaAsset] = []
    with zipfile.ZipFile(source) as zf:
        for name in sorted(zf.namelist()):
            if not name.startswith("ppt/media/"):
                continue
            data = zf.read(name)
            assets.append(
                MediaAsset(
                    part_name=name,
                    sha256=_sha256_bytes(data),
                    size_bytes=len(data),
                )
            )
    return assets


def _picture_media(shape, media_by_hash: dict[str, MediaAsset]) -> dict:
    media_part: str | None = None
    media_sha: str | None = None
    alt_text: str | None = None
    try:
        nv_pr = shape._element.nvPicPr.cNvPr
        alt_text = nv_pr.get("descr") or nv_pr.get("title") or None
    except Exception:
        alt_text = None
    try:
        blob = shape.image.blob
        media_sha = _sha256_bytes(blob)
        asset = media_by_hash.get(media_sha)
        if asset is not None:
            media_part = asset.part_name
    except Exception:
        media_sha = None
    rotation_deg = 0.0
    try:
        rotation_deg = round(float(shape.rotation or 0.0), 2)
    except Exception:
        rotation_deg = 0.0
    if not math.isfinite(rotation_deg):
        rotation_deg = 0.0

    def crop_value(attr: str) -> float:
        try:
            value = float(getattr(shape, attr) or 0.0)
        except (TypeError, ValueError):
            return 0.0
        if not math.isfinite(value):
            return 0.0
        return round(max(-1.0, min(1.0, value)), 4)

    return {
        "media_part": media_part,
        "media_sha256": media_sha,
        "alt_text": alt_text,
        "crop_left": crop_value("crop_left"),
        "crop_right": crop_value("crop_right"),
        "crop_top": crop_value("crop_top"),
        "crop_bottom": crop_value("crop_bottom"),
        "rotation_deg": rotation_deg,
    }


def _autoshape_fill(shape) -> tuple[str | None, str | None]:
    try:
        fill_type = shape.fill.type
    except Exception as exc:
        return None, f"AUTO_SHAPE 填充无法读取：{exc}"
    if fill_type in (None, MSO_FILL_TYPE.BACKGROUND):
        return None, None
    if fill_type != MSO_FILL_TYPE.SOLID:
        return None, f"AUTO_SHAPE 填充类型暂不支持无损重建：{fill_type}"
    solid = shape._element.spPr.find(qn("a:solidFill"))
    if solid is None or len(solid) != 1:
        return None, "AUTO_SHAPE 实色填充结构无法无损重建"
    color = solid[0]
    if color.tag != qn("a:srgbClr") or len(color) > 0:
        return None, "AUTO_SHAPE 填充使用主题色/透明度等效果，暂不支持无损重建"
    value = color.get("val")
    if not value:
        return None, "AUTO_SHAPE 实色填充缺少色值"
    return value.upper(), None


def _autoshape_line(shape) -> tuple[str | None, float | None, str | None]:
    try:
        line_type = shape.line.fill.type
    except Exception as exc:
        return None, None, f"AUTO_SHAPE 线条无法读取：{exc}"
    ln = shape._element.spPr.find(qn("a:ln"))
    if ln is not None:
        for attr in ln.attrib:
            if attr != "w":
                return None, None, f"AUTO_SHAPE 线条属性暂不支持无损重建：{attr}"
        solid_count = 0
        nofill_count = 0
        for child in ln:
            if child.tag == qn("a:solidFill"):
                solid_count += 1
            elif child.tag == qn("a:noFill"):
                nofill_count += 1
            elif child.tag in (qn("a:headEnd"), qn("a:tailEnd")):
                if child.get("type") not in (None, "none"):
                    return None, None, "AUTO_SHAPE 线条箭头暂不支持无损重建"
            elif child.tag == qn("a:prstDash"):
                if child.get("val") not in (None, "solid"):
                    return None, None, "AUTO_SHAPE 线条虚线暂不支持无损重建"
            else:
                return None, None, "AUTO_SHAPE 线条属性暂不支持无损重建"
        if solid_count > 1 or (solid_count and nofill_count):
            return None, None, "AUTO_SHAPE 线条结构无法无损重建"
    if line_type in (None, MSO_FILL_TYPE.BACKGROUND):
        return None, None, None
    if line_type != MSO_FILL_TYPE.SOLID:
        return None, None, f"AUTO_SHAPE 线条类型暂不支持无损重建：{line_type}"
    if ln is None:
        return None, None, "AUTO_SHAPE 线条结构缺失"
    solid = ln.find(qn("a:solidFill"))
    if solid is None or len(solid) != 1:
        return None, None, "AUTO_SHAPE 线条实色结构无法无损重建"
    color = solid[0]
    if color.tag != qn("a:srgbClr") or len(color) > 0:
        return None, None, "AUTO_SHAPE 线条颜色使用主题色/透明度等效果，暂不支持无损重建"
    value = color.get("val")
    if not value:
        return None, None, "AUTO_SHAPE 线条缺少色值"
    width_pt: float | None = None
    try:
        if shape.line.width is not None:
            candidate = round(float(shape.line.width.pt), 2)
            if candidate > 0:
                width_pt = candidate
    except Exception as exc:
        return None, None, f"AUTO_SHAPE 线条宽度无法读取：{exc}"
    if width_pt is None:
        return None, None, "AUTO_SHAPE 线条宽度缺失或为 0，暂不支持无损重建"
    return value.upper(), width_pt, None


def _autoshape_fill_theme(
    shape, theme_colors: dict[str, str], has_style: bool
) -> tuple[str | None, bool, str | None]:
    spPr = shape._element.spPr
    solid = spPr.find(qn("a:solidFill"))
    nofill = spPr.find(qn("a:noFill"))
    if solid is not None and nofill is not None:
        return None, False, "AUTO_SHAPE 填充结构冲突"
    if solid is not None:
        if len(solid) != 1:
            return None, False, "AUTO_SHAPE 实色填充结构无法无损重建"
        color, reason = _parse_color_xml(solid[0], theme_colors)
        if reason:
            return None, False, f"AUTO_SHAPE 填充{reason}"
        return color, False, None
    if nofill is not None:
        return None, False, None
    if has_style:
        return None, True, None
    return None, False, None


def _autoshape_line_theme(
    shape, theme_colors: dict[str, str], has_style: bool
) -> tuple[str | None, float | None, bool, str | None]:
    spPr = shape._element.spPr
    ln = spPr.find(qn("a:ln"))
    if ln is None:
        if has_style:
            return None, None, True, None
        return None, None, False, None
    for attr in ln.attrib:
        if attr != "w":
            return None, None, False, f"AUTO_SHAPE 线条属性暂不支持无损重建：{attr}"
    solid_count = 0
    nofill_count = 0
    for child in ln:
        if child.tag == qn("a:solidFill"):
            solid_count += 1
        elif child.tag == qn("a:noFill"):
            nofill_count += 1
        elif child.tag in (qn("a:headEnd"), qn("a:tailEnd")):
            if child.get("type") not in (None, "none"):
                return None, None, False, "AUTO_SHAPE 线条箭头暂不支持无损重建"
        elif child.tag == qn("a:prstDash"):
            if child.get("val") not in (None, "solid"):
                return None, None, False, "AUTO_SHAPE 线条虚线暂不支持无损重建"
        else:
            return None, None, False, "AUTO_SHAPE 线条属性暂不支持无损重建"
    if solid_count > 1 or (solid_count and nofill_count):
        return None, None, False, "AUTO_SHAPE 线条结构无法无损重建"
    if nofill_count:
        return None, None, False, None
    if solid_count == 0:
        return None, None, False, "AUTO_SHAPE 线条结构缺失"
    solid = ln.find(qn("a:solidFill"))
    if solid is None or len(solid) != 1:
        return None, None, False, "AUTO_SHAPE 线条实色结构无法无损重建"
    color, reason = _parse_color_xml(solid[0], theme_colors)
    if reason:
        return None, None, False, f"AUTO_SHAPE 线条{reason}"
    width_pt: float | None = None
    try:
        if shape.line.width is not None:
            candidate = round(float(shape.line.width.pt), 2)
            if candidate > 0:
                width_pt = candidate
    except Exception as exc:
        return None, None, False, f"AUTO_SHAPE 线条宽度无法读取：{exc}"
    if width_pt is None:
        return None, None, False, "AUTO_SHAPE 线条宽度缺失或为 0，暂不支持无损重建"
    return color, width_pt, False, None


def _autoshape_fallback(
    shape,
    base: dict[str, Any],
    reason: str,
    theme_colors: dict[str, str] | None = None,
    *,
    preserve_formatting: bool = False,
) -> SourceElement:
    """Unsupported decoration: keep shape text (old text fallback) + explicit note."""
    try:
        has_text = bool(
            getattr(shape, "has_text_frame", False) and shape.text_frame.text.strip()
        )
    except Exception:
        has_text = False
    if has_text:
        issues: list[str] = []
        try:
            paragraphs = _extract_paragraphs(
                shape.text_frame,
                theme_colors,
                preserve_formatting=preserve_formatting,
                format_issues=issues if preserve_formatting else None,
            )
        except Exception:
            paragraphs = []
        if paragraphs:
            note = f"AUTO_SHAPE 装饰未保留：{reason}"
            if issues:
                note = f"{note}；" + "；".join(dict.fromkeys(issues))
            return SourceElement(
                kind="text",
                paragraphs=paragraphs,
                degradation_note=note,
                **base,
            )
    return SourceElement(kind="other", unsupported_reason=reason, **base)


def _extract_autoshape(
    shape,
    base: dict[str, Any],
    *,
    preserve_theme_shapes: bool = False,
    theme_colors: dict[str, str] | None = None,
) -> SourceElement:
    element = shape._element
    style_el = element.find(qn("p:style"))
    has_style = style_el is not None
    colors = theme_colors or {}

    def fallback(reason: str) -> SourceElement:
        return _autoshape_fallback(
            shape,
            base,
            reason,
            colors,
            preserve_formatting=preserve_theme_shapes,
        )

    if has_style and not preserve_theme_shapes:
        return fallback("AUTO_SHAPE 依赖主题样式引用（p:style），暂不支持无损重建")
    style_xml: str | None = None
    if style_el is not None:
        candidate_xml = oxml_etree.tostring(style_el, encoding="unicode")
        style_problem = _theme_style_problem(candidate_xml)
        if style_problem:
            return fallback(f"AUTO_SHAPE 主题样式引用无法安全保留：{style_problem}")
        style_xml = candidate_xml
    try:
        auto_name = shape.auto_shape_type.name
    except Exception as exc:
        return fallback(f"AUTO_SHAPE 类型无法识别：{exc}")
    if not hasattr(MSO_SHAPE, auto_name):
        return fallback(f"不支持的 AUTO_SHAPE 类型：{auto_name}")
    spPr = element.spPr
    allowed_sppr = {
        qn("a:xfrm"),
        qn("a:prstGeom"),
        qn("a:solidFill"),
        qn("a:noFill"),
        qn("a:ln"),
        qn("a:effectLst"),
    }
    for child in spPr:
        if child.tag not in allowed_sppr:
            local = str(child.tag).split("}")[-1]
            return fallback(f"AUTO_SHAPE 含暂不支持的几何/样式元素：{local}")
    effect = spPr.find(qn("a:effectLst"))
    if (effect is not None and len(effect) > 0) or spPr.find(
        qn("a:effectDag")
    ) is not None:
        return fallback("AUTO_SHAPE 含阴影/特效，暂不支持无损重建")
    effect_none = (
        effect is not None and len(effect) == 0 and preserve_theme_shapes
    )
    xfrm = spPr.find(qn("a:xfrm"))
    if xfrm is not None and (
        xfrm.get("flipH") in ("1", "true") or xfrm.get("flipV") in ("1", "true")
    ):
        return fallback("AUTO_SHAPE 含翻转，暂不支持无损重建")
    fill_in_style = False
    line_in_style = False
    if preserve_theme_shapes:
        fill_color, fill_in_style, reason = _autoshape_fill_theme(
            shape, colors, has_style
        )
        if reason:
            return fallback(reason)
        line_color, line_width_pt, line_in_style, reason = _autoshape_line_theme(
            shape, colors, has_style
        )
        if reason:
            return fallback(reason)
    else:
        fill_color, reason = _autoshape_fill(shape)
        if reason:
            return fallback(reason)
        line_color, line_width_pt, reason = _autoshape_line(shape)
        if reason:
            return fallback(reason)
    try:
        rotation_deg = round(float(shape.rotation or 0.0), 2)
    except Exception as exc:
        return fallback(f"AUTO_SHAPE 旋转无法读取：{exc}")
    try:
        adjustments = [round(float(value), 6) for value in shape.adjustments]
    except Exception as exc:
        return fallback(f"AUTO_SHAPE 调整值无法读取：{exc}")
    paragraphs: list[TextParagraph] = []
    try:
        has_text = bool(
            getattr(shape, "has_text_frame", False) and shape.text_frame.text.strip()
        )
    except Exception as exc:
        return fallback(f"AUTO_SHAPE 文本无法读取：{exc}")
    color_issues: list[str] = []
    if has_text:
        try:
            paragraphs = _extract_paragraphs(
                shape.text_frame,
                colors,
                preserve_formatting=preserve_theme_shapes,
                format_issues=color_issues if preserve_theme_shapes else None,
            )
        except Exception as exc:
            return fallback(f"AUTO_SHAPE 文本无法读取：{exc}")
    return SourceElement(
        kind="autoshape",
        auto_shape_type=auto_name,
        degradation_note=(
            "；".join(dict.fromkeys(color_issues)) if color_issues else None
        ),
        fill_color=fill_color,
        line_color=line_color,
        line_width_pt=line_width_pt,
        rotation_deg=rotation_deg,
        adjustments=adjustments,
        theme_style_xml=style_xml,
        fill_in_style=fill_in_style,
        line_in_style=line_in_style,
        effect_none=effect_none,
        paragraphs=paragraphs,
        **base,
    )


def _extract_shape(
    shape,
    element_id: str,
    media_by_hash: dict[str, MediaAsset],
    transform: _Transform | None = None,
    *,
    preserve_theme_shapes: bool = False,
    theme_colors: dict[str, str] | None = None,
) -> SourceElement:
    base: dict[str, Any] = {
        "id": element_id,
        "name": str(getattr(shape, "name", "")),
        **_bbox(shape, transform),
    }
    if preserve_theme_shapes and getattr(shape, "has_text_frame", False):
        base.update(_text_body_meta(shape))
    shape_type = getattr(shape, "shape_type", None)
    if shape_type == MSO_SHAPE_TYPE.GROUP:
        children: list[SourceElement] = []
        child_transform = _group_child_transform(shape, transform)
        for idx, child in enumerate(shape.shapes):
            children.append(
                _extract_shape(
                    child,
                    f"{element_id}.s{idx + 1}",
                    media_by_hash,
                    child_transform,
                    preserve_theme_shapes=preserve_theme_shapes,
                    theme_colors=theme_colors,
                )
            )
        return SourceElement(kind="group", children=children, **base)
    if getattr(shape, "has_table", False):
        return SourceElement(
            kind="table",
            table_rows=_extract_table(shape),
            table_cell_styles=_table_cell_styles(shape, theme_colors),
            **_table_meta(shape),
            **base,
        )
    if getattr(shape, "has_chart", False):
        return SourceElement(kind="chart", **_extract_chart(shape), **base)
    if shape_type == MSO_SHAPE_TYPE.PICTURE:
        media = _picture_media(shape, media_by_hash)
        return SourceElement(kind="picture", **media, **base)
    if shape_type == MSO_SHAPE_TYPE.AUTO_SHAPE:
        return _extract_autoshape(
            shape,
            base,
            preserve_theme_shapes=preserve_theme_shapes,
            theme_colors=theme_colors,
        )
    if getattr(shape, "has_text_frame", False) and shape.text_frame.text.strip():
        color_issues: list[str] = []
        paragraphs = _extract_paragraphs(
            shape.text_frame,
            theme_colors,
            preserve_formatting=preserve_theme_shapes,
            format_issues=color_issues if preserve_theme_shapes else None,
        )
        return SourceElement(
            kind="text",
            paragraphs=paragraphs,
            degradation_note=(
                "；".join(dict.fromkeys(color_issues)) if color_issues else None
            ),
            **base,
        )
    reason = f"shape_type={shape_type}"
    return SourceElement(kind="other", unsupported_reason=reason, **base)


def _role_hint(index: int, total: int, layout_name: str, elements: list[SourceElement]) -> str:
    name = layout_name.casefold()
    if "title slide" in name or index == 1:
        return "cover"
    if "section" in name or "divider" in name:
        return "section"
    if index == total and len(elements) <= 3 and all(
        element.kind in ("text", "other") for element in elements
    ):
        return "summary"
    return "content"


def _extract_slide(
    slide,
    index: int,
    total: int,
    media_by_hash: dict[str, MediaAsset],
    *,
    preserve_theme_shapes: bool = False,
    theme_colors: dict[str, str] | None = None,
) -> SourceSlide:
    layout_name = str(slide.slide_layout.name)
    elements = [
        _extract_shape(
            shape,
            f"p{index}:s{shape_idx}",
            media_by_hash,
            preserve_theme_shapes=preserve_theme_shapes,
            theme_colors=theme_colors,
        )
        for shape_idx, shape in enumerate(slide.shapes, start=1)
    ]
    notes = ""
    if slide.has_notes_slide:
        notes = str(slide.notes_slide.notes_text_frame.text)
    background_hex: str | None = None
    background_state = "absent"
    if preserve_theme_shapes:
        state, color, level = p_bg_state(slide)
        if state in (BG_SOLID, BG_SOLID_REF) and color:
            background_hex = color
        if state == BG_ABSENT:
            background_state = "absent"
        elif state == BG_SOLID:
            background_state = "solid"
        elif state == BG_SOLID_REF and level == "master":
            background_state = "solid"
        else:
            background_state = "unsupported"
    return SourceSlide(
        index=index,
        layout_name=layout_name,
        role_hint=_role_hint(index, total, layout_name, elements),
        notes=notes,
        background_hex=background_hex,
        background_state=background_state,
        elements=elements,
    )


def extract_deck(
    source: str | Path, *, preserve_theme_shapes: bool = False
) -> ContentIR:
    """Read source PPTX and return ContentIR; source file is opened read-only.

    ``preserve_theme_shapes=True`` opts into native reconstruction of
    ``p:style`` theme-referenced AUTO_SHAPE objects (style refs/fills/lines/
    effects/fonts + text). Default remains ``False`` for backward-compatible
    legacy classification (p:style shapes reported unsupported/degraded).
    """
    src = Path(source)
    if not src.is_file():
        raise FileNotFoundError(f"源 PPTX 不存在：{src}")
    source_bytes = src.read_bytes()
    source_sha = _sha256_bytes(source_bytes)
    try:
        prs: PptxPresentation = Presentation(str(src))
    except Exception as exc:
        raise ValueError(f"无法打开 PPTX（{src}）：{exc}") from exc
    media = _media_index(src)
    media_by_hash = {asset.sha256: asset for asset in media}
    theme_colors: dict[str, str] = {}
    if preserve_theme_shapes:
        from pptforge.refine.template import extract_theme

        theme_profile, _ = extract_theme(prs, "source")
        theme_colors = dict(theme_profile.colors)
    slides = list(prs.slides)
    source_slides = [
        _extract_slide(
            slide,
            index,
            len(slides),
            media_by_hash,
            preserve_theme_shapes=preserve_theme_shapes,
            theme_colors=theme_colors,
        )
        for index, slide in enumerate(slides, start=1)
    ]
    ir = ContentIR(
        source_path=str(src.resolve()),
        source_sha256=source_sha,
        slide_width_in=_inches(prs.slide_width),
        slide_height_in=_inches(prs.slide_height),
        slides=source_slides,
        media=media,
    )
    problems = ir.validate()
    if problems:
        raise ValueError("提取结果校验失败：" + "；".join(problems))
    return ir
