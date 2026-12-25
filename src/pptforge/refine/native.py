"""Shared deterministic geometry/fit helpers for native-content optimize.

Keeps table/chart/picture content pages on the same projection-level font
floors and capacity estimates used by the skeleton engine and static gates,
without scattering layout coordinates (tokens live in engine.skeletons).
"""

from __future__ import annotations

import math

from pptforge.engine.skeletons import (
    NATIVE_LAYOUT,
    fit_rendered_lines,
)
from pptforge.refine.ir import SourceElement
from pptforge.theme import Theme

Box = tuple[float, float, float, float]

TABLE_CELL_MARGIN_X_IN = 0.08
TABLE_CELL_MARGIN_Y_IN = 0.05
TEXT_LINE_FACTOR = 1.28


def char_em(ch: str) -> float:
    return 0.55 if ord(ch) < 128 else 1.0


def fit_lengths(values: list[float], total: float, count: int) -> list[float]:
    if count <= 0:
        return []
    if not values or len(values) != count or sum(values) <= 0:
        return [total / count] * count
    scale = total / sum(values)
    scaled = [max(0.0, value * scale) for value in values]
    minimum = 0.05
    if total >= minimum * count:
        scaled = [max(minimum, value) for value in scaled]
    current = sum(scaled)
    if current <= 0:
        return [total / count] * count
    factor = total / current
    return [value * factor for value in scaled]


def intersection_area(first: Box, second: Box) -> float:
    dx = min(first[0] + first[2], second[0] + second[2]) - max(first[0], second[0])
    dy = min(first[1] + first[3], second[1] + second[3]) - max(first[1], second[1])
    if dx <= 0 or dy <= 0:
        return 0.0
    return dx * dy


def box_within_canvas(box: Box, width: float, height: float) -> bool:
    left, top, w, h = box
    tolerance = 0.02
    return (
        w > 0
        and h > 0
        and left >= -tolerance
        and top >= -tolerance
        and left + w <= width + tolerance
        and top + h <= height + tolerance
    )


def inset_box(box: Box, pad_x: float, pad_y: float | None = None) -> Box:
    pad_y = pad_x if pad_y is None else pad_y
    left, top, w, h = box
    return (left + pad_x, top + pad_y, max(0.1, w - 2 * pad_x), max(0.1, h - 2 * pad_y))


def min_font_pt(theme: Theme) -> int:
    return max(13, int(theme.layout.min_font_pt))


def scaled_font_pt(base_pt: float, scale: float, floor: int) -> int:
    return max(int(floor), int(round(float(base_pt) * scale)))


def chart_font_pt(theme: Theme, box: Box) -> int:
    floor = min_font_pt(theme)
    return max(floor, 14 if box[2] * box[3] >= 20.0 else 13)


def rotated_extents(width: float, height: float, rotation_deg: float) -> tuple[float, float]:
    radians = math.radians(abs(rotation_deg))
    cos_v = abs(math.cos(radians))
    sin_v = abs(math.sin(radians))
    return width * cos_v + height * sin_v, width * sin_v + height * cos_v


def fit_rotated_box(
    box: Box,
    rotation_deg: float,
    canvas_w: float,
    canvas_h: float,
    *,
    margin: float = 0.06,
) -> Box:
    left, top, width, height = box
    ext_w, ext_h = rotated_extents(width, height, rotation_deg)
    max_w = max(0.2, canvas_w - 2 * margin)
    max_h = max(0.2, canvas_h - 2 * margin)
    factor = min(1.0, max_w / max(0.01, ext_w), max_h / max(0.01, ext_h))
    if factor >= 1.0:
        return box
    new_w = max(0.2, width * factor)
    new_h = max(0.2, height * factor)
    cx = left + width / 2.0
    cy = top + height / 2.0
    new_left = min(max(margin, cx - new_w / 2.0), max(margin, canvas_w - margin - new_w))
    new_top = min(max(margin, cy - new_h / 2.0), max(margin, canvas_h - margin - new_h))
    return new_left, new_top, new_w, new_h


def fit_text_lines(
    lines: list[str],
    box: Box,
    *,
    base_pt: float,
    min_pt: int,
    prefer_single_line: bool = False,
) -> tuple[int, bool]:
    chosen, fits = fit_rendered_lines(
        lines,
        base_pt,
        box[2],
        box[3],
        sx=1.0,
        sy=1.0,
        min_size=min_pt,
        prefer_single_line=prefer_single_line,
    )
    return int(chosen), fits


def _cell_span_map(
    element: SourceElement,
) -> tuple[dict[tuple[int, int], tuple[int, int]], set[tuple[int, int]]]:
    origins: dict[tuple[int, int], tuple[int, int]] = {}
    spanned: set[tuple[int, int]] = set()
    for merge in element.table_merged_cells:
        row, col, span_rows, span_cols = merge
        origins[(row, col)] = (int(span_rows), int(span_cols))
        for r in range(row, row + span_rows):
            for c in range(col, col + span_cols):
                if (r, c) != (row, col):
                    spanned.add((r, c))
    return origins, spanned


def table_row_col_sizes(
    element: SourceElement, box: Box
) -> tuple[list[float], list[float]]:
    rows = element.table_rows
    nrows = len(rows)
    ncols = max((len(row) for row in rows), default=0)
    if nrows == 0 or ncols == 0:
        return [], []
    widths = fit_lengths(element.table_col_widths_in, box[2], ncols)
    heights = fit_lengths(element.table_row_heights_in, box[3], nrows)
    return widths, heights


def table_cell_entries(
    element: SourceElement, box: Box
) -> list[tuple[int, int, str, float, float]]:
    rows = element.table_rows
    widths, heights = table_row_col_sizes(element, box)
    if not widths or not heights:
        return []
    origins, spanned = _cell_span_map(element)
    entries: list[tuple[int, int, str, float, float]] = []
    for row_idx, row in enumerate(rows):
        for col_idx in range(len(widths)):
            if (row_idx, col_idx) in spanned:
                continue
            span_rows, span_cols = origins.get((row_idx, col_idx), (1, 1))
            width = sum(widths[col_idx : col_idx + span_cols])
            height = sum(heights[row_idx : row_idx + span_rows])
            text = row[col_idx] if col_idx < len(row) else ""
            entries.append((row_idx, col_idx, str(text), width, height))
    return entries


def fit_table_font_size(
    element: SourceElement,
    box: Box,
    *,
    min_pt: int,
    base_pt: float,
) -> int | None:
    entries = table_cell_entries(element, box)
    if not entries:
        return None
    low = max(13, int(min_pt))
    high = max(low, int(round(base_pt)))
    for size in range(high, low - 1, -1):
        ok = True
        for _row, _col, text, width, height in entries:
            if not text.strip():
                continue
            usable_w = max(0.05, width - 2 * TABLE_CELL_MARGIN_X_IN)
            usable_h = max(0.05, height - 2 * TABLE_CELL_MARGIN_Y_IN)
            em_width = sum(char_em(ch) * size / 72.0 for ch in text)
            lines = max(1, math.ceil(em_width / usable_w))
            need = lines * size * TEXT_LINE_FACTOR / 72.0
            if need > usable_h + 0.02:
                ok = False
                break
        if ok:
            return size
    return None


def native_layout_value(key: str) -> float:
    return float(NATIVE_LAYOUT[key])
