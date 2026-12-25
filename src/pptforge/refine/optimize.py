"""Refine optimize strategy (RF-021/RF-023/RF-026/RF-027): deterministic redesign.

策略：
- 纯文本框内容页重排到确定性 ``track`` 骨架；
- ``preserve_theme_shapes`` opt-in 下，稀疏封面/结论页走语义 ``cover``/``summary``
  骨架，卡片/多栏页走原地 ``layout-optimize-v1``（支持原生 table/chart/picture
  保真重建），无卡片/多栏的原生对象内容页走确定性 ``native-content-v1``；
- 统一微软雅黑字体、主题配色、投影级字号与间距，内容不丢字、不改写数字/引用/
  专有名词；不满足条件（未 opt-in 的非文本对象、标题/正文层次不清、结论条目缺少
  底部位置线索、超过容量、降级/不支持对象、非纯色背景等）时显式返回原因，由计划层
  记录非阻塞 fallback（页面保留原版式）或 needs_user，不静默改写或丢弃原生对象。
"""

from __future__ import annotations

import math
from copy import deepcopy
from dataclasses import dataclass
from typing import Any

from pptforge.engine.skeletons import (
    COVER_LAYOUT,
    SUMMARY_LAYOUT,
    TRACK_LAYOUT,
    fit_font_size,
    fit_rendered_lines,
    split_text_lines,
    summary_row_geometry,
    text_fits_box,
)
from pptforge.models import Item, Page
from pptforge.refine.ir import SourceElement, SourceSlide
from pptforge.refine.native import (
    box_within_canvas,
    chart_font_pt,
    fit_rotated_box,
    fit_table_font_size,
    fit_text_lines,
    inset_box,
    min_font_pt,
    native_layout_value,
    scaled_font_pt,
)
from pptforge.refine.template import TemplateProfile
from pptforge.theme import (
    FONT_FAMILY,
    SLIDE_HEIGHT_IN,
    SLIDE_WIDTH_IN,
    Palette,
    Theme,
    is_font_family_allowed,
)

OPTIMIZE_STRATEGIES = ("preserve", "optimize")
OPTIMIZE_SKELETON = "track"
COVER_OPTIMIZE_SKELETON = "cover"
SUMMARY_OPTIMIZE_SKELETON = "summary"
LAYOUT_OPTIMIZE_SKELETON = "preserve-layout"
LAYOUT_OPTIMIZE_MODE = "layout-optimize-v1"
SPARSE_OPTIMIZE_MODE = "sparse-page-v1"
NATIVE_OPTIMIZE_MODE = "native-content-v1"
OPTIMIZE_REASON = "optimize：文本页按 track 骨架重排（统一字体/配色/间距）"
LAYOUT_OPTIMIZE_REASON = (
    "optimize：保留卡片/色块/多栏布局，确定性优化字体/投影字号/对比度/重叠与间距"
)
SPARSE_OPTIMIZE_REASON = (
    "optimize：稀疏封面/结论页按语义重排（复用 cover/summary 骨架，"
    "统一字体/投影字号/主题配色）"
)
NATIVE_OPTIMIZE_REASON = (
    "optimize：含原生表格/图表/图片的内容页按确定性语义分区重排"
    "（原生对象保真保留，统一字体/投影字号/对比度）"
)
_MIN_CONTRAST = 4.5
_UNKNOWN_FONT_PT = 18.0
_MIN_RUN_PT = Theme().layout.min_font_pt
_BODY_PT = float(Theme().scale.body)
_OVERLAP_MIN_AREA = 0.15
_DEFAULT_MARGIN_LR_IN = 0.1
_DEFAULT_MARGIN_TB_IN = 0.05
_ZERO_TOL_IN = 0.02
_SPACING_CAPS = (2.0, 0.0)

Box = tuple[float, float, float, float]


@dataclass
class LayoutPlacement:
    """One optimized placement for in-place card/multi-column layout rebuild."""

    source_id: str
    kind: str
    shape: SourceElement | None
    text: SourceElement | None
    detach_text: bool
    box: Box
    text_box: Box | None = None


def _paragraph_texts(element: SourceElement) -> list[str]:
    return [para.text.strip() for para in element.paragraphs if para.text.strip()]


def _max_font_size(element: SourceElement) -> float:
    size = 0.0
    for para in element.paragraphs:
        for run in para.runs:
            if run.size_pt is not None and run.size_pt > size:
                size = run.size_pt
    return size


def _fits_rendered(
    text: str,
    base_pt: float,
    box_w: float,
    box_h: float,
    *,
    min_pt: int,
    sx: float,
    sy: float,
    font_scale: float,
) -> bool:
    """Reuse skeleton fit_font_size + shared text_fits_box with renderer scaling."""
    chosen = fit_font_size(text, base_pt, box_w, box_h, min_size=min_pt)
    actual_size = max(min_pt, round(chosen * font_scale))
    return text_fits_box(text, actual_size, box_w * sx, box_h * sy)


def _luminance(color: str) -> float:
    channels: list[float] = []
    for start in (0, 2, 4):
        raw = int(color[start : start + 2], 16) / 255.0
        channels.append(
            raw / 12.92 if raw <= 0.03928 else ((raw + 0.055) / 1.055) ** 2.4
        )
    return 0.2126 * channels[0] + 0.7152 * channels[1] + 0.0722 * channels[2]


def _contrast_ratio(first: str, second: str) -> float:
    lum_a = _luminance(first)
    lum_b = _luminance(second)
    lighter, darker = max(lum_a, lum_b), min(lum_a, lum_b)
    return (lighter + 0.05) / (darker + 0.05)


def _char_em(ch: str) -> float:
    return 0.55 if ord(ch) < 128 else 1.0


def _element_box(element: SourceElement) -> Box | None:
    left = element.left_in
    top = element.top_in
    width = element.width_in
    height = element.height_in
    if left is None or top is None or width is None or height is None:
        return None
    return (float(left), float(top), float(width), float(height))


def _element_margins(element: SourceElement) -> tuple[float, float, float, float]:
    def pick(value: float | None, default: float) -> float:
        return float(value) if value is not None else default

    return (
        pick(element.text_margin_left_in, _DEFAULT_MARGIN_LR_IN),
        pick(element.text_margin_right_in, _DEFAULT_MARGIN_LR_IN),
        pick(element.text_margin_top_in, _DEFAULT_MARGIN_TB_IN),
        pick(element.text_margin_bottom_in, _DEFAULT_MARGIN_TB_IN),
    )


def _contains_box(outer: Box, inner: Box) -> bool:
    ox, oy, ow, oh = outer
    ix, iy, iw, ih = inner
    return (
        ix >= ox - _ZERO_TOL_IN
        and iy >= oy - _ZERO_TOL_IN
        and ix + iw <= ox + ow + _ZERO_TOL_IN
        and iy + ih <= oy + oh + _ZERO_TOL_IN
        and iw * ih < ow * oh * 0.98
    )


def _intersection_area(first: Box, second: Box) -> float:
    ax, ay, aw, ah = first
    bx, by, bw, bh = second
    dx = min(ax + aw, bx + bw) - max(ax, bx)
    dy = min(ay + ah, by + bh) - max(ay, by)
    if dx <= 0 or dy <= 0:
        return 0.0
    return dx * dy


def _box_contains_point(box: Box, x: float, y: float) -> bool:
    bx, by, bw, bh = box
    return bx <= x <= bx + bw and by <= y <= by + bh


def _desired_size(run) -> float:
    size = run.size_pt
    if size is None:
        return _BODY_PT
    if size >= _BODY_PT:
        return float(size)
    if run.bold and size >= 12.0:
        return _BODY_PT
    if size >= _MIN_RUN_PT:
        return _BODY_PT
    return float(_MIN_RUN_PT)


def _sizes_at_scale(element: SourceElement, scale: float) -> list[list[float]]:
    sizes: list[list[float]] = []
    for para in element.paragraphs:
        para_sizes: list[float] = []
        for run in para.runs:
            desired = _desired_size(run)
            if scale >= 1.0:
                para_sizes.append(desired)
            else:
                para_sizes.append(max(float(_MIN_RUN_PT), round(desired * scale, 1)))
        sizes.append(para_sizes)
    return sizes


def _paragraph_height_need(
    para,
    para_sizes: list[float],
    usable_w: float,
    *,
    include_spacing: bool,
    space_after_pt: float,
) -> float:
    if not para.runs or not para_sizes:
        return 0.0
    max_size = max(para_sizes)
    em_width = sum(
        _char_em(ch) * max_size / 72.0 for run in para.runs for ch in run.text
    )
    lines = max(1, math.ceil(em_width / max(0.01, usable_w)))
    need = lines * max_size * 1.28 / 72.0
    if include_spacing:
        need += space_after_pt / 72.0
    return need


def _check_fit(
    element: SourceElement,
    sizes: list[list[float]],
    box: Box,
    margins: tuple[float, float, float, float],
    *,
    space_cap: float,
) -> bool:
    _, _, width, height = box
    left, right, top, bottom = margins
    usable_w = max(0.01, width - left - right)
    usable_h = max(0.01, height - top - bottom)
    gate_w = max(0.01, width - 0.10)
    need = 0.0
    gate_need = 0.0
    for idx, para in enumerate(element.paragraphs):
        if not para.runs:
            continue
        para_sizes = sizes[idx]
        original_after = para.space_after_pt or 0.0
        spacing_after = min(original_after, space_cap)
        indent = max(0.0, float(para.left_indent_in or 0.0))
        para_usable_w = max(0.02, usable_w - indent)
        need += _paragraph_height_need(
            para,
            para_sizes,
            para_usable_w,
            include_spacing=True,
            space_after_pt=spacing_after,
        )
        gate_need += _paragraph_height_need(
            para,
            para_sizes,
            gate_w,
            include_spacing=False,
            space_after_pt=0.0,
        )
    return need <= usable_h + 0.05 and gate_need <= height + 0.10


def _margin_variants(
    margins: tuple[float, float, float, float],
) -> list[tuple[tuple[float, float, float, float], bool]]:
    variants = [(margins, False)]
    left, right, top, bottom = margins
    tightened = (
        min(left, 0.05),
        min(right, 0.05),
        min(top, 0.02),
        min(bottom, 0.02),
    )
    if any(abs(a - b) > 1e-6 for a, b in zip(margins, tightened, strict=True)):
        variants.append((tightened, True))
    return variants


def _choose_fit(
    element: SourceElement,
    box: Box,
    margins: tuple[float, float, float, float],
) -> tuple[float, float, tuple[float, float, float, float], bool] | None:
    for effective_margins, tightened in _margin_variants(margins):
        for cap in _SPACING_CAPS:
            if _check_fit(
                element,
                _sizes_at_scale(element, 1.0),
                box,
                effective_margins,
                space_cap=cap,
            ):
                return 1.0, cap, effective_margins, tightened
            for step in range(99, -1, -1):
                scale = step / 100.0
                if _check_fit(
                    element,
                    _sizes_at_scale(element, scale),
                    box,
                    effective_margins,
                    space_cap=cap,
                ):
                    return scale, cap, effective_margins, tightened
    return None


def _blend_hex(first: str, second: str, amount: float) -> str:
    channels: list[str] = []
    for start in (0, 2, 4):
        a = int(first[start : start + 2], 16)
        b = int(second[start : start + 2], 16)
        value = round(a + (b - a) * amount)
        channels.append(f"{max(0, min(255, value)):02X}")
    return "".join(channels)


def _contrast_safe_color(
    color: str, background: str, *, size_pt: float, bold: bool
) -> tuple[str, bool]:
    if len(color) != 6 or len(background) != 6:
        return color, False
    try:
        _luminance(color)
        _luminance(background)
    except Exception:
        return color, False
    large = size_pt >= 18.0 or (bold and size_pt >= 14.0)
    threshold = 3.0 if large else _MIN_CONTRAST
    if _contrast_ratio(color, background) >= threshold:
        return color, False
    black_ratio = _contrast_ratio("000000", background)
    white_ratio = _contrast_ratio("FFFFFF", background)
    target = "000000" if black_ratio >= white_ratio else "FFFFFF"
    for step in range(1, 21):
        candidate = _blend_hex(color, target, step / 20.0)
        if _contrast_ratio(candidate, background) >= threshold:
            return candidate, True
    return target, True


def _background_map(
    elements: list[SourceElement], slide_background: str | None = None
) -> dict[str, str | None]:
    filled: list[tuple[int, Box, str | None]] = []
    for idx, element in enumerate(elements):
        box = _element_box(element)
        if box is None:
            continue
        color: str | None
        if element.fill_color:
            candidate = element.fill_color.upper()
            if len(candidate) != 6:
                continue
            color = candidate
        elif element.fill_in_style:
            color = None
        else:
            continue
        filled.append((idx, box, color))
    backgrounds: dict[str, str | None] = {}
    for idx, element in enumerate(elements):
        box = _element_box(element)
        if box is None or not element.all_text().strip():
            continue
        cx = box[0] + box[2] / 2.0
        cy = box[1] + box[3] / 2.0
        background: str | None = slide_background
        for filled_idx, filled_box, color in reversed(filled):
            if filled_idx > idx:
                continue
            if _box_contains_point(filled_box, cx, cy):
                background = color
                break
        backgrounds[element.id] = background
    return backgrounds


def _optimize_text_copy(
    element: SourceElement,
    box: Box,
    margins: tuple[float, float, float, float],
    *,
    detached: bool = False,
) -> tuple[SourceElement | None, dict[str, Any], str]:
    chosen = _choose_fit(element, box, margins)
    if chosen is None:
        return (
            None,
            {},
            f"文本在安全区域内无法容纳（最小 {_MIN_RUN_PT}pt）：{element.id}",
        )
    scale, space_cap, effective_margins, margins_tightened = chosen
    optimized = deepcopy(element)
    before_sizes = sorted(
        {
            round(float(run.size_pt), 2)
            for para in element.paragraphs
            for run in para.runs
            if run.size_pt is not None
        }
    )
    after_sizes: set[float] = set()
    font_normalized = False
    spacing_normalized = margins_tightened
    if margins_tightened and not detached:
        optimized.text_margin_left_in = round(effective_margins[0], 4)
        optimized.text_margin_right_in = round(effective_margins[1], 4)
        optimized.text_margin_top_in = round(effective_margins[2], 4)
        optimized.text_margin_bottom_in = round(effective_margins[3], 4)
    for para, para_sizes in zip(
        optimized.paragraphs, _sizes_at_scale(element, scale), strict=True
    ):
        if (
            para.line_spacing_pct != 100.0
            or para.line_spacing_pt is not None
        ):
            spacing_normalized = True
        para.line_spacing_pct = 100.0
        para.line_spacing_pt = None
        if para.space_before_pt != 0.0 or para.space_before_pct is not None:
            spacing_normalized = True
        para.space_before_pt = 0.0
        para.space_before_pct = None
        original_after = para.space_after_pt or 0.0
        target_after = round(min(original_after, space_cap), 2)
        if (
            para.space_after_pt is None
            or abs(para.space_after_pt - target_after) > 1e-6
            or para.space_after_pct is not None
        ):
            spacing_normalized = True
        para.space_after_pt = target_after
        para.space_after_pct = None
        for run, size in zip(para.runs, para_sizes, strict=True):
            if run.font_name != FONT_FAMILY:
                font_normalized = True
            run.font_name = FONT_FAMILY
            run.size_pt = round(size, 1)
            after_sizes.add(round(run.size_pt, 2))
    if detached:
        optimized.text_margin_left_in = 0.0
        optimized.text_margin_right_in = 0.0
        optimized.text_margin_top_in = 0.0
        optimized.text_margin_bottom_in = 0.0
    meta = {
        "sizes_before_pt": before_sizes,
        "sizes_after_pt": sorted(after_sizes),
        "font_normalized": font_normalized,
        "size_changed": before_sizes != sorted(after_sizes),
        "spacing_normalized": spacing_normalized,
        "contrast_fixed": False,
    }
    return optimized, meta, ""


def _apply_contrast_fix(
    optimized: SourceElement, background: str | None
) -> bool:
    if background is None:
        return False
    fixed = False
    for para in optimized.paragraphs:
        for run in para.runs:
            if not run.color_hex:
                continue
            size_pt = run.size_pt if run.size_pt is not None else _BODY_PT
            safe, changed = _contrast_safe_color(
                run.color_hex.upper(),
                background,
                size_pt=size_pt,
                bold=bool(run.bold),
            )
            if changed:
                run.color_hex = safe
                fixed = True
    return fixed


def _detached_box_candidates(
    outer: SourceElement,
    outer_box: Box,
    obstacles: list[Box],
) -> list[Box]:
    left_margin, right_margin, top_margin, bottom_margin = _element_margins(outer)
    x, y, w, h = outer_box
    left = x + left_margin
    right = x + w - right_margin
    top = y + top_margin
    bottom = y + h - bottom_margin
    if right - left <= 0.05 or bottom - top <= 0.05:
        return []
    blocking: list[tuple[float, float]] = []
    for ox, oy, ow, oh in obstacles:
        if ox < right - 0.01 and ox + ow > left + 0.01:
            blocking.append((max(top, oy), min(bottom, oy + oh)))
    blocking = sorted((a, b) for a, b in blocking if b > a)
    intervals: list[tuple[float, float]] = []
    cursor = top
    for block_top, block_bottom in blocking:
        if block_top - cursor > 0.01:
            intervals.append((cursor, block_top))
        cursor = max(cursor, block_bottom)
    if bottom - cursor > 0.01:
        intervals.append((cursor, bottom))
    if not intervals:
        return []
    anchor = outer.text_anchor or "t"
    if anchor == "b":
        ordered = sorted(intervals, key=lambda item: (-item[1], item[0]))
    elif anchor == "ctr":
        ordered = sorted(intervals, key=lambda item: (-(item[1] - item[0]), item[0]))
    else:
        ordered = sorted(intervals, key=lambda item: (item[0], -item[1]))
    return [(left, start, right - left, end - start) for start, end in ordered]


def _is_multicolumn_text_layout(elements: list[SourceElement]) -> bool:
    nonempty = [
        element
        for element in elements
        if element.kind == "text" and element.all_text().strip()
    ]
    if len(nonempty) < 4:
        return False
    boxes = [_element_box(element) for element in nonempty]
    if any(box is None for box in boxes):
        return False
    valid = [box for box in boxes if box is not None]
    column_x: list[float] = []
    for box in sorted(valid, key=lambda item: item[0]):
        if not column_x or abs(box[0] - column_x[-1]) > 0.25:
            column_x.append(box[0])
    if len(column_x) < 2:
        return False
    columns_with_rows = 0
    for col_x in column_x:
        members = [box for box in valid if abs(box[0] - col_x) <= 0.25]
        tops: list[float] = []
        for box in sorted(members, key=lambda item: item[1]):
            if not tops or abs(box[1] - tops[-1]) > 0.15:
                tops.append(box[1])
        if len(members) >= 2 and len(tops) >= 2:
            columns_with_rows += 1
    return columns_with_rows >= 2


def _compute_layout_optimization(
    slide: SourceSlide,
    *,
    box_mapper: Any = None,
    margin_scale: float = 1.0,
    allow_native: bool = False,
    theme: Theme | None = None,
) -> tuple[dict[str, Any] | None, list[LayoutPlacement], str]:
    elements = list(slide.elements)
    if not elements:
        return None, [], "页面无元素"
    if slide.role_hint not in ("content", "cover", "summary"):
        return None, [], "仅 content/cover/summary 页参与布局优化"
    for element in elements:
        allowed_kinds: tuple[str, ...] = (
            ("text", "autoshape", "table", "chart", "picture")
            if allow_native
            else ("text", "autoshape")
        )
        if element.kind not in allowed_kinds:
            return None, [], f"含非文本对象（{element.kind}）"
        if element.unsupported_reason or element.degradation_note:
            return None, [], "含不支持/降级对象"
        if _element_box(element) is None:
            return None, [], f"元素缺少几何信息：{element.id}"

    source_boxes = {element.id: _element_box(element) for element in elements}
    index_by_id = {element.id: idx for idx, element in enumerate(elements)}

    def candidate_blocker(
        candidate: Box, outer_id: str
    ) -> str | None:
        outer_index = index_by_id[outer_id]
        for other_index, other in enumerate(elements):
            if other.id == outer_id or other_index <= outer_index:
                continue
            other_box = source_boxes[other.id]
            if other_box is None:
                continue
            if _intersection_area(candidate, other_box) <= 0.01:
                continue
            visible = (
                other.fill_color is not None
                or other.line_color is not None
                or other.fill_in_style
                or other.line_in_style
                or other.theme_style_xml is not None
                or other.kind in ("table", "chart", "picture")
                or other.all_text().strip()
            )
            if visible:
                return other.id
        return None
    text_elements = [
        element
        for element in elements
        if element.kind in ("text", "autoshape") and element.all_text().strip()
    ]
    if not text_elements:
        return None, [], "无有效文本"
    if (
        not any(element.kind == "autoshape" for element in elements)
        and not _is_multicolumn_text_layout(elements)
        and slide.role_hint not in ("cover", "summary")
    ):
        return None, [], "非卡片/多栏布局，交由 track 骨架处理"

    def mapped(box: Box) -> Box:
        if box_mapper is None:
            return box
        result = box_mapper(box)
        return (float(result[0]), float(result[1]), float(result[2]), float(result[3]))

    detach_ids: set[str] = set()
    for i in range(len(text_elements)):
        first = text_elements[i]
        first_box = source_boxes[first.id]
        assert first_box is not None
        for j in range(i + 1, len(text_elements)):
            second = text_elements[j]
            second_box = source_boxes[second.id]
            assert second_box is not None
            if _intersection_area(first_box, second_box) <= _OVERLAP_MIN_AREA:
                continue
            if _contains_box(first_box, second_box):
                outer, outer_kind = first, first.kind
            elif _contains_box(second_box, first_box):
                outer, outer_kind = second, second.kind
            else:
                return (
                    None,
                    [],
                    f"文本区域重叠且非容器嵌套，无法安全消除："
                    f"{first.id}/{second.id}",
                )
            if outer_kind != "autoshape":
                return (
                    None,
                    [],
                    f"文本区域重叠且外层非形状容器：{outer.id}",
                )
            detach_ids.add(outer.id)

    backgrounds = _background_map(elements, slide.background_hex)
    placements: list[LayoutPlacement] = []
    entries: list[dict[str, Any]] = []
    roles: dict[str, str] = {}
    stats = {
        "elements": len(elements),
        "text_elements": len(text_elements),
        "font_normalized": 0,
        "size_changed": 0,
        "spacing_normalized": 0,
        "contrast_fixed": 0,
        "detached_text": 0,
        "decorations": 0,
    }
    text_boxes_for_overlap: list[tuple[str, Box]] = []

    for element in elements:
        source_box = source_boxes[element.id]
        assert source_box is not None
        target_box = mapped(source_box)
        if element.kind in ("table", "chart", "picture"):
            placements.append(
                LayoutPlacement(
                    source_id=element.id,
                    kind=element.kind,
                    shape=deepcopy(element),
                    text=None,
                    detach_text=False,
                    box=target_box,
                )
            )
            role = f"native_{element.kind}"
            roles[element.id] = role
            stats.setdefault("native_objects", 0)
            stats["native_objects"] += 1
            resolved_layout_theme = theme if theme is not None else Theme()
            native_actions = ["preserve_native"]
            before_sizes = _native_font_sizes_before(element)
            after_sizes: list[float] = []
            font_normalized = element.kind in ("table", "chart")
            size_changed = False
            if element.kind == "table":
                fitted = fit_table_font_size(
                    element,
                    target_box,
                    min_pt=min_font_pt(resolved_layout_theme),
                    base_pt=scaled_font_pt(
                        resolved_layout_theme.scale.body, 1.0,
                        min_font_pt(resolved_layout_theme),
                    ),
                )
                font_pt = float(
                    fitted
                    if fitted is not None
                    else min_font_pt(resolved_layout_theme)
                )
                after_sizes = [font_pt]
                size_changed = before_sizes != after_sizes
            elif element.kind == "chart":
                font_pt = float(chart_font_pt(resolved_layout_theme, target_box))
                after_sizes = [font_pt]
                size_changed = before_sizes != after_sizes
            if font_normalized:
                native_actions.append("theme_normalize")
                native_actions.append("font_normalize")
                stats["font_normalized"] += 1
            if size_changed:
                native_actions.append("size_projection")
                stats["size_changed"] += 1
            entries.append(
                {
                    "source_id": element.id,
                    "kind": element.kind,
                    "role": role,
                    "detach_text": False,
                    "text_box": None,
                    "font_normalized": font_normalized,
                    "size_changed": size_changed,
                    "spacing_normalized": False,
                    "contrast_fixed": False,
                    "sizes_before_pt": before_sizes,
                    "sizes_after_pt": after_sizes,
                    "actions": native_actions,
                }
            )
            continue
        if element.id in detach_ids and element.kind == "autoshape":
            obstacles: list[Box] = []
            for other in elements:
                if other.id == element.id:
                    continue
                other_box = source_boxes[other.id]
                assert other_box is not None
                if _contains_box(source_box, other_box):
                    obstacles.append(other_box)
            candidates = _detached_box_candidates(element, source_box, obstacles)
            if not candidates:
                return (
                    None,
                    [],
                    f"容器文本缺少安全区域：{element.id}",
                )
            optimized_text: SourceElement | None = None
            meta: dict[str, Any] = {}
            chosen_source_box: Box | None = None
            last_reason = ""
            for candidate in candidates:
                blocker = candidate_blocker(candidate, element.id)
                if blocker is not None:
                    last_reason = (
                        f"容器文本安全区域被后续元素遮挡：{element.id}/{blocker}"
                    )
                    continue
                candidate_target = mapped(candidate)
                text_copy, candidate_meta, reason = _optimize_text_copy(
                    element,
                    candidate_target,
                    (0.0, 0.0, 0.0, 0.0),
                    detached=True,
                )
                if text_copy is not None:
                    optimized_text = text_copy
                    meta = candidate_meta
                    chosen_source_box = candidate
                    break
                last_reason = reason
            if optimized_text is None or chosen_source_box is None:
                return None, [], last_reason or f"容器文本无法容纳：{element.id}"
            background = backgrounds.get(element.id)
            contrast_fixed = _apply_contrast_fix(optimized_text, background)
            meta["contrast_fixed"] = contrast_fixed
            shape_copy = deepcopy(element)
            shape_copy.paragraphs = []
            text_box_target = mapped(chosen_source_box)
            if optimized_text.name:
                optimized_text.name = f"{optimized_text.name} 文本"
            placement = LayoutPlacement(
                source_id=element.id,
                kind=element.kind,
                shape=shape_copy,
                text=optimized_text,
                detach_text=True,
                box=target_box,
                text_box=text_box_target,
            )
            placements.append(placement)
            text_boxes_for_overlap.append((element.id, text_box_target))
            roles[element.id] = "container"
            actions: list[str] = ["detach_text"]
            if meta["font_normalized"]:
                actions.append("font_normalize")
                stats["font_normalized"] += 1
            if meta["size_changed"]:
                actions.append("size_projection")
                stats["size_changed"] += 1
            if meta["spacing_normalized"]:
                actions.append("spacing_normalize")
                stats["spacing_normalized"] += 1
            if meta["contrast_fixed"]:
                actions.append("contrast_fix")
                stats["contrast_fixed"] += 1
            stats["detached_text"] += 1
            entries.append(
                {
                    "source_id": element.id,
                    "kind": element.kind,
                    "role": "container",
                    "detach_text": True,
                    "text_box": [round(value, 4) for value in text_box_target],
                    "font_normalized": meta["font_normalized"],
                    "size_changed": meta["size_changed"],
                    "spacing_normalized": meta["spacing_normalized"],
                    "contrast_fixed": meta["contrast_fixed"],
                    "sizes_before_pt": meta["sizes_before_pt"],
                    "sizes_after_pt": meta["sizes_after_pt"],
                    "actions": actions,
                }
            )
            continue
        if element.kind == "text" and not element.all_text().strip():
            placements.append(
                LayoutPlacement(
                    source_id=element.id,
                    kind=element.kind,
                    shape=None,
                    text=deepcopy(element),
                    detach_text=False,
                    box=target_box,
                )
            )
            roles[element.id] = "decoration"
            stats["decorations"] += 1
            entries.append(
                {
                    "source_id": element.id,
                    "kind": element.kind,
                    "role": "decoration",
                    "detach_text": False,
                    "text_box": None,
                    "font_normalized": False,
                    "size_changed": False,
                    "spacing_normalized": False,
                    "contrast_fixed": False,
                    "sizes_before_pt": [],
                    "sizes_after_pt": [],
                    "actions": [],
                }
            )
            continue
        if not element.all_text().strip():
            placements.append(
                LayoutPlacement(
                    source_id=element.id,
                    kind=element.kind,
                    shape=deepcopy(element),
                    text=None,
                    detach_text=False,
                    box=target_box,
                )
            )
            roles[element.id] = "decoration"
            stats["decorations"] += 1
            entries.append(
                {
                    "source_id": element.id,
                    "kind": element.kind,
                    "role": "decoration",
                    "detach_text": False,
                    "text_box": None,
                    "font_normalized": False,
                    "size_changed": False,
                    "spacing_normalized": False,
                    "contrast_fixed": False,
                    "sizes_before_pt": [],
                    "sizes_after_pt": [],
                    "actions": [],
                }
            )
            continue
        margins = tuple(value * margin_scale for value in _element_margins(element))
        optimized, meta, reason = _optimize_text_copy(
            element,
            target_box,
            (margins[0], margins[1], margins[2], margins[3]),
        )
        if optimized is None:
            return None, [], reason
        fixed = _apply_contrast_fix(optimized, backgrounds.get(element.id))
        meta["contrast_fixed"] = fixed
        text_boxes_for_overlap.append((element.id, target_box))
        role = "card" if element.kind == "autoshape" else "text"
        roles[element.id] = role
        actions = []
        if meta["font_normalized"]:
            actions.append("font_normalize")
            stats["font_normalized"] += 1
        if meta["size_changed"]:
            actions.append("size_projection")
            stats["size_changed"] += 1
        if meta["spacing_normalized"]:
            actions.append("spacing_normalize")
            stats["spacing_normalized"] += 1
        if meta["contrast_fixed"]:
            actions.append("contrast_fix")
            stats["contrast_fixed"] += 1
        entries.append(
            {
                "source_id": element.id,
                "kind": element.kind,
                "role": role,
                "detach_text": False,
                "text_box": None,
                "font_normalized": meta["font_normalized"],
                "size_changed": meta["size_changed"],
                "spacing_normalized": meta["spacing_normalized"],
                "contrast_fixed": meta["contrast_fixed"],
                "sizes_before_pt": meta["sizes_before_pt"],
                "sizes_after_pt": meta["sizes_after_pt"],
                "actions": actions,
            }
        )
        if element.kind == "autoshape":
            placements.append(
                LayoutPlacement(
                    source_id=element.id,
                    kind=element.kind,
                    shape=optimized,
                    text=None,
                    detach_text=False,
                    box=target_box,
                )
            )
        else:
            placements.append(
                LayoutPlacement(
                    source_id=element.id,
                    kind=element.kind,
                    shape=None,
                    text=optimized,
                    detach_text=False,
                    box=target_box,
                )
            )

    for i in range(len(text_boxes_for_overlap)):
        first_id, first_box = text_boxes_for_overlap[i]
        for j in range(i + 1, len(text_boxes_for_overlap)):
            second_id, second_box = text_boxes_for_overlap[j]
            if _intersection_area(first_box, second_box) > _OVERLAP_MIN_AREA:
                return (
                    None,
                    [],
                    f"文本区域重叠无法安全消除：{first_id}/{second_id}",
                )

    spec = {
        "skeleton": LAYOUT_OPTIMIZE_SKELETON,
        "mode": LAYOUT_OPTIMIZE_MODE,
        "roles": roles,
        "elements": entries,
        "stats": stats,
        "reason": LAYOUT_OPTIMIZE_REASON,
    }
    return spec, placements, ""


def build_layout_optimized_page(
    slide: SourceSlide,
    *,
    allow_native: bool = False,
    theme: Theme | None = None,
) -> tuple[dict[str, Any] | None, str]:
    """Build deterministic in-place optimize spec for card/multi-column pages."""
    spec, _, reason = _compute_layout_optimization(
        slide, allow_native=allow_native, theme=theme
    )
    return spec, reason


def build_layout_optimized_placements(
    slide: SourceSlide,
    *,
    box_mapper: Any = None,
    margin_scale: float = 1.0,
    allow_native: bool = False,
) -> tuple[list[LayoutPlacement], str]:
    """Recompute optimized placements (source or target canvas) for transform."""
    _, placements, reason = _compute_layout_optimization(
        slide,
        box_mapper=box_mapper,
        margin_scale=margin_scale,
        allow_native=allow_native,
    )
    return placements, reason


def _round_box(box: Box) -> Box:
    return (
        round(float(box[0]), 4),
        round(float(box[1]), 4),
        round(float(box[2]), 4),
        round(float(box[3]), 4),
    )


def map_layout_placements(
    placements: list[LayoutPlacement], box_mapper: Any
) -> list[LayoutPlacement]:
    """Map source-canvas placements to target canvas without re-fitting fonts."""
    mapped: list[LayoutPlacement] = []
    for placement in placements:
        mapped.append(
            LayoutPlacement(
                source_id=placement.source_id,
                kind=placement.kind,
                shape=placement.shape,
                text=placement.text,
                detach_text=placement.detach_text,
                box=_round_box(box_mapper(placement.box)),
                text_box=(
                    _round_box(box_mapper(placement.text_box))
                    if placement.text_box is not None
                    else None
                ),
            )
        )
    return mapped


def _optimized_sizes(element: SourceElement) -> list[list[float]]:
    return [
        [
            float(run.size_pt) if run.size_pt is not None else _BODY_PT
            for run in para.runs
        ]
        for para in element.paragraphs
    ]


def _check_optimized_fit(
    element: SourceElement,
    box: Box,
    margins: tuple[float, float, float, float],
) -> bool:
    _, _, width, height = box
    left, right, top, bottom = margins
    usable_w = max(0.01, width - left - right)
    usable_h = max(0.01, height - top - bottom)
    gate_w = max(0.01, width - 0.10)
    need = 0.0
    gate_need = 0.0
    for para, para_sizes in zip(
        element.paragraphs, _optimized_sizes(element), strict=True
    ):
        if not para.runs:
            continue
        indent = max(0.0, float(para.left_indent_in or 0.0))
        need += _paragraph_height_need(
            para,
            para_sizes,
            max(0.02, usable_w - indent),
            include_spacing=True,
            space_after_pt=float(para.space_after_pt or 0.0),
        )
        gate_need += _paragraph_height_need(
            para,
            para_sizes,
            gate_w,
            include_spacing=False,
            space_after_pt=0.0,
        )
    return need <= usable_h + 0.05 and gate_need <= height + 0.10


def layout_placements_fit(placements: list[LayoutPlacement]) -> tuple[bool, str]:
    """Validate that optimized font sizes still fit mapped target-canvas boxes."""
    for placement in placements:
        if (
            placement.shape is not None
            and placement.shape.paragraphs
            and not placement.detach_text
            and not _check_optimized_fit(
                placement.shape,
                placement.box,
                _element_margins(placement.shape),
            )
        ):
            return False, f"{placement.source_id} 形状内文本在目标画布安全区域溢出"
        if placement.text is None:
            continue
        box = (
            placement.text_box
            if placement.detach_text and placement.text_box is not None
            else placement.box
        )
        if not _check_optimized_fit(
            placement.text, box, _element_margins(placement.text)
        ):
            return False, f"{placement.source_id} 文本在目标画布安全区域溢出"
    return True, ""


def _semantic_lines(element: SourceElement) -> list[str]:
    """Source text paragraphs in reading order; empty paragraphs carry no content."""
    return [para.text for para in element.paragraphs if para.text.strip()]


def _map_sparse_box(
    box: tuple[float, float, float, float],
    source_w: float,
    source_h: float,
    canvas_w: float,
    canvas_h: float,
) -> tuple[float, float, float, float]:
    """Aspect-fit + centered box mapping matching layout box_mapper semantics."""
    left_in, top_in, width_in, height_in = box
    if source_w <= 0 or source_h <= 0:
        scale = 1.0
    else:
        scale = min(canvas_w / source_w, canvas_h / source_h)
    offset_x = (canvas_w - source_w * scale) / 2.0
    offset_y = (canvas_h - source_h * scale) / 2.0
    left = min(max(0.0, offset_x + left_in * scale), max(0.0, canvas_w - 0.2))
    top = min(max(0.0, offset_y + top_in * scale), max(0.0, canvas_h - 0.2))
    width = max(0.2, min(width_in * scale, canvas_w - left))
    height = max(0.2, min(height_in * scale, canvas_h - top))
    return left, top, width, height


def _rendered_pt(base_size: float, sx: float, sy: float, min_pt: int) -> int:
    return max(min_pt, round(base_size * min(sx, sy)))


def _sparse_entry(
    element: SourceElement,
    role: str,
    after_sizes: list[float],
    *,
    font_normalized: bool = True,
    spacing_normalized: bool = True,
) -> dict[str, Any]:
    if role == "empty":
        return {
            "source_id": element.id,
            "kind": element.kind,
            "role": role,
            "detach_text": False,
            "text_box": None,
            "font_normalized": False,
            "size_changed": False,
            "spacing_normalized": False,
            "contrast_fixed": False,
            "sizes_before_pt": [],
            "sizes_after_pt": [],
            "actions": [],
        }
    before_sizes = sorted(
        {
            round(float(run.size_pt), 2)
            for para in element.paragraphs
            for run in para.runs
            if run.size_pt is not None
        }
    )
    after = sorted({round(float(value), 2) for value in after_sizes})
    changed = before_sizes != after
    actions: list[str] = ["redesign_layout"]
    if font_normalized:
        actions.append("font_normalize")
    if changed:
        actions.append("size_projection")
    if spacing_normalized:
        actions.append("spacing_normalize")
    return {
        "source_id": element.id,
        "kind": element.kind,
        "role": role,
        "detach_text": False,
        "text_box": None,
        "font_normalized": font_normalized,
        "size_changed": changed,
        "spacing_normalized": spacing_normalized,
        "contrast_fixed": False,
        "sizes_before_pt": before_sizes,
        "sizes_after_pt": after,
        "actions": actions,
    }


def _sparse_rendered_decorations(
    skeleton: str, item_count: int, has_claim: bool
) -> int:
    """Count non-text decorative shapes actually rendered by the sparse skeleton."""
    if skeleton == COVER_OPTIMIZE_SKELETON:
        # vertical accent bar + bottom horizontal rule
        return 2
    if skeleton == SUMMARY_OPTIMIZE_SKELETON:
        # title accent bar + per-item accent bars + dividers between rows
        count = 1 + item_count + max(0, item_count - 1)
        if item_count == 0 and not has_claim:
            # title-only summary divider rule
            count += 1
        return count
    return 0


def _sparse_stats(
    elements: list[SourceElement],
    entries: list[dict[str, Any]],
    *,
    skeleton: str,
    item_count: int,
    has_claim: bool,
) -> dict[str, int]:
    rendered = [entry for entry in entries if entry["role"] != "empty"]
    return {
        "elements": len(elements),
        "text_elements": sum(1 for element in elements if element.kind == "text"),
        "font_normalized": sum(1 for entry in rendered if entry["font_normalized"]),
        "size_changed": sum(1 for entry in rendered if entry["size_changed"]),
        "spacing_normalized": sum(
            1 for entry in rendered if entry["spacing_normalized"]
        ),
        "contrast_fixed": 0,
        "detached_text": 0,
        "decorations": _sparse_rendered_decorations(
            skeleton, item_count, has_claim
        ),
    }


def _build_sparse_page_spec(
    slide: SourceSlide,
    canvas_w: float,
    canvas_h: float,
    source_width_in: float | None = None,
    source_height_in: float | None = None,
    *,
    theme: Theme | None = None,
) -> tuple[dict[str, Any] | None, str]:
    """Deterministic semantic rebuild for text-only sparse cover/summary pages."""
    resolved_theme = theme if theme is not None else Theme()
    scale = resolved_theme.scale
    min_pt = resolved_theme.layout.min_font_pt
    sx = canvas_w / SLIDE_WIDTH_IN
    sy = canvas_h / SLIDE_HEIGHT_IN
    source_w = (
        source_width_in if source_width_in and source_width_in > 0 else canvas_w
    )
    source_h = (
        source_height_in if source_height_in and source_height_in > 0 else canvas_h
    )
    elements = slide.flat_elements()
    non_text = [element for element in elements if element.kind != "text"]
    if non_text:
        return None, (
            f"含非文本对象（{non_text[0].kind}），不能进入稀疏语义重排"
        )
    if any(element.unsupported_reason or element.degradation_note for element in elements):
        return None, "含不支持/降级对象，不能进入稀疏语义重排"
    background_state = getattr(slide, "background_state", "absent")
    if background_state not in ("absent", "solid"):
        return None, (
            "源页/版式/母版背景为图片/渐变/样式引用等不可安全重建的背景艺术"
            f"（{background_state}），跳过稀疏重排以保留原背景"
        )
    nonempty = [
        element
        for element in elements
        if element.all_text().strip()
    ]
    if not nonempty:
        return None, "无有效文本"
    mapped_boxes: dict[str, tuple[float, float, float, float]] = {}
    for element in nonempty:
        box = _element_box(element)
        if box is None:
            return None, f"元素缺少几何信息：{element.id}"
        mapped_boxes[element.id] = _map_sparse_box(
            box, source_w, source_h, canvas_w, canvas_h
        )
    roles: dict[str, str] = {
        element.id: "empty"
        for element in elements
        if not element.all_text().strip()
    }
    after_by_id: dict[str, list[float]] = {}
    base_spec: dict[str, Any]
    if slide.role_hint == "cover":
        title_element = sorted(
            nonempty,
            key=lambda element: (
                -_max_font_size(element),
                mapped_boxes[element.id][1],
                mapped_boxes[element.id][0],
                element.id,
            ),
        )[0]
        title_lines = _semantic_lines(title_element)
        if not title_lines:
            return None, "cover 标题无有效文本"
        title_base, title_fits = fit_rendered_lines(
            title_lines,
            scale.cover_title,
            COVER_LAYOUT["title_w"],
            COVER_LAYOUT["title_h"],
            sx=sx,
            sy=sy,
            min_size=min_pt,
            prefer_single_line=True,
        )
        if not title_fits:
            return None, "cover 标题超出骨架容量"
        roles[title_element.id] = "title"
        after_by_id[title_element.id] = [
            float(_rendered_pt(title_base, sx, sy, min_pt))
        ]
        others = sorted(
            (element for element in nonempty if element is not title_element),
            key=lambda element: (
                mapped_boxes[element.id][1],
                mapped_boxes[element.id][0],
                element.id,
            ),
        )
        upper = [
            element
            for element in others
            if mapped_boxes[element.id][1] < canvas_h / 2.0
        ]
        lower = [element for element in others if element not in upper]
        subtitle_element: SourceElement | None = None
        meta_elements: list[SourceElement]
        if upper:
            subtitle_element = upper[0]
            meta_elements = upper[1:] + lower
        else:
            meta_elements = others
        subtitle_lines: list[str] = []
        if subtitle_element is not None:
            subtitle_lines = _semantic_lines(subtitle_element)
            if not subtitle_lines:
                return None, "cover 副标题无有效文本"
            subtitle_base, subtitle_fits = fit_rendered_lines(
                subtitle_lines,
                scale.cover_sub,
                COVER_LAYOUT["subtitle_w"],
                COVER_LAYOUT["subtitle_h"],
                sx=sx,
                sy=sy,
                min_size=min_pt,
            )
            if not subtitle_fits:
                return None, "cover 副标题超出骨架容量"
            roles[subtitle_element.id] = "subtitle"
            after_by_id[subtitle_element.id] = [
                float(_rendered_pt(subtitle_base, sx, sy, min_pt))
            ]
        meta_items: list[dict[str, Any]] = []
        meta_lines: list[str] = []
        for element in meta_elements:
            lines = _semantic_lines(element)
            if not lines:
                return None, f"cover 元信息无有效文本：{element.id}"
            meta_items.append({"name": "\n".join(lines), "desc": None})
            meta_lines.extend(lines)
        if len(meta_lines) > int(COVER_LAYOUT["meta_max_lines"]):
            return None, (
                f"cover 元信息超过骨架容量（最多 "
                f"{int(COVER_LAYOUT['meta_max_lines'])} 行）"
            )
        meta_base = 0.0
        if meta_lines:
            meta_base, meta_fits = fit_rendered_lines(
                meta_lines,
                scale.section_label,
                COVER_LAYOUT["meta_w"],
                COVER_LAYOUT["meta_h"],
                sx=sx,
                sy=sy,
                min_size=min_pt,
            )
            if not meta_fits:
                return None, "cover 元信息超出骨架容量"
        meta_pt = float(_rendered_pt(meta_base, sx, sy, min_pt)) if meta_lines else 0.0
        for element in meta_elements:
            roles[element.id] = "meta"
            after_by_id[element.id] = [meta_pt]
        base_spec = {
            "skeleton": COVER_OPTIMIZE_SKELETON,
            "mode": SPARSE_OPTIMIZE_MODE,
            "title": "\n".join(title_lines),
            "subtitle": "\n".join(subtitle_lines) if subtitle_lines else None,
            "items": meta_items,
            "claim": None,
            "reason": SPARSE_OPTIMIZE_REASON + "（封面：标题/副标题/元信息）",
        }
    elif slide.role_hint == "summary":
        ordered = sorted(
            nonempty,
            key=lambda element: (
                mapped_boxes[element.id][1],
                mapped_boxes[element.id][0],
                element.id,
            ),
        )
        title_element = ordered[0]
        point_elements = ordered[1:]
        if len(point_elements) > int(SUMMARY_LAYOUT["items_max"]):
            return None, (
                f"summary 要点超过骨架容量（最多 "
                f"{int(SUMMARY_LAYOUT['items_max'])} 条）"
            )
        title_lines = _semantic_lines(title_element)
        if not title_lines:
            return None, "summary 标题无有效文本"
        title_base, title_fits = fit_rendered_lines(
            title_lines,
            scale.page_title,
            SUMMARY_LAYOUT["title_w"],
            SUMMARY_LAYOUT["title_h"],
            sx=sx,
            sy=sy,
            min_size=min_pt,
            prefer_single_line=True,
        )
        if not title_fits:
            return None, "summary 标题超出骨架容量"
        roles[title_element.id] = "title"
        after_by_id[title_element.id] = [
            float(_rendered_pt(title_base, sx, sy, min_pt))
        ]
        row_h, _, _, _ = summary_row_geometry(
            len(point_elements), has_subtitle=False, has_claim=False
        )
        point_items: list[dict[str, Any]] = []
        for element in point_elements:
            lines = _semantic_lines(element)
            if not lines:
                return None, f"summary 要点无有效文本：{element.id}"
            name = lines[0]
            desc = "\n".join(lines[1:]) if len(lines) > 1 else None
            name_lines = split_text_lines(name)
            name_base, name_fits = fit_rendered_lines(
                name_lines,
                scale.item_name + 2,
                SUMMARY_LAYOUT["text_w"],
                SUMMARY_LAYOUT["name_h"],
                sx=sx,
                sy=sy,
                min_size=min_pt,
            )
            if not name_fits:
                return None, "summary 要点文本超出骨架容量"
            sizes_after = [float(_rendered_pt(name_base, sx, sy, min_pt))]
            if desc:
                desc_h = row_h - SUMMARY_LAYOUT["name_h"] - SUMMARY_LAYOUT["desc_gap"]
                if desc_h < SUMMARY_LAYOUT["desc_h_min"]:
                    return None, "summary 要点与说明超出骨架容量"
                desc_lines = split_text_lines(desc)
                desc_base, desc_fits = fit_rendered_lines(
                    desc_lines,
                    scale.body,
                    SUMMARY_LAYOUT["text_w"],
                    desc_h,
                    sx=sx,
                    sy=sy,
                    min_size=min_pt,
                )
                if not desc_fits:
                    return None, "summary 要点说明超出骨架容量"
                sizes_after.append(float(_rendered_pt(desc_base, sx, sy, min_pt)))
            point_items.append({"name": name, "desc": desc})
            roles[element.id] = "point"
            after_by_id[element.id] = sizes_after
        base_spec = {
            "skeleton": SUMMARY_OPTIMIZE_SKELETON,
            "mode": SPARSE_OPTIMIZE_MODE,
            "title": "\n".join(title_lines),
            "subtitle": None,
            "items": point_items,
            "claim": None,
            "reason": SPARSE_OPTIMIZE_REASON + "（结论：标题/结论要点）",
        }
    else:
        return None, (
            "稀疏语义重排仅支持 cover/summary 角色，"
            f"收到角色：{slide.role_hint!r}"
        )
    entries = [
        _sparse_entry(
            element,
            roles[element.id],
            after_by_id.get(element.id, []),
            font_normalized=roles[element.id] != "empty",
            spacing_normalized=roles[element.id] != "empty",
        )
        for element in elements
    ]
    base_spec["roles"] = roles
    base_spec["elements"] = entries
    base_spec["stats"] = _sparse_stats(
        elements,
        entries,
        skeleton=str(base_spec["skeleton"]),
        item_count=len(base_spec["items"]),
        has_claim=bool(base_spec.get("claim")),
    )
    return base_spec, ""


def _native_font_sizes_before(element: SourceElement) -> list[float]:
    sizes: set[float] = set()
    if element.kind == "table":
        for row in element.table_cell_styles:
            for style in row:
                if style.font_size_pt is not None:
                    sizes.add(round(float(style.font_size_pt), 2))
    elif element.kind == "chart" and element.chart_font_size_pt is not None:
        sizes.add(round(float(element.chart_font_size_pt), 2))
    return sorted(sizes)


def _native_page_needs_optimization(slide: SourceSlide) -> bool:
    elements = slide.flat_elements()
    native = [
        element
        for element in elements
        if element.kind in ("table", "chart", "picture")
    ]
    if not native:
        return False
    for element in elements:
        if element.kind in ("text", "autoshape"):
            for para in element.paragraphs:
                for run in para.runs:
                    if not run.text.strip():
                        continue
                    if run.font_name is None or not is_font_family_allowed(run.font_name):
                        return True
                    if run.size_pt is None or run.size_pt < 13:
                        return True
        elif element.kind == "table":
            for row in element.table_cell_styles:
                for style in row:
                    if style.font_name is not None and not is_font_family_allowed(
                        style.font_name
                    ):
                        return True
                    if style.font_size_pt is not None and style.font_size_pt < 13:
                        return True
                    if any(
                        value is not None
                        for value in (
                            style.fill_hex,
                            style.color_hex,
                            style.font_name,
                            style.font_size_pt,
                            style.bold,
                            style.italic,
                            style.alignment,
                        )
                    ):
                        return True
        elif element.kind in ("chart", "picture"):
            return True
    text_elements = [
        element
        for element in elements
        if element.kind in ("text", "autoshape") and element.all_text().strip()
    ]
    boxes: dict[str, Box] = {}
    for element in text_elements:
        box = _element_box(element)
        if box is None:
            continue
        boxes[element.id] = box
        usable_w = max(0.05, box[2] - 0.10)
        need = 0.0
        for para in element.paragraphs:
            if not para.runs:
                continue
            size = max(
                (run.size_pt for run in para.runs if run.size_pt is not None),
                default=_UNKNOWN_FONT_PT,
            )
            em_width = sum(_char_em(ch) * size / 72.0 for ch in para.text)
            lines = max(1, math.ceil(em_width / usable_w))
            need += lines * size * 1.28 / 72.0
        if need > box[3] + 0.10:
            return True
    ids = list(boxes)
    for index, first_id in enumerate(ids):
        for second_id in ids[index + 1 :]:
            if _intersection_area(boxes[first_id], boxes[second_id]) > _OVERLAP_MIN_AREA:
                return True
    return False


def _lines_need_height(lines: list[str], size_pt: float, box_w: float) -> float:
    usable_w = max(0.05, box_w - 0.10)
    need = 0.0
    for line in lines:
        if not line.strip():
            continue
        em_width = sum(_char_em(ch) * size_pt / 72.0 for ch in line)
        count = max(1, math.ceil(em_width / usable_w))
        need += count * size_pt * 1.28 / 72.0
    return need


def _semantic_text_copy(
    element: SourceElement,
    box: Box,
    *,
    base_pt: float,
    min_pt: int,
    color_hex: str,
    background_hex: str,
    prefer_single_line: bool = False,
    force_bold: bool | None = None,
) -> tuple[SourceElement | None, dict[str, Any], str]:
    lines = _semantic_lines(element)
    if not lines:
        return None, {}, f"文本无有效内容：{element.id}"
    chosen, fits = fit_text_lines(
        lines,
        box,
        base_pt=base_pt,
        min_pt=min_pt,
        prefer_single_line=prefer_single_line,
    )
    if not fits:
        return None, {}, f"文本超出安全区域容量：{element.id}"
    copy = deepcopy(element)
    before_sizes = sorted(
        {
            round(float(run.size_pt), 2)
            for para in element.paragraphs
            for run in para.runs
            if run.size_pt is not None
        }
    )
    font_normalized = False
    spacing_normalized = False
    contrast_fixed = False
    after_sizes: set[float] = set()
    copy.text_margin_left_in = 0.0
    copy.text_margin_right_in = 0.0
    copy.text_margin_top_in = 0.0
    copy.text_margin_bottom_in = 0.0
    copy.text_anchor = "t"
    for para in copy.paragraphs:
        if para.line_spacing_pct != 100.0 or para.line_spacing_pt is not None:
            spacing_normalized = True
        para.line_spacing_pct = 100.0
        para.line_spacing_pt = None
        if para.space_before_pt != 0.0 or para.space_before_pct is not None:
            spacing_normalized = True
        para.space_before_pt = 0.0
        para.space_before_pct = None
        if para.space_after_pt != 0.0 or para.space_after_pct is not None:
            spacing_normalized = True
        para.space_after_pt = 0.0
        para.space_after_pct = None
        para.alignment = "l"
        for run in para.runs:
            if run.font_name != FONT_FAMILY:
                font_normalized = True
            run.font_name = FONT_FAMILY
            run.size_pt = float(chosen)
            after_sizes.add(float(chosen))
            if force_bold is not None:
                run.bold = force_bold
            original_color = run.color_hex.upper() if run.color_hex else None
            safe, changed = _contrast_safe_color(
                color_hex.upper(),
                background_hex.upper(),
                size_pt=float(chosen),
                bold=bool(run.bold),
            )
            if original_color is not None and original_color != safe.upper():
                contrast_fixed = True
            elif changed:
                contrast_fixed = True
            run.color_hex = safe.upper()
    meta = {
        "sizes_before_pt": before_sizes,
        "sizes_after_pt": sorted(after_sizes),
        "font_normalized": font_normalized,
        "size_changed": before_sizes != sorted(after_sizes),
        "spacing_normalized": spacing_normalized,
        "contrast_fixed": contrast_fixed,
    }
    return copy, meta, ""


def _compute_native_content_optimization(
    slide: SourceSlide,
    canvas_w: float,
    canvas_h: float,
    *,
    source_width_in: float | None = None,
    source_height_in: float | None = None,
    theme: Theme | None = None,
) -> tuple[dict[str, Any] | None, list[LayoutPlacement], str]:
    resolved_theme = theme if theme is not None else Theme()
    scale = resolved_theme.scale
    palette = resolved_theme.palette
    min_pt = min_font_pt(resolved_theme)
    sx = canvas_w / SLIDE_WIDTH_IN
    sy = canvas_h / SLIDE_HEIGHT_IN
    font_scale = min(sx, sy)
    source_w = source_width_in if source_width_in and source_width_in > 0 else canvas_w
    source_h = source_height_in if source_height_in and source_height_in > 0 else canvas_h

    def lx(key: str) -> float:
        return native_layout_value(key) * sx

    def ly(key: str) -> float:
        return native_layout_value(key) * sy

    elements = slide.flat_elements()
    if not elements:
        return None, [], "页面无元素"
    if slide.role_hint != "content":
        return None, [], "原生内容语义重排仅支持 content 角色"
    native_elements = [
        element
        for element in elements
        if element.kind in ("table", "chart", "picture")
    ]
    if not native_elements:
        return None, [], "无原生表格/图表/图片对象"
    for element in elements:
        if element.kind not in ("text", "table", "chart", "picture"):
            return None, [], f"含其他对象（{element.kind}），保留原版式"
        if element.unsupported_reason or element.degradation_note:
            return None, [], "含不支持/降级对象"
        if _element_box(element) is None:
            return None, [], f"元素缺少几何信息：{element.id}"

    background_state = getattr(slide, "background_state", "absent")
    if background_state not in ("absent", "solid"):
        return None, [], (
            f"源页背景为 {background_state}，跳过原生语义重排以保留原背景"
        )
    background_hex = (slide.background_hex or "FFFFFF").upper()
    if _luminance(background_hex) < 0.35:
        return None, [], "深色背景页暂不自动语义重排（保留原版式）"

    mapped_boxes: dict[str, Box] = {}
    for element in elements:
        box = _element_box(element)
        assert box is not None
        mapped_boxes[element.id] = _map_sparse_box(
            box, source_w, source_h, canvas_w, canvas_h
        )
    text_elements = [
        element
        for element in elements
        if element.kind == "text" and element.all_text().strip()
    ]
    if not text_elements:
        return None, [], "缺少标题文本，无法语义重排"
    ordered_texts = sorted(
        text_elements,
        key=lambda element: (
            mapped_boxes[element.id][1],
            mapped_boxes[element.id][0],
            -_max_font_size(element),
            element.id,
        ),
    )
    title_element = ordered_texts[0]
    other_texts = [
        element for element in text_elements if element.id != title_element.id
    ]
    empty_texts = [
        element
        for element in elements
        if element.kind == "text" and not element.all_text().strip()
    ]

    decos: list[LayoutPlacement] = []
    panels: list[LayoutPlacement] = []
    natives: list[LayoutPlacement] = []
    texts: list[LayoutPlacement] = []
    roles: dict[str, str] = {}
    entries_by_id: dict[str, dict[str, Any]] = {}
    stats: dict[str, int] = {
        "elements": len(elements),
        "text_elements": len(text_elements),
        "font_normalized": 0,
        "size_changed": 0,
        "spacing_normalized": 0,
        "contrast_fixed": 0,
        "detached_text": 0,
        "decorations": 0,
        "native_objects": len(native_elements),
    }

    def add_decoration(
        key: str,
        box: Box,
        shape_type: str,
        fill_hex: str,
        *,
        target: list[LayoutPlacement],
        adjustments: list[float] | None = None,
    ) -> None:
        deco = SourceElement(
            id=f"__deco__:{key}",
            kind="autoshape",
            name=key,
            left_in=round(box[0], 4),
            top_in=round(box[1], 4),
            width_in=round(box[2], 4),
            height_in=round(box[3], 4),
            auto_shape_type=shape_type,
            fill_color=fill_hex.upper(),
            line_color=None,
            effect_none=True,
            adjustments=list(adjustments or []),
        )
        target.append(
            LayoutPlacement(
                source_id=deco.id,
                kind="autoshape",
                shape=deco,
                text=None,
                detach_text=False,
                box=box,
            )
        )

    def register_text(
        element: SourceElement,
        role: str,
        box: Box,
        *,
        base_pt: float,
        color_hex: str,
        background_hex: str,
        prefer_single_line: bool = False,
        force_bold: bool | None = None,
        target: list[LayoutPlacement] | None = None,
    ) -> str:
        copy, meta, error = _semantic_text_copy(
            element,
            box,
            base_pt=base_pt,
            min_pt=min_pt,
            color_hex=color_hex,
            background_hex=background_hex,
            prefer_single_line=prefer_single_line,
            force_bold=force_bold,
        )
        if copy is None:
            return error
        actions: list[str] = []
        if meta["font_normalized"]:
            actions.append("font_normalize")
            stats["font_normalized"] += 1
        if meta["size_changed"]:
            actions.append("size_projection")
            stats["size_changed"] += 1
        if meta["spacing_normalized"]:
            actions.append("spacing_normalize")
            stats["spacing_normalized"] += 1
        if meta["contrast_fixed"]:
            actions.append("contrast_fix")
            stats["contrast_fixed"] += 1
        roles[element.id] = role
        entries_by_id[element.id] = {
            "source_id": element.id,
            "kind": element.kind,
            "role": role,
            "detach_text": False,
            "text_box": None,
            "font_normalized": meta["font_normalized"],
            "size_changed": meta["size_changed"],
            "spacing_normalized": meta["spacing_normalized"],
            "contrast_fixed": meta["contrast_fixed"],
            "sizes_before_pt": meta["sizes_before_pt"],
            "sizes_after_pt": meta["sizes_after_pt"],
            "actions": actions,
        }
        (target if target is not None else texts).append(
            LayoutPlacement(
                source_id=element.id,
                kind=element.kind,
                shape=None,
                text=copy,
                detach_text=False,
                box=box,
            )
        )
        return ""

    def register_table(element: SourceElement, box: Box) -> str:
        base_pt = scaled_font_pt(scale.body, font_scale, min_pt)
        fitted = fit_table_font_size(
            element, box, min_pt=min_pt, base_pt=base_pt
        )
        if fitted is None:
            return f"表格内容超出安全区域，无法保持投影级字号：{element.id}"
        font_pt = float(fitted)
        style_items = [
            style
            for row in element.table_cell_styles
            for style in row
        ]
        source_fonts = [
            style.font_name
            for style in style_items
            if style.font_name is not None
        ]
        font_normalized = not source_fonts or any(
            name != FONT_FAMILY or not is_font_family_allowed(name)
            for name in source_fonts
        )
        before_sizes = _native_font_sizes_before(element)
        size_changed = before_sizes != [font_pt]
        actions = ["preserve_native", "theme_normalize"]
        if font_normalized:
            actions.append("font_normalize")
            stats["font_normalized"] += 1
        if size_changed:
            actions.append("size_projection")
            stats["size_changed"] += 1
        roles[element.id] = "native_table"
        entries_by_id[element.id] = {
            "source_id": element.id,
            "kind": "table",
            "role": "native_table",
            "detach_text": False,
            "text_box": None,
            "font_normalized": font_normalized,
            "size_changed": size_changed,
            "spacing_normalized": False,
            "contrast_fixed": False,
            "sizes_before_pt": before_sizes,
            "sizes_after_pt": [font_pt],
            "actions": actions,
        }
        natives.append(
            LayoutPlacement(
                source_id=element.id,
                kind="table",
                shape=deepcopy(element),
                text=None,
                detach_text=False,
                box=box,
            )
        )
        return ""

    def register_chart(element: SourceElement, box: Box) -> str:
        if box[2] < 2.0 or box[3] < 1.6:
            return f"图表可用区域过小：{element.id}"
        font_pt = float(chart_font_pt(resolved_theme, box))
        before_sizes = _native_font_sizes_before(element)
        font_normalized = (
            element.chart_font_name is None
            or element.chart_font_name != FONT_FAMILY
            or not is_font_family_allowed(element.chart_font_name)
        )
        size_changed = before_sizes != [font_pt]
        actions = ["preserve_native", "theme_normalize"]
        if font_normalized:
            actions.append("font_normalize")
            stats["font_normalized"] += 1
        if size_changed:
            actions.append("size_projection")
            stats["size_changed"] += 1
        roles[element.id] = "native_chart"
        entries_by_id[element.id] = {
            "source_id": element.id,
            "kind": "chart",
            "role": "native_chart",
            "detach_text": False,
            "text_box": None,
            "font_normalized": font_normalized,
            "size_changed": size_changed,
            "spacing_normalized": False,
            "contrast_fixed": False,
            "sizes_before_pt": before_sizes,
            "sizes_after_pt": [font_pt],
            "actions": actions,
        }
        natives.append(
            LayoutPlacement(
                source_id=element.id,
                kind="chart",
                shape=deepcopy(element),
                text=None,
                detach_text=False,
                box=box,
            )
        )
        return ""

    def register_picture(element: SourceElement, box: Box) -> str:
        rotated_box = fit_rotated_box(
            box, float(element.rotation_deg or 0.0), canvas_w, canvas_h
        )
        roles[element.id] = "native_picture"
        entries_by_id[element.id] = {
            "source_id": element.id,
            "kind": "picture",
            "role": "native_picture",
            "detach_text": False,
            "text_box": None,
            "font_normalized": False,
            "size_changed": False,
            "spacing_normalized": False,
            "contrast_fixed": False,
            "sizes_before_pt": [],
            "sizes_after_pt": [],
            "actions": ["preserve_native"],
        }
        natives.append(
            LayoutPlacement(
                source_id=element.id,
                kind="picture",
                shape=deepcopy(element),
                text=None,
                detach_text=False,
                box=rotated_box,
            )
        )
        return ""

    # Shared page header: accent bar + semantic title.
    add_decoration(
        "header-bar",
        (
            lx("header_bar_x"),
            ly("header_bar_y"),
            lx("header_bar_w"),
            ly("header_bar_h"),
        ),
        "RECTANGLE",
        palette.blue,
        target=decos,
    )
    title_box = (
        lx("title_x"),
        ly("title_y"),
        lx("title_w"),
        ly("title_h"),
    )
    title_error = register_text(
        title_element,
        "title",
        title_box,
        base_pt=scaled_font_pt(scale.page_title, font_scale, min_pt),
        color_hex=palette.dark,
        background_hex=background_hex,
        prefer_single_line=True,
        force_bold=True,
    )
    if title_error:
        return None, [], f"标题无法安全放置：{title_error}"

    layout_kind = "table-chart-grid"
    media_mode = (
        len(native_elements) == 1 and native_elements[0].kind == "picture"
    )
    if media_mode:
        layout_kind = "picture-text"
        picture = native_elements[0]
        picture_box = (
            lx("media_picture_x"),
            ly("media_picture_y"),
            lx("media_picture_w"),
            ly("media_picture_h"),
        )
        threshold = (
            mapped_boxes[picture.id][1] + mapped_boxes[picture.id][3] - 0.20
        )
        caption_candidates = [
            element
            for element in other_texts
            if mapped_boxes[element.id][1] >= threshold
        ]
        caption_ids = {element.id for element in caption_candidates}
        right_candidates = [
            element for element in other_texts if element.id not in caption_ids
        ]
        body_element: SourceElement | None = None
        key_elements: list[SourceElement] = []
        caption_elements = sorted(
            caption_candidates,
            key=lambda element: (
                mapped_boxes[element.id][1],
                mapped_boxes[element.id][0],
                element.id,
            ),
        )
        if right_candidates:
            ordered_right = sorted(
                right_candidates,
                key=lambda element: (
                    -len(element.all_text()),
                    mapped_boxes[element.id][1],
                    mapped_boxes[element.id][0],
                    element.id,
                ),
            )
            body_element = ordered_right[0]
            key_elements = sorted(
                ordered_right[1:],
                key=lambda element: (
                    mapped_boxes[element.id][1],
                    mapped_boxes[element.id][0],
                    element.id,
                ),
            )
        if body_element is not None or key_elements:
            panel_box = (
                lx("media_panel_x"),
                ly("media_panel_y"),
                lx("media_panel_w"),
                ly("media_panel_h"),
            )
            add_decoration(
                "media-panel",
                panel_box,
                "ROUNDED_RECTANGLE",
                palette.tint,
                target=panels,
                adjustments=[0.06],
            )
            inner_left = lx("media_body_x")
            inner_w = lx("media_body_w")
            inner_top = panel_box[1] + ly("panel_pad")
            inner_bottom = panel_box[1] + panel_box[3] - ly("panel_pad")
            cursor_y = inner_top
            key_gap = ly("media_key_gap")
            base_key = scaled_font_pt(scale.item_name, font_scale, min_pt)
            for key_element in key_elements:
                lines = _semantic_lines(key_element)
                if not lines:
                    return None, [], f"要点无有效文本：{key_element.id}"
                key_h = ly("media_key_h")
                available = inner_bottom - cursor_y
                if available <= 0.2:
                    return None, [], "要点区域超出可用高度"
                key_box = (inner_left, cursor_y, inner_w, min(key_h, available))
                chosen, fits = fit_text_lines(
                    lines,
                    key_box,
                    base_pt=base_key,
                    min_pt=min_pt,
                    prefer_single_line=True,
                )
                if not fits:
                    needed = (
                        _lines_need_height(lines, min_pt, inner_w)
                        + ly("text_box_pad")
                    )
                    key_h = min(max(key_h, needed), available)
                    key_box = (inner_left, cursor_y, inner_w, key_h)
                    chosen, fits = fit_text_lines(
                        lines,
                        key_box,
                        base_pt=base_key,
                        min_pt=min_pt,
                        prefer_single_line=True,
                    )
                if not fits:
                    return None, [], f"要点文本超出安全区域容量：{key_element.id}"
                error = register_text(
                    key_element,
                    "key",
                    key_box,
                    base_pt=base_key,
                    color_hex=palette.dark,
                    background_hex=palette.tint,
                    prefer_single_line=True,
                    force_bold=True,
                )
                if error:
                    return None, [], error
                cursor_y += key_box[3] + key_gap
            if body_element is not None:
                body_top = cursor_y + (
                    ly("media_body_gap") if key_elements else 0.0
                )
                body_bottom = inner_bottom
                body_h = body_bottom - body_top
                if body_h <= 0.35:
                    return None, [], "正文区域可用高度不足"
                body_box = (inner_left, body_top, inner_w, body_h)
                base_body = scaled_font_pt(scale.body, font_scale, min_pt)
                chosen, fits = fit_text_lines(
                    _semantic_lines(body_element),
                    body_box,
                    base_pt=base_body,
                    min_pt=min_pt,
                )
                if not fits:
                    return None, [], (
                        f"正文文本超出安全区域容量，需拆页或人工确认："
                        f"{body_element.id}"
                    )
                error = register_text(
                    body_element,
                    "body",
                    body_box,
                    base_pt=base_body,
                    color_hex=palette.dark,
                    background_hex=palette.tint,
                )
                if error:
                    return None, [], error
        if caption_elements:
            caption_left = lx("media_picture_x")
            caption_w = lx("media_caption_w")
            caption_top = ly("media_caption_y")
            caption_bottom = min(
                canvas_h - ly("media_caption_bottom_margin"),
                caption_top + ly("media_caption_h"),
            )
            cursor_y = caption_top
            caption_gap = ly("media_caption_gap")
            base_caption = scaled_font_pt(scale.caption, font_scale, min_pt)
            for caption_element in caption_elements:
                lines = _semantic_lines(caption_element)
                if not lines:
                    return None, [], f"图注无有效文本：{caption_element.id}"
                remaining = caption_bottom - cursor_y
                if remaining <= 0.15:
                    return None, [], "图注区域超出可用高度"
                probe_box = (caption_left, cursor_y, caption_w, remaining)
                chosen, fits = fit_text_lines(
                    lines,
                    probe_box,
                    base_pt=base_caption,
                    min_pt=min_pt,
                )
                if not fits:
                    return None, [], f"图注文本超出安全区域容量：{caption_element.id}"
                needed = (
                    _lines_need_height(lines, chosen, caption_w)
                    + ly("text_box_pad")
                )
                box_h = min(remaining, max(needed, ly("media_caption_min_h")))
                caption_box = (caption_left, cursor_y, caption_w, box_h)
                error = register_text(
                    caption_element,
                    "caption",
                    caption_box,
                    base_pt=base_caption,
                    color_hex=palette.mute,
                    background_hex=background_hex,
                )
                if error:
                    return None, [], error
                cursor_y += box_h + caption_gap
        error = register_picture(picture, picture_box)
        if error:
            return None, [], error
    else:
        content_x = lx("content_x")
        content_w = lx("content_w")
        content_top = ly("content_top")
        content_bottom = ly("content_bottom")
        gap = lx("gap")
        annotations = list(other_texts)
        footer_items: list[tuple[SourceElement, Box]] = []
        footer_pt = 0
        footer_top = content_bottom
        if annotations:
            max_footer_h = ly("footer_max_h")
            base_annot = scaled_font_pt(scale.section_label, font_scale, min_pt)
            count = len(annotations)
            row_w = (content_w - gap * (count - 1)) / count
            chosen_horizontal: (
                tuple[int, list[tuple[SourceElement, Box]], float] | None
            ) = None
            if row_w >= 0.8:
                for size in range(base_annot, min_pt - 1, -1):
                    needs = [
                        _lines_need_height(
                            _semantic_lines(element), float(size), row_w
                        )
                        for element in annotations
                    ]
                    max_need = max(needs)
                    row_h = max(
                        max_need + ly("text_box_pad"),
                        ly("footer_min_row_h"),
                    )
                    if row_h <= max_footer_h:
                        y = content_bottom - row_h
                        boxes = [
                            (
                                content_x + idx * (row_w + gap),
                                y,
                                row_w,
                                row_h,
                            )
                            for idx in range(count)
                        ]
                        chosen_horizontal = (
                            size,
                            list(zip(annotations, boxes, strict=True)),
                            y - ly("footer_gap"),
                        )
                        break
            if chosen_horizontal is not None:
                footer_pt, footer_items, footer_top = chosen_horizontal
            else:
                full_w = content_w
                chosen_vertical: (
                    tuple[int, list[tuple[SourceElement, Box]], float] | None
                ) = None
                for size in range(base_annot, min_pt - 1, -1):
                    needs = [
                        _lines_need_height(
                            _semantic_lines(element), float(size), full_w
                        )
                        + ly("text_box_pad")
                        for element in annotations
                    ]
                    stack_gap = ly("footer_stack_gap")
                    total = sum(needs) + stack_gap * (count - 1)
                    if total <= max_footer_h:
                        y = content_bottom - total
                        vertical_boxes: list[tuple[SourceElement, Box]] = []
                        cursor = y
                        for need, element in zip(needs, annotations, strict=True):
                            vertical_boxes.append(
                                (element, (content_x, cursor, full_w, need))
                            )
                            cursor += need + stack_gap
                        chosen_vertical = (
                            size,
                            vertical_boxes,
                            y - ly("footer_gap"),
                        )
                        break
                if chosen_vertical is None:
                    return None, [], "注释文本超出页脚安全容量"
                footer_pt, footer_items, footer_top = chosen_vertical
        area_top = content_top
        area_bottom = footer_top if footer_items else content_bottom
        area_h = area_bottom - area_top
        if area_h <= 0.6:
            return None, [], "原生对象可用区域高度不足"
        area = (content_x, area_top, content_w, area_h)
        native_count = len(native_elements)
        if native_count == 1:
            cell_boxes = [area]
        else:
            grid_cols = 2
            grid_rows = math.ceil(native_count / grid_cols)
            gap_x = lx("grid_gap_x")
            gap_y = ly("grid_gap_y")
            cell_w = (area[2] - gap_x * (grid_cols - 1)) / grid_cols
            cell_h = (area[3] - gap_y * (grid_rows - 1)) / grid_rows
            if cell_w <= 0.5 or cell_h <= 0.5:
                return None, [], "多原生对象网格可用尺寸不足"
            cell_boxes = []
            for idx in range(native_count):
                row = idx // grid_cols
                col = idx % grid_cols
                cell_boxes.append(
                    (
                        area[0] + col * (cell_w + gap_x),
                        area[1] + row * (cell_h + gap_y),
                        cell_w,
                        cell_h,
                    )
                )
        for element, cell_box in zip(native_elements, cell_boxes, strict=True):
            if element.kind == "table":
                error = register_table(element, cell_box)
                if error:
                    return None, [], error
            elif element.kind == "chart":
                pad_x = lx("panel_pad")
                pad_y = ly("panel_pad")
                panel_box = cell_box
                chart_box = inset_box(panel_box, pad_x, pad_y)
                add_decoration(
                    f"chart-panel-{element.id}",
                    panel_box,
                    "ROUNDED_RECTANGLE",
                    palette.tint,
                    target=panels,
                    adjustments=[0.04],
                )
                error = register_chart(element, chart_box)
                if error:
                    return None, [], error
            else:
                error = register_picture(element, cell_box)
                if error:
                    return None, [], error
        for element, box in footer_items:
            error = register_text(
                element,
                "note",
                box,
                base_pt=float(footer_pt),
                color_hex=palette.mute,
                background_hex=background_hex,
            )
            if error:
                return None, [], error

    for element in empty_texts:
        roles[element.id] = "empty"
        entries_by_id[element.id] = {
            "source_id": element.id,
            "kind": element.kind,
            "role": "empty",
            "detach_text": False,
            "text_box": None,
            "font_normalized": False,
            "size_changed": False,
            "spacing_normalized": False,
            "contrast_fixed": False,
            "sizes_before_pt": [],
            "sizes_after_pt": [],
            "actions": [],
        }

    missing = [element.id for element in elements if element.id not in entries_by_id]
    if missing:
        return None, [], f"语义重排遗漏元素：{', '.join(missing)}"
    placements = decos + panels + natives + texts
    for placement in placements:
        if not box_within_canvas(placement.box, canvas_w, canvas_h):
            return None, [], f"布局元素越界：{placement.source_id}"
    text_placements = [placement for placement in placements if placement.text is not None]
    for index, first in enumerate(text_placements):
        for second in text_placements[index + 1 :]:
            if _intersection_area(first.box, second.box) > _OVERLAP_MIN_AREA:
                return None, [], (
                    f"文本区域重叠无法安全消除：{first.source_id}/{second.source_id}"
                )
    stats["decorations"] = len(decos) + len(panels)
    entries = [entries_by_id[element.id] for element in elements]
    role_map = {element.id: roles.get(element.id, "empty") for element in elements}
    spec = {
        "skeleton": LAYOUT_OPTIMIZE_SKELETON,
        "mode": NATIVE_OPTIMIZE_MODE,
        "roles": role_map,
        "elements": entries,
        "stats": stats,
        "reason": f"{NATIVE_OPTIMIZE_REASON}（{layout_kind}）",
    }
    return spec, placements, ""


def _build_native_content_spec(
    slide: SourceSlide,
    canvas_w: float,
    canvas_h: float,
    *,
    source_width_in: float | None = None,
    source_height_in: float | None = None,
    theme: Theme | None = None,
) -> tuple[dict[str, Any] | None, str]:
    spec, _, reason = _compute_native_content_optimization(
        slide,
        canvas_w,
        canvas_h,
        source_width_in=source_width_in,
        source_height_in=source_height_in,
        theme=theme,
    )
    return spec, reason


def build_native_optimized_placements(
    slide: SourceSlide,
    canvas_w: float,
    canvas_h: float,
    *,
    source_width_in: float | None = None,
    source_height_in: float | None = None,
    theme: Theme | None = None,
) -> tuple[list[LayoutPlacement], str]:
    _, placements, reason = _compute_native_content_optimization(
        slide,
        canvas_w,
        canvas_h,
        source_width_in=source_width_in,
        source_height_in=source_height_in,
        theme=theme,
    )
    if reason:
        return [], reason
    return placements, ""


def build_optimized_page(
    slide: SourceSlide,
    slide_width_in: float | None = None,
    slide_height_in: float | None = None,
    *,
    preserve_theme_shapes: bool = False,
    source_width_in: float | None = None,
    source_height_in: float | None = None,
    theme: Theme | None = None,
) -> tuple[dict[str, Any] | None, str]:
    """Return deterministic optimize spec for an eligible content page.

    Text-only content pages keep the existing ``track`` redesign semantics.
    Text-only sparse cover/summary pages under ``preserve_theme_shapes`` use a
    semantic optimize spec rendered by the deterministic ``cover``/``summary``
    skeletons (all source text preserved). Pages with AUTO_SHAPE cards/color
    blocks (or multi-column text pages) use the in-place ``preserve-layout``
    optimizer that keeps original geometry/style.
    """
    width = slide_width_in if slide_width_in and slide_width_in > 0 else SLIDE_WIDTH_IN
    height = slide_height_in if slide_height_in and slide_height_in > 0 else SLIDE_HEIGHT_IN
    resolved_theme = theme if theme is not None else Theme()
    sx = width / SLIDE_WIDTH_IN
    sy = height / SLIDE_HEIGHT_IN
    font_scale = min(sx, sy)
    opt_in_layout_page = preserve_theme_shapes and slide.role_hint in (
        "cover",
        "summary",
    )
    if slide.role_hint != "content" and not opt_in_layout_page:
        return None, "仅 content 页参与骨架重排"
    elements = slide.flat_elements()
    if not elements:
        return None, "页面无元素"
    native_kinds = ("table", "chart", "picture")
    for element in elements:
        if element.kind in native_kinds:
            if preserve_theme_shapes and slide.role_hint == "content":
                if element.unsupported_reason or element.degradation_note:
                    return None, "含不支持/降级对象"
                continue
            return None, f"含非文本对象（{element.kind}）"
        if element.kind not in ("text", "autoshape"):
            return None, f"含非文本对象（{element.kind}）"
        if not preserve_theme_shapes and element.kind != "text":
            return None, f"含非文本对象（{element.kind}）"
        if element.unsupported_reason or element.degradation_note:
            return None, "含不支持/降级对象"
    native_elements = [
        element for element in elements if element.kind in native_kinds
    ]
    has_autoshape = any(element.kind == "autoshape" for element in elements)
    multicolumn = _is_multicolumn_text_layout(elements)
    all_text_only = all(element.kind == "text" for element in elements)
    if preserve_theme_shapes and slide.role_hint == "content" and native_elements:
        if has_autoshape or multicolumn:
            layout_spec, layout_reason = build_layout_optimized_page(
                slide, allow_native=True, theme=resolved_theme
            )
            if layout_spec is not None:
                return layout_spec, ""
            return None, layout_reason
        if _native_page_needs_optimization(slide):
            native_spec, native_reason = _build_native_content_spec(
                slide,
                width,
                height,
                source_width_in=source_width_in,
                source_height_in=source_height_in,
                theme=resolved_theme,
            )
            if native_spec is not None:
                return native_spec, ""
            return None, native_reason
        return None, f"含非文本对象（{native_elements[0].kind}）"
    if (
        preserve_theme_shapes
        and slide.role_hint in ("cover", "summary")
        and all_text_only
        and not multicolumn
    ):
        sparse_spec, sparse_reason = _build_sparse_page_spec(
            slide,
            width,
            height,
            source_width_in=source_width_in,
            source_height_in=source_height_in,
            theme=resolved_theme,
        )
        if sparse_spec is not None:
            return sparse_spec, ""
        layout_spec, layout_reason = build_layout_optimized_page(slide)
        if layout_spec is not None:
            return layout_spec, ""
        combined = sparse_reason
        if layout_reason and layout_reason not in combined:
            combined = (
                f"{combined}；{layout_reason}" if combined else layout_reason
            )
        return None, combined
    if preserve_theme_shapes and (
        has_autoshape or multicolumn or slide.role_hint in ("cover", "summary")
    ):
        layout_spec, layout_reason = build_layout_optimized_page(slide)
        if layout_spec is not None:
            return layout_spec, ""
        return None, layout_reason
    nonempty = [element for element in elements if element.all_text().strip()]
    if not nonempty:
        return None, "无有效文本"
    if any(element.top_in is None or element.left_in is None for element in nonempty):
        return None, "缺少元素位置信息，无法确定标题/结论语义"
    by_position = sorted(
        nonempty, key=lambda element: (element.top_in, element.left_in, element.id)
    )
    title_element = by_position[0]
    # Runs without explicit size inherit theme/body default; use projection body
    # default (18pt) as conservative fallback instead of skipping hierarchy check.
    title_size = _max_font_size(title_element) or _UNKNOWN_FONT_PT
    runner_size = max(
        ((_max_font_size(element) or _UNKNOWN_FONT_PT) for element in by_position[1:]),
        default=_UNKNOWN_FONT_PT,
    )
    if title_size < runner_size * 1.2:
        return None, "标题字号相对正文无明显优势，无法确定标题"
    title_paras = _paragraph_texts(title_element)
    title = " ".join(title_paras)
    body_elements = by_position[1:]
    min_body = int(TRACK_LAYOUT["min_body_items"])
    max_body = int(TRACK_LAYOUT["max_body_items"])
    if len(body_elements) < min_body:
        return None, f"正文条目不足（需 {min_body}–{max_body} 条：轨迹 + 1 条结论带）"
    if len(body_elements) > max_body:
        return None, f"正文条目超过 track 容量上限（含结论带最多 {max_body} 条）"
    body_tops = [float(element.top_in or 0.0) for element in body_elements]
    if body_tops[-1] <= max(body_tops[:-1]):
        return None, "结论条目需位于正文底部（缺少视觉线索）"
    items: list[dict[str, Any]] = []
    roles: dict[str, str] = {element.id: "empty" for element in elements}
    roles[title_element.id] = "title"
    for element in body_elements[:-1]:
        paras = _paragraph_texts(element)
        if not paras:
            continue
        desc = " ".join(paras[1:]) if len(paras) > 1 else None
        items.append({"name": paras[0], "desc": desc})
        roles[element.id] = "track"
    if not items:
        return None, "正文无有效文本"
    last_paras = _paragraph_texts(body_elements[-1])
    if not last_paras:
        return None, "结论条目无有效文本"
    roles[body_elements[-1].id] = "claim"
    claim_main = last_paras[0]
    claim_sub = " ".join(last_paras[1:]) if len(last_paras) > 1 else None
    claim = f"{claim_main}\n{claim_sub}" if claim_sub else claim_main
    theme = resolved_theme
    scale = theme.scale
    min_pt = theme.layout.min_font_pt

    def fits(text: str, base_pt: float, box_w: float, box_h: float) -> bool:
        return _fits_rendered(
            text,
            base_pt,
            box_w,
            box_h,
            min_pt=min_pt,
            sx=sx,
            sy=sy,
            font_scale=font_scale,
        )

    if not fits(
        title,
        scale.page_title + int(TRACK_LAYOUT["title_font_offset"]),
        TRACK_LAYOUT["title_w"],
        TRACK_LAYOUT["title_h"],
    ):
        return None, "标题超出骨架标题区容量"
    claim_base = (
        scale.item_name + int(TRACK_LAYOUT["claim_font_offset"])
        if len(claim_main) <= int(TRACK_LAYOUT["claim_short_len"])
        else scale.item_name
    )
    claim_h = (
        TRACK_LAYOUT["claim_main_h"] if claim_sub else TRACK_LAYOUT["claim_main_h_no_sub"]
    )
    if not fits(claim_main, claim_base, TRACK_LAYOUT["claim_w"], claim_h):
        return None, "结论句超出结论带容量"
    if claim_sub and not fits(
        claim_sub,
        scale.section_label + int(TRACK_LAYOUT["claim_sub_font_offset"]),
        TRACK_LAYOUT["claim_w"],
        TRACK_LAYOUT["claim_sub_h"],
    ):
        return None, "结论支撑句超出结论带容量"
    step = (TRACK_LAYOUT["multi_span1"] - TRACK_LAYOUT["multi_span0"]) / (
        len(items) - 1
    )
    card_w = min(
        TRACK_LAYOUT["multi_card_max_w"],
        max(
            TRACK_LAYOUT["multi_card_min_w"],
            step - TRACK_LAYOUT["multi_card_gap"],
        ),
    )
    for item in items:
        if not fits(
            item["name"],
            scale.item_name,
            card_w,
            TRACK_LAYOUT["multi_name_h"],
        ):
            return None, "条目名称超出骨架容量"
        if item["desc"] and not fits(
            item["desc"],
            scale.body + int(TRACK_LAYOUT["multi_desc_font_offset"]),
            card_w,
            TRACK_LAYOUT["multi_desc_h"],
        ):
            return None, "条目描述超出骨架容量"
    return {
        "skeleton": OPTIMIZE_SKELETON,
        "title": title,
        "items": items,
        "claim": claim,
        "roles": roles,
        "reason": OPTIMIZE_REASON + "（末条作为结论带）",
    }, ""


def optimized_page_model(spec: dict[str, Any], note: str | None = None) -> Page:
    """Validate an optimize spec dict and build the renderable Page model."""
    skeleton = spec.get("skeleton")
    if skeleton not in (
        OPTIMIZE_SKELETON,
        COVER_OPTIMIZE_SKELETON,
        SUMMARY_OPTIMIZE_SKELETON,
    ):
        raise ValueError(f"未知优化骨架：{skeleton!r}")
    title = spec.get("title")
    raw_items = spec.get("items")
    allow_empty_items = skeleton in (
        COVER_OPTIMIZE_SKELETON,
        SUMMARY_OPTIMIZE_SKELETON,
    )
    if (
        not isinstance(title, str)
        or not title.strip()
        or not isinstance(raw_items, list)
        or (not raw_items and not allow_empty_items)
    ):
        raise ValueError("优化规格缺少标题或条目")
    items: list[Item] = []
    for raw in raw_items:
        if (
            not isinstance(raw, dict)
            or not isinstance(raw.get("name"), str)
            or not raw["name"].strip()
        ):
            raise ValueError("优化规格条目非法")
        desc = raw.get("desc")
        if desc is not None and not isinstance(desc, str):
            raise ValueError("优化规格条目描述非法")
        items.append(Item(name=raw["name"], desc=desc or None))
    claim = spec.get("claim")
    if claim is not None and (not isinstance(claim, str) or not claim.strip()):
        raise ValueError("优化规格结论句非法")
    subtitle = spec.get("subtitle")
    if subtitle is not None and (not isinstance(subtitle, str) or not subtitle.strip()):
        raise ValueError("优化规格副标题非法")
    role = "content"
    if skeleton == COVER_OPTIMIZE_SKELETON:
        role = "cover"
    elif skeleton == SUMMARY_OPTIMIZE_SKELETON:
        role = "summary"
    page = Page(
        role=role,
        title=title,
        subtitle=subtitle or None,
        items=items,
        skeleton=skeleton if skeleton != OPTIMIZE_SKELETON else OPTIMIZE_SKELETON,
        claim=claim or None,
        note=note or None,
    )
    problems = page.validate()
    if problems:
        raise ValueError("优化页规格校验失败：" + "；".join(problems))
    return page


def theme_from_profile(
    profile: TemplateProfile, slide_width_in: float, slide_height_in: float
) -> Theme:
    """Build a gate-safe Theme using resolved template/source palette colors.

    对深色/对比度不足的模板回退到 PPTForge 默认色板，避免墨色文字落在深底上。
    """
    default = Theme()
    base = default.palette
    colors = profile.theme.colors

    def pick(key: str, fallback: str) -> str:
        value = colors.get(key)
        if (
            isinstance(value, str)
            and len(value) == 6
            and all(ch in "0123456789abcdefABCDEF" for ch in value)
        ):
            return value.upper()
        return fallback

    palette = Palette(
        dark=pick("dk1", base.dark),
        panel=pick("dk2", base.panel),
        blue=pick("accent1", base.blue),
        cyan=pick("accent2", base.cyan),
        bg=pick("lt2", base.bg),
        white=pick("lt1", base.white),
        amber=pick("accent3", base.amber),
        red=pick("accent4", base.red),
        tint=pick("accent5", base.tint),
        tint_alt=pick("accent6", base.tint_alt),
        ink=base.ink,
        mute=base.mute,
    )
    text_pairs = (
        (palette.bg, palette.dark),
        (palette.bg, palette.mute),
        (palette.bg, palette.blue),
        (palette.bg, palette.red),
        (palette.bg, palette.ink),
        (palette.dark, palette.white),
        (palette.dark, palette.cyan),
        (palette.tint, palette.dark),
        (palette.tint_alt, palette.dark),
        (palette.panel, palette.white),
        (palette.panel, palette.cyan),
    )
    if any(_contrast_ratio(first, second) < _MIN_CONTRAST for first, second in text_pairs):
        palette = base
    return Theme(
        font_family=FONT_FAMILY,
        palette=palette,
        slide_width_in=slide_width_in,
        slide_height_in=slide_height_in,
    )
