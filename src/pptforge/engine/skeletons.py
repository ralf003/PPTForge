"""骨架库：可复用的确定性版式。

Designer 只选骨架并填语义（名称/描述/量化），坐标全部由本模块计算。
骨架不接收任何坐标参数，页面上所有位置由内容量与设计系统推导，
这样"agent 不写坐标"才是真的。
"""

from __future__ import annotations

import math
from collections.abc import Callable
from typing import TYPE_CHECKING

from pptx.chart.data import CategoryChartData
from pptx.enum.chart import XL_CHART_TYPE
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.util import Inches, Pt

from pptforge.engine.fonts import apply_paragraph_font, set_chart_font
from pptforge.engine.shapes import rgb as _rgb
from pptforge.engine.shapes import strip_theme_style
from pptforge.engine.text_metrics import measure_text_width_in
from pptforge.models import (
    FLOW_MAX_ITEMS,
    FLOW_MIN_ITEMS,
    MATRIX_MAX_ITEMS,
    MATRIX_MIN_ITEMS,
    Page,
)
from pptforge.theme import SLIDE_HEIGHT_IN, SLIDE_WIDTH_IN, FontScale, Theme

# 各骨架正文条目容量上限；超容量抛 ValueError，不静默截断。
# hero 不消费 items，不设容量口径。
SKELETON_CAPACITY: dict[str, int] = {
    "track": 4,
    "stat": 4,
    "topology": 5,
    "split": 4,
    "flow": FLOW_MAX_ITEMS,
    "matrix": MATRIX_MAX_ITEMS,
}

# 有最小条目数要求的骨架：不足时同样抛 ValueError，不静默压缩或降级。
SKELETON_MIN_ITEMS: dict[str, int] = {
    "flow": FLOW_MIN_ITEMS,
    "matrix": MATRIX_MIN_ITEMS,
}

FLOW_LAYOUT: dict[str, float] = {
    "x": 0.85,
    "w": 11.63,
    "gap": 0.46,
    "card_max_h": 3.60,
    "badge_d": 0.58,
    "badge_top": 0.28,
    "name_top": 1.04,
    "name_h": 0.78,
    "desc_gap": 0.12,
    "card_bottom_pad": 0.20,
    "arrow_h": 0.42,
}

MATRIX_LAYOUT: dict[str, float] = {
    "x": 0.85,
    "w": 11.63,
    "col_gap": 0.35,
    "row_gap": 0.26,
    "top_margin": 0.10,
    "row_max_h_2": 1.90,
    "row_max_h_3": 1.65,
    "badge_d": 0.52,
    "badge_left_pad": 0.26,
    "text_gap": 0.24,
    "text_right_pad": 0.25,
}

# track 骨架几何与容量参数：refine.optimize 的容量门禁直接复用同一组常量，
# 避免在两处重复硬编码导致渲染与校验脱节。
TRACK_LAYOUT: dict[str, float] = {
    "title_w": 11.4,
    "title_h": 0.95,
    "title_font_offset": -2.0,
    "claim_w": 11.6,
    "claim_main_h": 0.62,
    "claim_main_h_no_sub": 0.70,
    "claim_sub_h": 0.48,
    "claim_short_len": 26.0,
    "claim_font_offset": 4.0,
    "claim_sub_font_offset": 1.0,
    "single_block_w": 7.6,
    "single_name_h": 0.60,
    "single_name_font_offset": 6.0,
    "single_desc_h": 0.62,
    "multi_span0": 2.1,
    "multi_span1": 11.0,
    "multi_card_min_w": 2.4,
    "multi_card_max_w": 3.8,
    "multi_card_gap": 0.35,
    "multi_name_h": 0.56,
    "multi_desc_h": 0.86,
    "multi_desc_font_offset": -2.0,
    "min_body_items": 4.0,
    "max_body_items": 5.0,
}

if TYPE_CHECKING:  # 仅类型引用，避免循环导入
    from pptforge.engine.renderer import Renderer

CENTER = PP_ALIGN.CENTER
LEFT = PP_ALIGN.LEFT
MIDDLE = MSO_ANCHOR.MIDDLE


def _scale_for(slide) -> tuple[float, float]:
    pair = getattr(slide, "_pptforge_scale", (1.0, 1.0))
    return float(pair[0]), float(pair[1])


def _box(slide, x: float, y: float, w: float, h: float) -> tuple[float, float, float, float]:
    sx, sy = _scale_for(slide)
    return x * sx, y * sy, w * sx, h * sy


def _background_slide(r: Renderer, color: str):
    """通过 Renderer 的无形状 p:bg 建页 helper 创建幻灯片（layout 继承 + 非法色防御）。

    保留形状树“文本优先”的旧契约，同时让 gates/checks.py 能通过 p:bg 解析真实背景色。
    """
    return r._add_background_slide(color)


def _no_shadow(shape) -> None:
    """兼容入口：统一委托 shapes.strip_theme_style 删除 <p:style>。"""
    strip_theme_style(shape)


def _rect(slide, x: float, y: float, w: float, h: float, color: str, shape=MSO_SHAPE.RECTANGLE):
    bx, by, bw, bh = _box(slide, x, y, w, h)
    s = slide.shapes.add_shape(shape, Inches(bx), Inches(by), Inches(bw), Inches(bh))
    s.fill.solid()
    s.fill.fore_color.rgb = _rgb(color)
    s.line.fill.background()
    if len(s.adjustments):
        s.adjustments[0] = 0.06  # 小圆角，避免胶囊化
    _no_shadow(s)
    return s


def _circle(slide, cx: float, cy: float, d: float, color: str):
    bx, by, bw, bh = _box(slide, cx - d / 2, cy - d / 2, d, d)
    s = slide.shapes.add_shape(MSO_SHAPE.OVAL, Inches(bx), Inches(by), Inches(bw), Inches(bh))
    s.fill.solid()
    s.fill.fore_color.rgb = _rgb(color)
    s.line.fill.background()
    _no_shadow(s)
    return s


def _arrow(
    slide,
    x: float,
    y: float,
    w: float,
    h: float,
    color: str,
    shape=MSO_SHAPE.RIGHT_ARROW,
):
    """连接箭头：保留预设箭头比例，不套用圆角矩形的 adjustments[0]。"""
    bx, by, bw, bh = _box(slide, x, y, w, h)
    s = slide.shapes.add_shape(shape, Inches(bx), Inches(by), Inches(bw), Inches(bh))
    s.fill.solid()
    s.fill.fore_color.rgb = _rgb(color)
    s.line.fill.background()
    _no_shadow(s)
    return s


TEXT_BOX_INSET_W_IN = 0.10
TEXT_LINE_HEIGHT_FACTOR = 1.28


def text_fits_box(text: str, size: float, box_w: float, box_h: float) -> bool:
    """Shared fit check: CJK-aware width estimate + line height must fit box."""
    usable_w = max(0.2, box_w - TEXT_BOX_INSET_W_IN)
    measured = measure_text_width_in(text, size)
    heuristic = sum(1.0 if ord(ch) >= 128 else 0.55 for ch in text) * size / 72
    width = max(heuristic, measured or 0.0)
    lines = max(1, math.ceil(width / usable_w))
    return lines * size * TEXT_LINE_HEIGHT_FACTOR / 72 <= box_h + 0.05


def fit_font_size(
    text: str,
    base: float,
    box_w: float,
    box_h: float,
    *,
    min_size: int = 18,
) -> int:
    """在给定基准文本框内选能容纳的最大字号（按全角 1.0/半角 0.55 em 估算）。"""
    for size in range(int(base), min_size - 1, -1):
        if text_fits_box(text, size, box_w, box_h):
            return size
    return min_size


def lines_fit_box(lines: list[str], size: float, box_w: float, box_h: float) -> bool:
    """多段落文本容量校验：逐段估算换行高度后求和（与静态门口径一致）。"""
    usable_w = max(0.2, box_w - TEXT_BOX_INSET_W_IN)
    total_h = 0.0
    measured_any = False
    for line in lines:
        if not line.strip():
            continue
        measured_any = True
        measured = measure_text_width_in(line, size)
        heuristic = sum(1.0 if ord(ch) >= 128 else 0.55 for ch in line) * size / 72
        width = max(heuristic, measured or 0.0)
        wrapped = max(1, math.ceil(width / usable_w))
        total_h += wrapped * size * TEXT_LINE_HEIGHT_FACTOR / 72
    if not measured_any:
        return True
    return total_h <= box_h + 0.05


def _single_line_fits(lines: list[str], size: float, box_w: float) -> bool:
    # Keep a safety margin for LibreOffice/PowerPoint CJK font substitution so a
    # preferred single-line title does not wrap on one orphan character.
    usable_w = max(0.2, (box_w - TEXT_BOX_INSET_W_IN) * 0.90)
    for line in lines:
        if not line.strip():
            continue
        measured = measure_text_width_in(line, size)
        heuristic = sum(1.0 if ord(ch) >= 128 else 0.55 for ch in line) * size / 72
        if max(heuristic, measured or 0.0) > usable_w:
            return False
    return True


def fit_lines_font_size(
    lines: list[str],
    base: float,
    box_w: float,
    box_h: float,
    *,
    min_size: int = 18,
    prefer_single_line: bool = False,
) -> int:
    """为多段落文本选择能容纳的最大基准字号（不小于 min_size）。"""
    if prefer_single_line:
        floor = max(min_size, int(round(base * 0.75)))
        for size in range(int(base), floor - 1, -1):
            if _single_line_fits(lines, size, box_w) and lines_fit_box(
                lines, size, box_w, box_h
            ):
                return size
    for size in range(int(base), min_size - 1, -1):
        if lines_fit_box(lines, size, box_w, box_h):
            return size
    return min_size


def fit_rendered_lines(
    lines: list[str],
    base_pt: float,
    box_w: float,
    box_h: float,
    *,
    sx: float,
    sy: float,
    min_size: int = 13,
    prefer_single_line: bool = False,
) -> tuple[int, bool]:
    """Return (base_size, fits_rendered) for skeleton lines under canvas scaling."""
    chosen = fit_lines_font_size(
        lines,
        base_pt,
        box_w,
        box_h,
        min_size=min_size,
        prefer_single_line=prefer_single_line,
    )
    rendered = max(min_size, round(chosen * min(sx, sy)))
    fits = lines_fit_box(lines, rendered, box_w * sx, box_h * sy)
    return chosen, fits


def split_text_lines(text: str) -> list[str]:
    """Split a semantic text field into non-empty paragraphs (preserve order)."""
    return [line for line in text.split("\n") if line.strip()]


COVER_LAYOUT: dict[str, float] = {
    "bar_x": 0.90,
    "bar_y": 2.25,
    "bar_w": 0.14,
    "bar_h": 2.45,
    "title_x": 1.25,
    "title_y": 2.10,
    "title_w": 11.00,
    "title_h": 1.90,
    "subtitle_x": 1.25,
    "subtitle_y": 4.10,
    "subtitle_w": 11.00,
    "subtitle_h": 0.85,
    "meta_x": 1.25,
    "meta_y": 6.20,
    "meta_w": 11.00,
    "meta_h": 0.85,
    "meta_max_lines": 3.0,
    "rule_x": 1.25,
    "rule_y": 5.92,
    "rule_w": 11.0,
    "rule_h": 0.04,
}

SUMMARY_LAYOUT: dict[str, float] = {
    "bar_x": 0.90,
    "bar_y": 0.62,
    "bar_w": 0.12,
    "bar_h": 0.72,
    "title_x": 1.15,
    "title_y": 0.55,
    "title_w": 11.00,
    "title_h": 0.95,
    "subtitle_x": 1.15,
    "subtitle_y": 1.58,
    "subtitle_w": 11.00,
    "subtitle_h": 0.42,
    "top_limit": 1.85,
    "top_limit_sub": 2.16,
    "bottom_limit": 7.05,
    "claim_h": 0.42,
    "claim_reserve": 0.54,
    "claim_gap": 0.12,
    "row_x": 0.95,
    "row_w": 11.35,
    "accent_x": 0.95,
    "accent_w": 0.10,
    "accent_top_pad": 0.06,
    "accent_h_min": 0.44,
    "accent_h_max": 0.72,
    "accent_h_inset": 0.12,
    "text_x": 1.28,
    "text_w": 10.85,
    "name_h": 0.52,
    "desc_h_min": 0.34,
    "desc_gap": 0.04,
    "gap_short": 0.28,
    "gap_many": 0.18,
    "gap_short_max_items": 3.0,
    "row_max_h": 1.65,
    "row_min_h": 0.58,
    "divider_h": 0.012,
    "items_max": 4.0,
    "empty_rule_x": 0.0,
    "empty_rule_y": 1.70,
    "empty_rule_w": SLIDE_WIDTH_IN,
    "empty_rule_h": 0.10,
}


NATIVE_LAYOUT: dict[str, float] = {
    "header_bar_x": 0.75,
    "header_bar_y": 0.55,
    "header_bar_w": 0.12,
    "header_bar_h": 0.72,
    "title_x": 1.0,
    "title_y": 0.45,
    "title_w": 11.4,
    "title_h": 0.95,
    "content_x": 0.85,
    "content_w": 11.63,
    "content_top": 1.65,
    "content_bottom": 7.05,
    "gap": 0.18,
    "footer_gap": 0.22,
    "footer_max_h": 1.30,
    "footer_min_row_h": 0.56,
    "footer_stack_gap": 0.08,
    "panel_pad": 0.14,
    "text_box_pad": 0.12,
    "grid_gap_x": 0.30,
    "grid_gap_y": 0.25,
    "media_picture_x": 0.85,
    "media_picture_y": 1.82,
    "media_picture_w": 5.00,
    "media_picture_h": 3.10,
    "media_caption_y": 5.80,
    "media_caption_h": 1.25,
    "media_caption_w": 5.45,
    "media_caption_gap": 0.10,
    "media_caption_min_h": 0.50,
    "media_caption_bottom_margin": 0.25,
    "media_body_x": 6.70,
    "media_body_w": 5.55,
    "media_key_h": 0.72,
    "media_key_gap": 0.16,
    "media_body_gap": 0.20,
    "media_panel_x": 6.45,
    "media_panel_y": 1.60,
    "media_panel_w": 6.03,
    "media_panel_h": 4.00,
}


def summary_row_geometry(
    count: int, *, has_subtitle: bool = False, has_claim: bool = False
) -> tuple[float, float, float, float]:
    """Return (row_h, gap, first_y, items_bottom) for summary rows (base canvas)."""
    top = (
        SUMMARY_LAYOUT["top_limit_sub"]
        if has_subtitle
        else SUMMARY_LAYOUT["top_limit"]
    )
    bottom = SUMMARY_LAYOUT["bottom_limit"]
    if has_claim:
        bottom -= SUMMARY_LAYOUT["claim_reserve"] + SUMMARY_LAYOUT["claim_gap"]
    gap = (
        SUMMARY_LAYOUT["gap_short"]
        if count <= int(SUMMARY_LAYOUT["gap_short_max_items"])
        else SUMMARY_LAYOUT["gap_many"]
    )
    safe_count = max(1, count)
    available = max(0.65, bottom - top)
    row_h = (available - gap * max(0, safe_count - 1)) / safe_count
    row_h = max(
        SUMMARY_LAYOUT["row_min_h"], min(SUMMARY_LAYOUT["row_max_h"], row_h)
    )
    total_h = row_h * count + gap * max(0, count - 1)
    first_y = top + max(0.0, (available - total_h) / 2.0)
    return row_h, gap, first_y, bottom


def _render_lines_size(
    r: Renderer,
    lines: list[str],
    base: float,
    box_w: float,
    box_h: float,
    label: str,
    *,
    prefer_single_line: bool = False,
) -> int:
    chosen, fits = fit_rendered_lines(
        lines,
        base,
        box_w,
        box_h,
        sx=r._sx,
        sy=r._sy,
        min_size=r.theme.layout.min_font_pt,
        prefer_single_line=prefer_single_line,
    )
    if not fits:
        raise ValueError(f"{label}超出骨架容量（最小 {r.theme.layout.min_font_pt}pt）")
    return chosen


def _header(r: Renderer, slide, page: Page, theme: Theme) -> float:
    """统一标题区：强调竖条 + 自适应标题 + 可选口径句，返回内容起始 y。"""
    p, s = theme.palette, theme.scale
    min_fs = theme.layout.min_font_pt
    _rect(slide, 0.75, 0.55, 0.12, 0.72, p.blue)
    title_size = fit_font_size(
        page.title, s.page_title - 2, 11.4, 0.95, min_size=min_fs
    )
    r._add_text(slide, 1.0, 0.45, 11.4, 0.95, [(page.title, title_size, p.dark, True)])
    y = 1.50
    if page.subtitle:
        r._add_text(
            slide, 1.0, y, 11.4, 0.45,
            [(page.subtitle, s.section_label + 2, p.mute, False)],
        )
        y += 0.55
    return max(theme.layout.content_top, y + 0.10)


def _claim_band(r: Renderer, slide, page: Page, theme: Theme) -> None:
    """整幅深色结论带：把"往哪走"落在页脚；claim 含换行时第二行小字作支撑。"""
    p, s = theme.palette, theme.scale
    min_fs = theme.layout.min_font_pt
    band_top = theme.layout.claim_band_top
    band_h = theme.layout.claim_band_h
    _rect(slide, 0, band_top, SLIDE_WIDTH_IN, band_h, p.dark)
    lines = (page.claim or "").split("\n")
    main = lines[0].strip()
    sub = lines[1].strip() if len(lines) > 1 and lines[1].strip() else None
    claim_w = TRACK_LAYOUT["claim_w"]
    base_size = (
        s.item_name + int(TRACK_LAYOUT["claim_font_offset"])
        if len(main) <= int(TRACK_LAYOUT["claim_short_len"])
        else s.item_name
    )
    if sub:
        main_h = TRACK_LAYOUT["claim_main_h"]
        size = fit_font_size(main, base_size, claim_w, main_h, min_size=min_fs)
        r._add_text(
            slide, 0.95, band_top + 0.26, claim_w, main_h, [(main, size, p.white, True)]
        )
        r._add_text(
            slide, 0.95, band_top + 0.92, claim_w, TRACK_LAYOUT["claim_sub_h"],
            [(sub, s.section_label + int(TRACK_LAYOUT["claim_sub_font_offset"]), p.cyan, False)],
        )
    else:
        main_h = TRACK_LAYOUT["claim_main_h_no_sub"]
        size = fit_font_size(main, base_size, claim_w, main_h, min_size=min_fs)
        r._add_text(
            slide, 0.95, band_top + 0.45, claim_w, main_h, [(main, size, p.white, True)]
        )


def _notes(slide, page: Page) -> None:
    if page.note:
        slide.notes_slide.notes_text_frame.text = page.note


def _node_color(p, i: int, n: int) -> str:
    """沿轨迹从"正常"走到"失控"：蓝→琥珀→红，不是二值跳变。"""
    if n <= 1:
        return p.blue
    if i == n - 1:
        return p.red
    if n >= 3 and i == n - 2:
        return p.amber
    return p.blue


# ---------------- 骨架：track（叙事轨迹） ----------------
def _track(r: Renderer, page: Page) -> None:
    """一条轨迹串起若干节点，节点符号递增代表事态加剧，底部可挂结论带。

    单 body 项时切换居中放大版式：隐藏仅多元素才有意义的轨迹线与
    起点/终局标签，节点与文案在内容区水平 + 垂直居中；不加撑满底板。
    """
    theme = r.theme
    p, s = theme.palette, theme.scale
    min_fs = theme.layout.min_font_pt
    slide = r._add_slide(p.bg)
    y0 = _header(r, slide, page, theme)

    nodes = page.items
    n = len(nodes)

    limit = theme.layout.claim_band_top - 0.15 if page.claim else theme.layout.content_bottom
    _, sy = _scale_for(slide)

    if n == 1:
        item = nodes[0]
        color = _node_color(p, 0, 1)
        cx = SLIDE_WIDTH_IN / 2
        block_w = TRACK_LAYOUT["single_block_w"]
        d = 0.70
        desc_h = TRACK_LAYOUT["single_desc_h"] if item.desc else 0.0
        if item.desc and 0 < sy < 1.0:
            desc_h = max(desc_h, TRACK_LAYOUT["single_desc_h"] / sy)
        value_h = 0.50 if item.value else 0.0
        block_h = (
            d
            + 0.16
            + TRACK_LAYOUT["single_name_h"]
            + (0.16 + desc_h if item.desc else 0.0)
        )
        block_h += 0.16 + value_h if item.value else 0.0
        top = y0 + max(0.10, (limit - y0 - block_h) / 2)

        cy = top + d / 2
        # 居中强调细线：保留轨迹语义并切断中段侧带；不加撑满底板
        _rect(slide, cx - 5.17, cy - 0.02, 10.33, 0.04, p.mute)
        _circle(slide, cx, cy, d, color)
        ty = top + d + 0.16
        name_h = TRACK_LAYOUT["single_name_h"]
        name_size = fit_font_size(
            item.name,
            s.item_name + int(TRACK_LAYOUT["single_name_font_offset"]),
            block_w,
            name_h,
            min_size=min_fs,
        )
        r._add_text(
            slide, cx - block_w / 2, ty, block_w, name_h,
            [(item.name, name_size, p.dark, True)], align=CENTER,
        )
        ty += name_h + (0.16 if item.desc else 0.0)
        if item.desc:
            desc_size = fit_font_size(item.desc, s.body, block_w, desc_h, min_size=min_fs)
            r._add_text(
                slide, cx - block_w / 2, ty, block_w, desc_h,
                [(item.desc, desc_size, p.mute, False)], align=CENTER,
            )
            ty += desc_h + 0.16
        if item.value:
            value_size = fit_font_size(
                item.value, s.caption + 4, block_w, value_h, min_size=min_fs
            )
            r._add_text(
                slide, cx - block_w / 2, ty, block_w, value_h,
                [(item.value, value_size, p.dark, True)], align=CENTER,
            )

        if page.claim:
            _claim_band(r, slide, page, theme)
        _notes(slide, page)
        return

    y_track = y0 + (limit - y0) * 0.66
    # 节点横向等距铺满，卡宽随节点数自适应
    span0, span1 = TRACK_LAYOUT["multi_span0"], TRACK_LAYOUT["multi_span1"]
    step = (span1 - span0) / (n - 1) if n > 1 else 0.0
    card_w = min(
        TRACK_LAYOUT["multi_card_max_w"],
        max(TRACK_LAYOUT["multi_card_min_w"], step - TRACK_LAYOUT["multi_card_gap"]),
    )

    # 轨迹线覆盖节点范围，两端标注方向
    _rect(slide, 1.35, y_track - 0.02, 10.4, 0.04, p.mute)
    r._add_text(slide, 0.70, y_track + 0.12, 0.62, 0.35, [("起点", s.footnote, p.mute, False)])
    r._add_text(slide, 11.35, y_track + 0.12, 0.80, 0.35, [("终局", s.footnote, p.mute, False)])

    name_h = TRACK_LAYOUT["multi_name_h"]
    base_name_top = y_track - 2.13
    base_desc_top = y_track - 1.57
    desc_delta = 0.0
    if 0 < sy < 1.0:
        desired_h = TRACK_LAYOUT["multi_desc_h"] / sy
        max_delta = max(
            0.0, base_desc_top - (y0 + 0.10 + name_h)
        )
        desc_delta = min(desired_h - TRACK_LAYOUT["multi_desc_h"], max_delta)
    for i, item in enumerate(nodes):
        cx = span0 + step * i
        # 直径递增表达"沿轨迹放大"
        d = 0.30 + (0.28 * i / (n - 1) if n > 1 else 0.0)
        color = _node_color(p, i, n)
        _circle(slide, cx, y_track, d, color)
        name_size = fit_font_size(
            item.name, s.item_name, card_w, name_h, min_size=min_fs
        )
        r._add_text(
            slide, cx - card_w / 2, base_name_top - desc_delta, card_w, name_h,
            [(item.name, name_size, p.dark, True)], align=CENTER,
        )
        if item.desc:
            desc_h = TRACK_LAYOUT["multi_desc_h"] + desc_delta
            desc_size = fit_font_size(
                item.desc,
                s.body + int(TRACK_LAYOUT["multi_desc_font_offset"]),
                card_w,
                desc_h,
                min_size=min_fs,
            )
            r._add_text(
                slide, cx - card_w / 2, base_desc_top - desc_delta, card_w, desc_h,
                [(item.desc, desc_size, p.mute, False)], align=CENTER,
            )
        if item.value:
            # 量化值用正文深色，避免琥珀等警示色在浅底上对比度不足（ST004）
            value_size = fit_font_size(item.value, s.caption, card_w, 0.34, min_size=min_fs)
            r._add_text(
                slide, cx - card_w / 2, y_track - 0.68, card_w, 0.34,
                [(item.value, value_size, p.dark, True)], align=CENTER,
            )

    if page.claim:
        _claim_band(r, slide, page, theme)
    _notes(slide, page)


# ---------------- 骨架：stat（数据特写） ----------------
def _value_size(text: str, scale: FontScale) -> int:
    """按字符长度自适应字号，避免长数字溢出。"""
    n = len(text)
    if n <= 3:
        return scale.value_xl
    if n <= 5:
        return scale.value_lg
    if n <= 7:
        return scale.value_md
    return scale.value_sm


def _stat(r: Renderer, page: Page) -> None:
    """横向并列若干指标：大数字主导，短线分隔，整块在内容区居中，底部可挂结论带。

    单 body 项时为居中放大版式：指标块占满内容宽度、字号上调一档，
    不再预留多列间距；不加撑满底板。
    """
    theme = r.theme
    p, s = theme.palette, theme.scale
    min_fs = theme.layout.min_font_pt
    slide = r._add_slide(p.bg)
    y0 = _header(r, slide, page, theme)

    items = page.items
    n = len(items)

    limit = theme.layout.claim_band_top - 0.15 if page.claim else theme.layout.content_bottom
    _, sy = _scale_for(slide)
    x0, x1 = 1.00, 12.33
    step = (x1 - x0) / n

    if n == 1:
        item = items[0]
        cx = (x0 + x1) / 2
        inner = x1 - x0 - 1.0
        raw_value = item.value
        rule_w = x1 - x0

        if raw_value and raw_value.strip():
            value = raw_value.strip()
            block_h = 1.50 + 0.16 + 0.50 + 0.85
            top = y0 + max(0.10, (limit - y0 - block_h) / 2)
            value_base = min(s.value_xl, _value_size(value, s) + s.value_boost)
            value_fit = fit_font_size(value, value_base, inner, 1.50, min_size=min_fs)
            r._add_text(
                slide, cx - inner / 2, top, inner, 1.50,
                [(value, value_fit, p.blue, True)],
                align=CENTER, anchor=MIDDLE,
            )
            _rect(slide, cx - rule_w / 2, top + 1.62, rule_w, 0.06, p.blue)
            name_size = fit_font_size(item.name, s.item_name + 2, inner, 0.50, min_size=min_fs)
            r._add_text(
                slide, cx - inner / 2, top + 1.78, inner, 0.50,
                [(item.name, name_size, p.dark, True)], align=CENTER,
            )
            if item.desc:
                desc_top = top + 2.34
                desc_h = 0.85
                if 0 < sy < 1.0:
                    desc_h = max(desc_h, limit - desc_top - 0.10)
                desc_size = fit_font_size(item.desc, s.body, inner, desc_h, min_size=min_fs)
                r._add_text(
                    slide, cx - inner / 2, desc_top, inner, desc_h,
                    [(item.desc, desc_size, p.mute, False)], align=CENTER,
                )
        else:
            # 无量化值：不渲染大号占位符；名称作为主元素落在一条全宽内容条内
            # （与 topology 层条同一组件语言，条体承载名称、非装饰空底板），
            # desc 居中其下，保留 stat 风格短强调线。
            bar_h = 1.60 if not item.desc else 1.30
            block_h = bar_h + 0.16 + (0.85 if item.desc else 0.0)
            top = y0 + max(0.10, (limit - y0 - block_h) / 2)
            _rect(slide, x0, top, x1 - x0, bar_h, p.tint, shape=MSO_SHAPE.ROUNDED_RECTANGLE)
            _rect(slide, x0 + 0.04, top + 0.08, 0.10, bar_h - 0.16, p.dark)
            bar_name_base = min(36, s.item_name + 12)
            bar_name_size = fit_font_size(item.name, bar_name_base, inner, bar_h, min_size=min_fs)
            r._add_text(
                slide, x0 + 0.36, top, inner, bar_h,
                [(item.name, bar_name_size, p.dark, True)],
                align=CENTER, anchor=MIDDLE,
            )
            _rect(slide, cx - 1.20, top + bar_h + 0.12, 2.40, 0.06, p.blue)
            if item.desc:
                desc_top = top + bar_h + 0.28
                desc_h = 0.85
                if 0 < sy < 1.0:
                    desc_h = max(desc_h, limit - desc_top - 0.10)
                desc_size = fit_font_size(item.desc, s.body, inner, desc_h, min_size=min_fs)
                r._add_text(
                    slide, cx - inner / 2, desc_top, inner, desc_h,
                    [(item.desc, desc_size, p.mute, False)], align=CENTER,
                )
        if page.claim:
            _claim_band(r, slide, page, theme)
        _notes(slide, page)
        return

    # 块高由内容决定，再在内容区垂直居中——不靠撑满底板制造空卡片
    block_h = 1.30 + 0.16 + 0.62 + 0.80
    top = y0 + max(0.10, (limit - y0 - block_h) / 2)

    for i, item in enumerate(items):
        cx = x0 + step * (i + 0.5)
        inner = step - 0.55
        metric = item.value.strip() if item.value and item.value.strip() else None
        if metric:
            metric_base = _value_size(metric, s)
            metric_size = fit_font_size(metric, metric_base, inner, 1.30, min_size=min_fs)
            r._add_text(
                slide, cx - inner / 2, top, inner, 1.30,
                [(metric, metric_size, p.blue, True)], align=CENTER, anchor=MIDDLE,
            )
            _rect(slide, cx - 0.60, top + 1.42, 1.20, 0.06, p.blue)
            name_size = fit_font_size(item.name, s.item_name, inner, 0.62, min_size=min_fs)
            r._add_text(
                slide, cx - inner / 2, top + 1.58, inner, 0.62,
                [(item.name, name_size, p.dark, True)], align=CENTER,
            )
            desc_top = top + 2.26
        else:
            # 无量化值时不渲染大号占位符：名称作为主元素落在指标位
            name_size = fit_font_size(item.name, s.item_name + 4, inner, 1.30, min_size=min_fs)
            r._add_text(
                slide, cx - inner / 2, top, inner, 1.30,
                [(item.name, name_size, p.dark, True)], align=CENTER, anchor=MIDDLE,
            )
            _rect(slide, cx - 0.60, top + 1.42, 1.20, 0.06, p.blue)
            desc_top = top + 1.58
        if item.desc:
            desc_h = 0.85
            if 0 < sy < 1.0:
                desc_h = max(desc_h, limit - desc_top - 0.10)
            desc_size = fit_font_size(item.desc, s.body - 3, inner, desc_h, min_size=min_fs)
            r._add_text(
                slide, cx - inner / 2, desc_top, inner, desc_h,
                [(item.desc, desc_size, p.mute, False)], align=CENTER,
            )

    if page.claim:
        _claim_band(r, slide, page, theme)
    _notes(slide, page)


# ---------------- 骨架：topology（分层架构） ----------------
def _topology(r: Renderer, page: Page) -> None:
    """自上而下的分层架构：层条 + 左侧层级标识 + 层间箭头，底座层加重。

    单 body 项时为居中放大版式：层条加高并在内容区垂直居中，
    层间箭头本就无第二节点可指，自动隐藏；不加撑满底板。
    """
    theme = r.theme
    p, s = theme.palette, theme.scale
    min_fs = theme.layout.min_font_pt
    slide = r._add_slide(p.bg)
    y0 = _header(r, slide, page, theme)

    layers = page.items
    n = len(layers)

    limit = theme.layout.claim_band_top - 0.15 if page.claim else theme.layout.content_bottom
    x, w = 1.00, 11.33
    label_w = 1.72

    if n == 1:
        item = layers[0]
        box_h = min(2.20, limit - y0)
        top = y0 + max(0.10, (limit - y0 - box_h) / 2)
        fill = p.tint
        _rect(slide, x, top, w, box_h, fill, shape=MSO_SHAPE.ROUNDED_RECTANGLE)
        _rect(slide, x + 0.04, top + 0.08, 0.10, box_h - 0.16, p.dark)
        name_size = fit_font_size(item.name, s.item_name + 2, label_w, box_h, min_size=min_fs)
        r._add_text(
            slide, x + 0.36, top, label_w, box_h,
            [(item.name, name_size, p.dark, True)], anchor=MIDDLE,
        )
        if item.desc:
            desc_size = fit_font_size(
                item.desc, s.body, w - label_w - 0.90, box_h, min_size=min_fs
            )
            r._add_text(
                slide, x + 0.36 + label_w, top, w - label_w - 0.90, box_h,
                [(item.desc, desc_size, p.mute, False)], anchor=MIDDLE,
            )
        if page.claim:
            _claim_band(r, slide, page, theme)
        _notes(slide, page)
        return

    gap = 0.22 if n >= 5 else (0.30 if n >= 4 else 0.40)
    # 有结论带时只在其上方排布，与 track/stat 共用同一垂直边界；
    # 层条撑满可用高度（设 1.60 上限保版式），修掉 n<4 时底部整片留白。
    box_h = min(1.60, (limit - y0 - gap * (n - 1)) / n)

    for i, item in enumerate(layers):
        y = y0 + i * (box_h + gap)
        fill = p.tint if i % 2 == 0 else p.tint_alt
        _rect(slide, x, y, w, box_h, fill, shape=MSO_SHAPE.ROUNDED_RECTANGLE)
        # 左侧层级标识：底座层用最深色，其余统一主蓝，指向"越往下越硬"
        _rect(
            slide, x + 0.04, y + 0.08, 0.10, box_h - 0.16,
            p.dark if i == n - 1 else p.blue,
        )
        name_size = fit_font_size(item.name, s.item_name, label_w, box_h, min_size=min_fs)
        r._add_text(
            slide, x + 0.36, y, label_w, box_h,
            [(item.name, name_size, p.dark, True)], anchor=MIDDLE,
        )
        if item.desc:
            desc_size = fit_font_size(
                item.desc, s.body - 2, w - label_w - 0.90, box_h, min_size=min_fs
            )
            r._add_text(
                slide, x + 0.36 + label_w, y, w - label_w - 0.90, box_h,
                [(item.desc, desc_size, p.mute, False)], anchor=MIDDLE,
            )
        if i < n - 1:
            _rect(
                slide, x + w / 2 - 0.14, y + box_h + 0.04, 0.28, gap - 0.08,
                p.blue, shape=MSO_SHAPE.DOWN_ARROW,
            )
    if page.claim:
        _claim_band(r, slide, page, theme)
    _notes(slide, page)


# ---------------- 骨架：hero（全幅图） ----------------
def _fill_picture(slide, path: str, x: float, y: float, w: float, h: float):
    """按目标框裁剪铺满，不拉伸变形。"""
    bx, by, bw, bh = _box(slide, x, y, w, h)
    pic = slide.shapes.add_picture(str(path), Inches(bx), Inches(by), Inches(bw), Inches(bh))
    iw, ih = pic.image.size  # (px_w, px_h)
    if not iw or not ih:
        return pic
    img_r, box_r = iw / ih, bw / bh
    if img_r > box_r:  # 图更宽 → 左右各裁一半
        cut = (1 - box_r / img_r) / 2
        pic.crop_left = cut
        pic.crop_right = cut
    elif img_r < box_r:  # 图更高 → 上下各裁一半
        cut = (1 - img_r / box_r) / 2
        pic.crop_top = cut
        pic.crop_bottom = cut
    return pic


def _hero(r: Renderer, page: Page) -> None:
    """全幅图打底，底部实色带压标题与判断句；不用半透明，避免跨端渲染差异。"""
    theme = r.theme
    p, s = theme.palette, theme.scale
    min_fs = theme.layout.min_font_pt
    slide = r._add_slide(p.dark)
    if page.image:
        _fill_picture(slide, page.image, 0, 0, SLIDE_WIDTH_IN, SLIDE_HEIGHT_IN)

    band_h = theme.layout.hero_band_h
    band_y = SLIDE_HEIGHT_IN - band_h
    _rect(slide, 0, band_y, SLIDE_WIDTH_IN, band_h, p.dark)
    _rect(slide, 0.92, band_y + 0.40, 0.12, 0.66, p.cyan)
    _add_title_size = fit_font_size(page.title, s.cover_title - 10, 11.2, 0.92)
    r._add_text(
        slide, 1.18, band_y + 0.30, 11.2, 0.92,
        [(page.title, _add_title_size, p.white, True)],
    )
    if page.subtitle:
        subtitle_size = fit_font_size(page.subtitle, s.cover_sub - 6, 11.2, 0.52, min_size=min_fs)
        r._add_text(
            slide, 1.18, band_y + 1.24, 11.2, 0.52,
            [(page.subtitle, subtitle_size, p.cyan, False)],
        )
    if page.claim:
        main = (page.claim or "").split("\n")[0]
        claim_size = fit_font_size(main, s.body - 4, 11.2, 0.52, min_size=min_fs)
        r._add_text(
            slide, 1.18, band_y + 1.82, 11.2, 0.52, [(main, claim_size, p.white, False)]
        )
    _notes(slide, page)


# ---------------- 骨架：split（左文右图） ----------------
def _split(r: Renderer, page: Page) -> None:
    """左侧实色文字栏，右侧图满高；文字与图各占一侧，互不压盖。"""
    theme = r.theme
    p, s = theme.palette, theme.scale
    min_fs = theme.layout.min_font_pt
    slide = r._add_slide(p.panel)
    col_w = theme.layout.split_col_w
    if page.image:
        _fill_picture(
            slide, page.image, col_w, 0,
            SLIDE_WIDTH_IN - col_w, SLIDE_HEIGHT_IN,
        )
    _rect(slide, 0, 0, col_w, SLIDE_HEIGHT_IN, p.panel)
    _rect(slide, 0.62, 0.60, 0.10, 0.60, p.cyan)
    split_title_size = fit_font_size(page.title, s.page_title - 8, col_w - 1.3, 0.95)
    r._add_text(
        slide, 0.88, 0.50, col_w - 1.3, 0.95,
        [(page.title, split_title_size, p.white, True)],
    )
    if page.subtitle:
        sub_size = fit_font_size(
            page.subtitle, s.section_label + 1, col_w - 1.3, 0.45, min_size=min_fs
        )
        r._add_text(
            slide, 0.88, 1.48, col_w - 1.3, 0.45,
            [(page.subtitle, sub_size, p.cyan, False)],
        )

    items = page.items
    top = 2.20
    bottom = theme.layout.claim_band_top - 0.10 if page.claim else 7.02
    row = (bottom - top) / max(1, len(items))
    for item in items:
        item_name_size = fit_font_size(
            item.name, s.item_name - 2, col_w - 1.2, 0.46, min_size=min_fs
        )
        r._add_text(
            slide, 0.88, top, col_w - 1.2, 0.46,
            [(item.name, item_name_size, p.white, True)],
        )
        if item.desc:
            desc_h = max(0.38, row - 0.58)
            desc_size = fit_font_size(item.desc, s.body - 4, col_w - 1.2, desc_h, min_size=min_fs)
            r._add_text(
                slide, 0.88, top + 0.52, col_w - 1.2, desc_h,
                [(item.desc, desc_size, p.cyan, False)],
            )
        top += row
    if page.claim:
        _claim_band(r, slide, page, theme)
    _notes(slide, page)



# ---------------- 骨架：table（原生表格） ----------------
def _table_char_em(ch: str) -> float:
    return 0.55 if ord(ch) < 128 else 1.0


def _table_wrapped_lines(text: str, size_pt: float, usable_w: float) -> int:
    if usable_w <= 0:
        return 1
    width_in = sum(_table_char_em(ch) * size_pt / 72 for ch in text)
    return max(1, math.ceil(width_in / usable_w))


def _table(r: Renderer, page: Page) -> None:
    """原生可编辑表格：表头加深，隔行浅色，文字走主题字体与投影级字号。"""
    theme = r.theme
    p, s = theme.palette, theme.scale
    problems = page._validate_table()
    if problems:
        raise ValueError("table 骨架数据不合法：" + "；".join(problems))
    rows = page.table or []
    slide = r._add_slide(p.bg)
    y0 = _header(r, slide, page, theme)
    limit = theme.layout.claim_band_top - 0.15 if page.claim else theme.layout.content_bottom
    x, w = 0.85, 11.63
    nrows, ncols = len(rows), len(rows[0])
    available = max(0.5, limit - y0 - 0.15)
    base_h = min(0.78, available / nrows)
    usable_w = w / ncols - 0.16
    row_heights: list[float] = []
    for ri, row in enumerate(rows):
        size_pt = r._font_pt(s.body if ri == 0 else s.section_label + 2)
        lines = 1
        for text in row:
            lines = max(lines, _table_wrapped_lines(str(text), size_pt, usable_w))
        need_h = lines * size_pt * 1.28 / 72 + 0.08
        row_heights.append(max(base_h, need_h))
    table_h = sum(row_heights)
    if table_h > available + 1e-6:
        raise ValueError(
            f"table 骨架内容超出可用区域：行高合计 {table_h:.2f}in，"
            f"可用 {available:.2f}in；请精简单元格或拆页"
        )
    top = y0 + max(0.10, (limit - y0 - table_h) / 2)
    bx, by, bw, bh = _box(slide, x, top, w, table_h)
    shape = slide.shapes.add_table(
        nrows, ncols, Inches(bx), Inches(by), Inches(bw), Inches(bh)
    )
    table = shape.table
    for ci in range(ncols):
        table.columns[ci].width = Inches(bw / ncols)
    for ri, height in enumerate(row_heights):
        table.rows[ri].height = Inches(height)
    for ri, row in enumerate(rows):
        for ci, text in enumerate(row):
            cell = table.cell(ri, ci)
            cell.text = str(text)
            cell.text_frame.word_wrap = True
            cell.margin_left = Inches(0.08)
            cell.margin_right = Inches(0.08)
            cell.margin_top = Inches(0.04)
            cell.margin_bottom = Inches(0.04)
            cell.vertical_anchor = MSO_ANCHOR.MIDDLE
            cell.fill.solid()
            if ri == 0:
                cell.fill.fore_color.rgb = _rgb(p.dark)
            else:
                cell.fill.fore_color.rgb = _rgb(p.white if ri % 2 == 1 else p.tint)
            for para in cell.text_frame.paragraphs:
                para.alignment = PP_ALIGN.LEFT
                for run in para.runs:
                    run.font.size = Pt(
                        r._font_pt(s.body if ri == 0 else s.section_label + 2)
                    )
                    run.font.bold = ri == 0
                    run.font.color.rgb = _rgb(p.white if ri == 0 else p.dark)
                apply_paragraph_font(para, theme.font_family)
    if page.claim:
        _claim_band(r, slide, page, theme)
    _notes(slide, page)


# ---------------- 骨架：chart（原生图表） ----------------
_CHART_TYPES = {
    "column": XL_CHART_TYPE.COLUMN_CLUSTERED,
    "bar": XL_CHART_TYPE.BAR_CLUSTERED,
    "line": XL_CHART_TYPE.LINE_MARKERS,
    "pie": XL_CHART_TYPE.PIE,
}


def _chart(r: Renderer, page: Page) -> None:
    """原生可编辑图表（柱/条/折线/饼），数据与备注口径可追溯。"""
    theme = r.theme
    p, s = theme.palette, theme.scale
    spec = page.chart
    problems = page._validate_chart()
    if problems:
        raise ValueError("chart 骨架数据不合法：" + "；".join(problems))
    if spec is None:  # pragma: no cover - _validate_chart 已拦截
        raise ValueError("chart 骨架缺少 chart 声明")
    chart_type = _CHART_TYPES.get(spec.kind)
    if chart_type is None:  # pragma: no cover - _validate_chart 已拦截
        raise ValueError(f"不支持的图表类型：{spec.kind!r}")
    slide = r._add_slide(p.bg)
    y0 = _header(r, slide, page, theme)
    limit = theme.layout.claim_band_top - 0.15 if page.claim else theme.layout.content_bottom
    x, y, w = 0.85, y0 + 0.10, 11.63
    available = limit - y - 0.15
    if available < 1.2:
        raise ValueError(
            f"chart 骨架可用高度不足：{available:.2f}in（需 ≥1.2in）；"
            "请精简标题或拆页"
        )
    h = available
    bx, by, bw, bh = _box(slide, x, y, w, h)
    data = CategoryChartData()
    data.categories = list(spec.categories)
    for series in spec.series:
        data.add_series(series.label, series.values)
    frame = slide.shapes.add_chart(
        chart_type, Inches(bx), Inches(by), Inches(bw), Inches(bh), data
    )
    chart = frame.chart
    set_chart_font(chart, theme.font_family)
    chart.font.size = Pt(r._font_pt(s.caption))
    # 只有显式提供 chart.title 时才在图内加标题，避免与页面标题重复
    title = (spec.title or "").strip()
    chart.has_title = bool(title)
    if title:
        chart.chart_title.text_frame.text = title
        for para in chart.chart_title.text_frame.paragraphs:
            para.alignment = PP_ALIGN.CENTER
            for run in para.runs:
                run.font.size = Pt(r._font_pt(s.section_label + 2))
                run.font.bold = True
                run.font.color.rgb = _rgb(p.dark)
            apply_paragraph_font(para, theme.font_family)
    # 系列配色从 theme palette 取，保持设计系统单源；饼图按扇区着色
    series_colors = [p.blue, p.cyan, p.amber, p.red, p.tint_alt]
    if spec.kind == "pie" and chart.series:
        for idx, point in enumerate(chart.series[0].points):
            point.format.fill.solid()
            point.format.fill.fore_color.rgb = _rgb(
                series_colors[idx % len(series_colors)]
            )
    else:
        for idx, series in enumerate(chart.series):
            color = series_colors[idx % len(series_colors)]
            if spec.kind == "line":
                series.format.line.color.rgb = _rgb(color)
            else:
                series.format.fill.solid()
                series.format.fill.fore_color.rgb = _rgb(color)
    # 多系列需要图例；饼图需要图例标注扇区对应类别
    chart.has_legend = len(spec.series) > 1 or (
        spec.kind == "pie" and len(spec.categories) > 1
    )
    if chart.has_legend and chart.legend is not None:
        chart.legend.include_in_layout = False
    if page.claim:
        _claim_band(r, slide, page, theme)
    _notes(slide, page)



# ---------------- 骨架：flow（顺序流程） ----------------
def _flow(r: Renderer, page: Page) -> None:
    """3–5 个步骤横向顺序排布：圆角步骤卡 + 编号徽标 + 箭头连接，可挂结论带。"""
    theme = r.theme
    p, s = theme.palette, theme.scale
    min_fs = theme.layout.min_font_pt
    slide = r._add_slide(p.bg)
    y0 = _header(r, slide, page, theme)

    steps = page.items
    n = len(steps)
    limit = theme.layout.claim_band_top - 0.15 if page.claim else theme.layout.content_bottom

    x0 = FLOW_LAYOUT["x"]
    total_w = FLOW_LAYOUT["w"]
    gap = FLOW_LAYOUT["gap"]
    card_w = (total_w - gap * (n - 1)) / n
    available_h = limit - y0 - 0.30
    card_h = min(FLOW_LAYOUT["card_max_h"], max(2.20, available_h))
    top = y0 + max(0.05, (limit - y0 - card_h) / 2)

    badge_d = FLOW_LAYOUT["badge_d"]
    badge_top = top + FLOW_LAYOUT["badge_top"]
    badge_cy = badge_top + badge_d / 2
    inner_x_pad = 0.16
    inner_w = card_w - inner_x_pad * 2
    name_y = top + FLOW_LAYOUT["name_top"]
    name_h = FLOW_LAYOUT["name_h"]
    desc_y = name_y + name_h + FLOW_LAYOUT["desc_gap"]
    desc_h = max(0.40, top + card_h - FLOW_LAYOUT["card_bottom_pad"] - desc_y)

    for i, item in enumerate(steps):
        x = x0 + i * (card_w + gap)
        cx = x + card_w / 2
        _rect(slide, x, top, card_w, card_h, p.tint, shape=MSO_SHAPE.ROUNDED_RECTANGLE)
        _circle(slide, cx, badge_cy, badge_d, p.blue)
        number = str(i + 1)
        number_size = fit_font_size(
            number, s.item_name - 2, badge_d, badge_d, min_size=min_fs
        )
        r._add_text(
            slide,
            cx - badge_d / 2,
            badge_top,
            badge_d,
            badge_d,
            [(number, number_size, p.white, True)],
            anchor=MIDDLE,
            align=CENTER,
        )
        name_size = fit_font_size(item.name, s.item_name, inner_w, name_h, min_size=min_fs)
        r._add_text(
            slide,
            x + inner_x_pad,
            name_y,
            inner_w,
            name_h,
            [(item.name, name_size, p.dark, True)],
            anchor=MIDDLE,
            align=CENTER,
        )
        if item.desc:
            desc_size = fit_font_size(item.desc, s.body, inner_w, desc_h, min_size=min_fs)
            r._add_text(
                slide,
                x + inner_x_pad,
                desc_y,
                inner_w,
                desc_h,
                [(item.desc, desc_size, p.mute, False)],
                anchor=MIDDLE,
                align=CENTER,
            )
        if i < n - 1:
            arrow_w = min(0.30, gap - 0.14)
            arrow_h = FLOW_LAYOUT["arrow_h"]
            arrow_x = x + card_w + (gap - arrow_w) / 2
            arrow_y = top + card_h / 2 - arrow_h / 2
            _arrow(slide, arrow_x, arrow_y, arrow_w, arrow_h, p.blue)

    if page.claim:
        _claim_band(r, slide, page, theme)
    _notes(slide, page)


# ---------------- 骨架：matrix（2 列卡片矩阵） ----------------
def _matrix(r: Renderer, page: Page) -> None:
    """4–6 个要点排成 2 列卡片矩阵：4 条 2×2，5/6 条 2×3（5 条末行通栏）。"""
    theme = r.theme
    p, s = theme.palette, theme.scale
    min_fs = theme.layout.min_font_pt
    slide = r._add_slide(p.bg)
    y0 = _header(r, slide, page, theme)

    items = page.items
    n = len(items)
    limit = theme.layout.claim_band_top - 0.15 if page.claim else theme.layout.content_bottom

    x0 = MATRIX_LAYOUT["x"]
    total_w = MATRIX_LAYOUT["w"]
    col_gap = MATRIX_LAYOUT["col_gap"]
    row_gap = MATRIX_LAYOUT["row_gap"]
    rows = 2 if n == 4 else 3
    col_w = (total_w - col_gap) / 2
    usable_h = limit - y0 - 0.20
    row_max_h = MATRIX_LAYOUT["row_max_h_2"] if rows == 2 else MATRIX_LAYOUT["row_max_h_3"]
    row_h = min(row_max_h, (usable_h - row_gap * (rows - 1)) / rows)
    grid_h = row_h * rows + row_gap * (rows - 1)
    top = y0 + MATRIX_LAYOUT["top_margin"] + max(0.0, (usable_h - grid_h) / 2)

    badge_d = MATRIX_LAYOUT["badge_d"]
    badge_left_pad = MATRIX_LAYOUT["badge_left_pad"]
    text_offset = badge_left_pad + badge_d + MATRIX_LAYOUT["text_gap"]
    text_right_pad = MATRIX_LAYOUT["text_right_pad"]

    name_h = 0.52 if rows == 2 else 0.38
    name_gap = 0.08 if rows == 2 else 0.04
    desc_h = min(0.86, max(0.50, row_h - name_h - name_gap - 0.22))
    group_h = name_h + name_gap + desc_h

    for i, item in enumerate(items):
        if n == 5 and i == 4:
            row_idx = rows - 1
            card_x = x0
            card_w = total_w
        else:
            row_idx = i // 2
            card_x = x0 + (i % 2) * (col_w + col_gap)
            card_w = col_w
        card_y = top + row_idx * (row_h + row_gap)

        _rect(
            slide, card_x, card_y, card_w, row_h, p.tint,
            shape=MSO_SHAPE.ROUNDED_RECTANGLE,
        )
        badge_x = card_x + badge_left_pad
        badge_cy = card_y + row_h / 2
        _circle(slide, badge_x + badge_d / 2, badge_cy, badge_d, p.blue)
        number = str(i + 1)
        number_size = fit_font_size(
            number, s.item_name - 2, badge_d, badge_d, min_size=min_fs
        )
        r._add_text(
            slide,
            badge_x,
            badge_cy - badge_d / 2,
            badge_d,
            badge_d,
            [(number, number_size, p.white, True)],
            anchor=MIDDLE,
            align=CENTER,
        )
        text_x = card_x + text_offset
        text_w = card_w - text_offset - text_right_pad
        text_top = card_y + (row_h - group_h) / 2
        name_size = fit_font_size(item.name, s.item_name, text_w, name_h, min_size=min_fs)
        r._add_text(
            slide,
            text_x,
            text_top,
            text_w,
            name_h,
            [(item.name, name_size, p.dark, True)],
            anchor=MIDDLE,
        )
        if item.desc:
            desc_size = fit_font_size(item.desc, s.body, text_w, desc_h, min_size=min_fs)
            r._add_text(
                slide,
                text_x,
                text_top + name_h + name_gap,
                text_w,
                desc_h,
                [(item.desc, desc_size, p.mute, False)],
                anchor=MIDDLE,
            )

    if page.claim:
        _claim_band(r, slide, page, theme)
    _notes(slide, page)


# ---------------- 骨架：cover（深底封面 + 元信息行） ----------------
def _cover(r: Renderer, page: Page) -> None:
    """深底全幅封面：强调竖条 + 大标题 + 副标题 + 底部元信息行。"""
    theme = r.theme
    p, s = theme.palette, theme.scale
    title_lines = split_text_lines(page.title)
    if not title_lines:
        raise ValueError("cover 骨架缺少标题")
    meta_lines: list[str] = []
    for item in page.items:
        meta_lines.extend(split_text_lines(item.name))
        if item.desc:
            meta_lines.extend(split_text_lines(item.desc))
    if page.claim:
        meta_lines.extend(split_text_lines(page.claim))
    if len(meta_lines) > int(COVER_LAYOUT["meta_max_lines"]):
        raise ValueError(
            f"cover 骨架元信息容量上限 {int(COVER_LAYOUT['meta_max_lines'])} 行，"
            f"收到 {len(meta_lines)} 行；超出内容不得静默截断"
        )
    subtitle_lines = split_text_lines(page.subtitle) if page.subtitle else []
    slide = _background_slide(r, p.dark)
    title_size = _render_lines_size(
        r,
        title_lines,
        s.cover_title,
        COVER_LAYOUT["title_w"],
        COVER_LAYOUT["title_h"],
        "cover 标题",
        prefer_single_line=True,
    )
    r._add_text(
        slide,
        COVER_LAYOUT["title_x"],
        COVER_LAYOUT["title_y"],
        COVER_LAYOUT["title_w"],
        COVER_LAYOUT["title_h"],
        [(line, title_size, p.white, True) for line in title_lines],
        anchor=MIDDLE,
    )
    if subtitle_lines:
        subtitle_size = _render_lines_size(
            r,
            subtitle_lines,
            s.cover_sub,
            COVER_LAYOUT["subtitle_w"],
            COVER_LAYOUT["subtitle_h"],
            "cover 副标题",
        )
        r._add_text(
            slide,
            COVER_LAYOUT["subtitle_x"],
            COVER_LAYOUT["subtitle_y"],
            COVER_LAYOUT["subtitle_w"],
            COVER_LAYOUT["subtitle_h"],
            [(line, subtitle_size, p.cyan, False) for line in subtitle_lines],
        )
    if meta_lines:
        meta_size = _render_lines_size(
            r,
            meta_lines,
            s.section_label,
            COVER_LAYOUT["meta_w"],
            COVER_LAYOUT["meta_h"],
            "cover 元信息",
        )
        r._add_text(
            slide,
            COVER_LAYOUT["meta_x"],
            COVER_LAYOUT["meta_y"],
            COVER_LAYOUT["meta_w"],
            COVER_LAYOUT["meta_h"],
            [(line, meta_size, p.white, False) for line in meta_lines],
        )
    _rect(
        slide,
        COVER_LAYOUT["bar_x"],
        COVER_LAYOUT["bar_y"],
        COVER_LAYOUT["bar_w"],
        COVER_LAYOUT["bar_h"],
        p.cyan,
    )
    _rect(
        slide,
        COVER_LAYOUT["rule_x"],
        COVER_LAYOUT["rule_y"],
        COVER_LAYOUT["rule_w"],
        COVER_LAYOUT["rule_h"],
        p.blue,
    )
    _notes(slide, page)


# ---------------- 骨架：summary（深底结论页） ----------------
def _summary(r: Renderer, page: Page) -> None:
    """深底全幅结论页：标题区 + 逐行结论要点（强调条/分隔线）+ 可选结论句。"""
    theme = r.theme
    p, s = theme.palette, theme.scale
    items = page.items
    if len(items) > int(SUMMARY_LAYOUT["items_max"]):
        raise ValueError(
            f"summary 骨架要点容量上限 {int(SUMMARY_LAYOUT['items_max'])} 条，"
            f"收到 {len(items)} 条；超出内容不得静默截断"
        )
    title_lines = split_text_lines(page.title)
    if not title_lines:
        raise ValueError("summary 骨架缺少标题")
    subtitle_lines = split_text_lines(page.subtitle) if page.subtitle else []
    claim_lines = split_text_lines(page.claim) if page.claim else []
    slide = _background_slide(r, p.dark)
    title_size = _render_lines_size(
        r,
        title_lines,
        s.page_title,
        SUMMARY_LAYOUT["title_w"],
        SUMMARY_LAYOUT["title_h"],
        "summary 标题",
        prefer_single_line=True,
    )
    r._add_text(
        slide,
        SUMMARY_LAYOUT["title_x"],
        SUMMARY_LAYOUT["title_y"],
        SUMMARY_LAYOUT["title_w"],
        SUMMARY_LAYOUT["title_h"],
        [(line, title_size, p.white, True) for line in title_lines],
    )
    if subtitle_lines:
        subtitle_size = _render_lines_size(
            r,
            subtitle_lines,
            s.section_label + 2,
            SUMMARY_LAYOUT["subtitle_w"],
            SUMMARY_LAYOUT["subtitle_h"],
            "summary 副标题",
        )
        r._add_text(
            slide,
            SUMMARY_LAYOUT["subtitle_x"],
            SUMMARY_LAYOUT["subtitle_y"],
            SUMMARY_LAYOUT["subtitle_w"],
            SUMMARY_LAYOUT["subtitle_h"],
            [(line, subtitle_size, p.cyan, False) for line in subtitle_lines],
        )
    row_decorations: list[tuple[float, float, float, float, str]] = []
    if items:
        row_h, gap, first_y, _ = summary_row_geometry(
            len(items), has_subtitle=bool(subtitle_lines), has_claim=bool(claim_lines)
        )
        y = first_y
        for idx, item in enumerate(items):
            if idx > 0:
                row_decorations.append(
                    (
                        SUMMARY_LAYOUT["row_x"],
                        y - gap / 2,
                        SUMMARY_LAYOUT["row_w"],
                        SUMMARY_LAYOUT["divider_h"],
                        p.panel,
                    )
                )
            accent_h = max(
                SUMMARY_LAYOUT["accent_h_min"],
                min(
                    SUMMARY_LAYOUT["accent_h_max"],
                    row_h - SUMMARY_LAYOUT["accent_h_inset"],
                ),
            )
            row_decorations.append(
                (
                    SUMMARY_LAYOUT["accent_x"],
                    y + SUMMARY_LAYOUT["accent_top_pad"],
                    SUMMARY_LAYOUT["accent_w"],
                    accent_h,
                    p.cyan,
                )
            )
            name_lines = split_text_lines(item.name)
            if not name_lines:
                raise ValueError("summary 骨架要点不能为空")
            desc_lines = (
                split_text_lines(item.desc) if item.desc and item.desc.strip() else []
            )
            name_h = SUMMARY_LAYOUT["name_h"]
            if desc_lines:
                desc_h = row_h - name_h - SUMMARY_LAYOUT["desc_gap"]
                if desc_h < SUMMARY_LAYOUT["desc_h_min"]:
                    raise ValueError(
                        "summary 骨架要点与说明超出当前行高容量，需精简或拆页"
                    )
                name_size = _render_lines_size(
                    r,
                    name_lines,
                    s.item_name + 2,
                    SUMMARY_LAYOUT["text_w"],
                    name_h,
                    "summary 要点标题",
                )
                r._add_text(
                    slide,
                    SUMMARY_LAYOUT["text_x"],
                    y,
                    SUMMARY_LAYOUT["text_w"],
                    name_h,
                    [(line, name_size, p.white, True) for line in name_lines],
                )
                desc_size = _render_lines_size(
                    r,
                    desc_lines,
                    s.body,
                    SUMMARY_LAYOUT["text_w"],
                    desc_h,
                    "summary 要点说明",
                )
                r._add_text(
                    slide,
                    SUMMARY_LAYOUT["text_x"],
                    y + name_h,
                    SUMMARY_LAYOUT["text_w"],
                    desc_h,
                    [(line, desc_size, p.cyan, False) for line in desc_lines],
                )
            else:
                name_size = _render_lines_size(
                    r,
                    name_lines,
                    s.item_name + 2,
                    SUMMARY_LAYOUT["text_w"],
                    name_h,
                    "summary 要点文本",
                )
                r._add_text(
                    slide,
                    SUMMARY_LAYOUT["text_x"],
                    y,
                    SUMMARY_LAYOUT["text_w"],
                    name_h,
                    [(line, name_size, p.white, True) for line in name_lines],
                )
            y += row_h + gap
    if claim_lines:
        claim_h = SUMMARY_LAYOUT["claim_h"]
        claim_size = _render_lines_size(
            r,
            claim_lines,
            s.caption + 2,
            SUMMARY_LAYOUT["text_w"],
            claim_h,
            "summary 结论句",
        )
        r._add_text(
            slide,
            SUMMARY_LAYOUT["text_x"],
            SUMMARY_LAYOUT["bottom_limit"] - claim_h,
            SUMMARY_LAYOUT["text_w"],
            claim_h,
            [(line, claim_size, p.white, True) for line in claim_lines],
        )
    if not items and not claim_lines:
        row_decorations.append(
            (
                SUMMARY_LAYOUT["empty_rule_x"],
                SUMMARY_LAYOUT["empty_rule_y"],
                SUMMARY_LAYOUT["empty_rule_w"],
                SUMMARY_LAYOUT["empty_rule_h"],
                p.cyan,
            )
        )
    _rect(
        slide,
        SUMMARY_LAYOUT["bar_x"],
        SUMMARY_LAYOUT["bar_y"],
        SUMMARY_LAYOUT["bar_w"],
        SUMMARY_LAYOUT["bar_h"],
        p.cyan,
    )
    for x, y, w, h, color in row_decorations:
        _rect(slide, x, y, w, h, color)
    _notes(slide, page)


REGISTRY: dict[str, Callable[[Renderer, Page], None]] = {
    "track": _track,
    "stat": _stat,
    "topology": _topology,
    "hero": _hero,
    "split": _split,
    "table": _table,
    "chart": _chart,
    "flow": _flow,
    "matrix": _matrix,
    "cover": _cover,
    "summary": _summary,
}


def render_skeleton(r: Renderer, page: Page) -> None:
    """按 page.skeleton 分发；未知骨架直接报错，不静默降级。

    带容量口径的骨架在分发前硬校验：空条目页、条目不足与超容量条目直接抛
    ValueError，不静默退化为标题页、不静默截断或压缩多余条目。
    """
    key = page.skeleton or ""
    fn = REGISTRY.get(key)
    if fn is None:
        raise ValueError(f"未知骨架 skeleton={key!r}，可选 {tuple(REGISTRY)}")
    cap = SKELETON_CAPACITY.get(key)
    if cap is not None:
        n = len(page.items)
        if n == 0:
            raise ValueError(f"骨架 {key} 至少需要一个条目，空条目页不静默退化为标题页")
        if n > cap:
            raise ValueError(
                f"骨架 {key} 容量上限 {cap} 条，收到 {n} 条；超出条目不得静默截断"
            )
        min_items = SKELETON_MIN_ITEMS.get(key)
        if min_items is not None and n < min_items:
            raise ValueError(
                f"骨架 {key} 条目不足：至少需要 {min_items} 条，收到 {n} 条；"
                "不得静默降级"
            )
    fn(r, page)


def skeleton_keys() -> tuple[str, ...]:
    return tuple(REGISTRY)
