"""质量门：对生成的 PPTX 做静态硬检查。

覆盖：
- 字体名与投影级字号；
- 元素几何越界（形状不得超出画布）；
- 文字与页面背景的 WCAG 对比度（AA）；
- 文本容量溢出（估算行数×行高是否超出文本框，抓"字压字"）；
- 文本框区域重叠。
视觉留白与精确文本度量仍由逐页渲染回看补充。
"""

from __future__ import annotations

import colorsys
import math
from dataclasses import dataclass

from pptx.enum.dml import MSO_FILL_TYPE
from pptx.oxml.ns import qn
from pptx.presentation import Presentation
from pptx.util import Inches

from pptforge.theme import FONT_FAMILY, is_font_family_allowed

# 投影级最小字号（pt），脚注为全稿下限
MIN_RUN_SIZE = 13

# WCAG AA 对比度阈值
CONTRAST_BODY = 4.5
CONTRAST_LARGE = 3.0
LARGE_TEXT_PT = 18
BOLD_LARGE_TEXT_PT = 14

# 几何容差：允许贴边，不允许实质越界
_TOL_EMU = Inches(0.02)

# 文本溢出容差（英寸）：中文宽度估算存在误差，留出余量避免误报
OVERFLOW_TOL_IN = 0.10

# 文本框重叠判定：相交面积阈值（平方英寸）
OVERLAP_MIN_AREA = 0.15

_EMU_PER_INCH = 914400
_A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"


@dataclass
class GateReport:
    issues: list[str]

    @property
    def ok(self) -> bool:
        return not self.issues


def _run_font_names(run) -> set[str]:
    names = set()
    if run.font.name:
        names.add(run.font.name)
    rPr = run._r.find(qn("a:rPr"))
    if rPr is not None:
        for tag in ("a:ea", "a:cs"):
            el = rPr.find(qn(tag))
            if el is not None and el.get("typeface"):
                names.add(el.get("typeface"))
    return names


def _relative_luminance(hex_color: str) -> float:
    channels = [int(hex_color[i : i + 2], 16) / 255 for i in (0, 2, 4)]

    def linearize(c: float) -> float:
        return c / 12.92 if c <= 0.03928 else ((c + 0.055) / 1.055) ** 2.4

    r, g, b = (linearize(c) for c in channels)
    return 0.2126 * r + 0.7152 * g + 0.0722 * b


def _contrast_ratio(hex_a: str, hex_b: str) -> float:
    lum_a = _relative_luminance(hex_a)
    lum_b = _relative_luminance(hex_b)
    hi, lo = max(lum_a, lum_b), min(lum_a, lum_b)
    return (hi + 0.05) / (lo + 0.05)


def _valid_hex(value: str | None) -> str | None:
    if not isinstance(value, str):
        return None
    raw = value.strip()
    if len(raw) == 6 and all(ch in "0123456789abcdefABCDEF" for ch in raw):
        return raw.upper()
    return None


def _theme_color_map(slide) -> dict[str, str]:
    """读取 slide master 关联 theme 的 clrScheme，用于解析 p:bg schemeClr。"""
    try:
        master = slide.slide_layout.slide_master
        theme_blob = None
        for rel in master.part.rels.values():
            if not rel.is_external and rel.reltype.endswith("/theme"):
                theme_blob = rel.target_part.blob
                break
        if theme_blob is None:
            return {}
        from xml.etree import ElementTree as ET

        root = ET.fromstring(theme_blob)
        clr_scheme = root.find(f".//{{{_A_NS}}}clrScheme")
        if clr_scheme is None:
            return {}
        colors: dict[str, str] = {}
        for slot in clr_scheme:
            slot_name = slot.tag.rsplit("}", 1)[-1]
            for child in slot:
                child_tag = child.tag.rsplit("}", 1)[-1]
                raw = None
                if child_tag == "srgbClr":
                    raw = child.get("val")
                elif child_tag == "sysClr":
                    raw = child.get("lastClr") or child.get("val")
                color = _valid_hex(raw)
                if color is not None:
                    colors[slot_name] = color
                    break
        return colors
    except Exception:
        return {}


_SCHEME_ALIASES = {
    "tx1": "dk1",
    "bg1": "lt1",
    "tx2": "dk2",
    "bg2": "lt2",
    "dk1": "tx1",
    "lt1": "bg1",
    "dk2": "tx2",
    "lt2": "bg2",
}
_BG_COLOR_TRANSFORMS = {"tint", "shade", "lumMod", "lumOff", "satMod"}
_BG_ABSENT = "absent"
_BG_SOLID = "solid"
_BG_UNSUPPORTED = "unsupported"


def _rgb_tuple(hex_color: str) -> tuple[float, float, float]:
    return (
        int(hex_color[0:2], 16) / 255.0,
        int(hex_color[2:4], 16) / 255.0,
        int(hex_color[4:6], 16) / 255.0,
    )


def _rgb_hex(rgb: tuple[float, float, float]) -> str:
    return "".join(
        f"{max(0, min(255, round(channel * 255))):02X}" for channel in rgb
    )


def _apply_bg_color_transform(hex_color: str, tag: str, value: float) -> str:
    rgb = _rgb_tuple(hex_color)
    r, g, b = rgb
    if tag == "tint":
        factor = max(0.0, value / 100000.0)
        return _rgb_hex(
            (
                r * factor + (1.0 - factor),
                g * factor + (1.0 - factor),
                b * factor + (1.0 - factor),
            )
        )
    if tag == "shade":
        factor = max(0.0, value / 100000.0)
        return _rgb_hex((r * factor, g * factor, b * factor))
    hue, lightness, saturation = colorsys.rgb_to_hls(*rgb)
    if tag == "lumMod":
        lightness = max(0.0, min(1.0, lightness * value / 100000.0))
    elif tag == "lumOff":
        lightness = max(0.0, min(1.0, lightness + value / 100000.0))
    elif tag == "satMod":
        saturation = max(0.0, min(1.0, saturation * value / 100000.0))
    else:
        raise ValueError(f"unsupported color transform: {tag}")
    rgb_out = colorsys.hls_to_rgb(hue, lightness, saturation)
    return _rgb_hex((rgb_out[0], rgb_out[1], rgb_out[2]))


def _resolve_bg_color_element(
    color_el, theme_colors: dict[str, str]
) -> tuple[str | None, str | None]:
    tag = color_el.tag.rsplit("}", 1)[-1]
    if tag == "srgbClr":
        base = _valid_hex(color_el.get("val"))
    elif tag == "schemeClr":
        key = (color_el.get("val") or "").strip()
        candidates = [key]
        alias = _SCHEME_ALIASES.get(key)
        if alias:
            candidates.append(alias)
        base = next(
            (
                color
                for candidate in candidates
                if (color := _valid_hex(theme_colors.get(candidate))) is not None
            ),
            None,
        )
    elif tag == "sysClr":
        base = _valid_hex(color_el.get("lastClr") or color_el.get("val"))
    else:
        return None, f"unsupported color model: {tag}"
    if base is None:
        return None, "invalid color value"
    color = base
    for child in color_el:
        child_name = child.tag.rsplit("}", 1)[-1]
        if child_name not in _BG_COLOR_TRANSFORMS:
            return None, f"unsupported color transform: {child_name}"
        raw_value = child.get("val")
        try:
            value = float(raw_value) if raw_value is not None else None
        except ValueError:
            value = None
        if value is None or not math.isfinite(value):
            return None, f"invalid color transform value: {child_name}"
        color = _apply_bg_color_transform(color, child_name, value)
    return color, None


def _xml_bg_state(root, theme_colors: dict[str, str]) -> tuple[str, str | None]:
    c_sld = root.find(qn("p:cSld"))
    if c_sld is None:
        return _BG_ABSENT, None
    bg = c_sld.find(qn("p:bg"))
    if bg is None:
        return _BG_ABSENT, None
    bg_pr = bg.find(qn("p:bgPr"))
    if bg_pr is None:
        # bgRef or unknown p:bg representation: do not fall through to lower roots
        return _BG_UNSUPPORTED, None
    solid = bg_pr.find(qn("a:solidFill"))
    if solid is None:
        # gradFill/blipFill/patternFill/noFill on this level
        return _BG_UNSUPPORTED, None
    children = list(solid)
    if len(children) != 1:
        return _BG_UNSUPPORTED, None
    color, reason = _resolve_bg_color_element(children[0], theme_colors)
    if color is None or reason is not None:
        return _BG_UNSUPPORTED, None
    return _BG_SOLID, color


def _is_textbox_shape(shape) -> bool:
    """Whether shape is a real text box (p:cNvSpPr@txBox=1), not an autoshape."""
    try:
        nv_sp_pr = shape._element.find(qn("p:nvSpPr"))
        if nv_sp_pr is None:
            return False
        c_nv_sp_pr = nv_sp_pr.find(qn("p:cNvSpPr"))
        if c_nv_sp_pr is None:
            return False
        return c_nv_sp_pr.get("txBox") in ("1", "true", "True")
    except Exception:
        return False


def _style_fill_ref(shape) -> tuple[bool, int | None]:
    """Return (has_fill_ref, idx) for p:style/a:fillRef."""
    try:
        style = shape._element.find(qn("p:style"))
    except Exception:
        return False, None
    if style is None:
        return False, None
    fill_ref = style.find(qn("a:fillRef"))
    if fill_ref is None:
        return False, None
    raw_idx = fill_ref.get("idx")
    try:
        idx = int(raw_idx) if raw_idx is not None else None
    except ValueError:
        idx = None
    return True, idx


def _full_bleed_shape_state(
    shape, width: int, height: int
) -> tuple[str, str | None]:
    """Classify a full-bleed shape: not_bleed/transparent/solid/unknown."""
    if None in (shape.left, shape.top, shape.width, shape.height):
        return "not_bleed", None
    if not (
        abs(shape.left) <= _TOL_EMU
        and abs(shape.top) <= _TOL_EMU
        and abs(shape.width - width) <= _TOL_EMU
        and abs(shape.height - height) <= _TOL_EMU
    ):
        return "not_bleed", None
    try:
        fill = shape.fill
        fill_type = fill.type
    except Exception:
        return "unknown", None
    if fill_type == MSO_FILL_TYPE.SOLID:
        try:
            color = _valid_hex(str(fill.fore_color.rgb))
        except Exception:
            return "unknown", None
        if color is None:
            return "unknown", None
        return "solid", color
    if fill_type == MSO_FILL_TYPE.BACKGROUND:
        # explicit <a:noFill/>: transparent regardless of text frame
        return "transparent", None
    if fill_type is None:
        has_fill_ref, fill_ref_idx = _style_fill_ref(shape)
        if has_fill_ref:
            if fill_ref_idx is None or fill_ref_idx != 0:
                # style-derived opaque/theme fill (idx!=0) or unparsable idx
                return "unknown", None
            # idx==0 means no fill style; only known text boxes are transparent
            if _is_textbox_shape(shape):
                return "transparent", None
            return "unknown", None
        if _is_textbox_shape(shape):
            # known text box with no inherited fill style and no explicit fill
            return "transparent", None
        return "unknown", None
    # gradient / picture / pattern fill: background unknown, stop inheritance
    return "unknown", None


def _slide_background_hex(slide, width: int, height: int) -> str | None:
    """提取页面背景色。

    优先满版形状（按 z-order 顶层优先）；无满版形状时按 slide -> layout -> master
    解析 p:bg 纯色填充。遇到 slide/layout 级不可解析背景（gradFill/blipFill/bgRef、
    颜色变换不支持等）立即停止向下回退，避免拿低层颜色误判对比度。
    """
    for shape in reversed(list(slide.shapes)):
        state, color = _full_bleed_shape_state(shape, width, height)
        if state == "not_bleed" or state == "transparent":
            continue
        if state == "solid":
            return color
        return None
    roots = []
    try:
        roots = [
            slide._element,
            slide.slide_layout._element,
            slide.slide_layout.slide_master._element,
        ]
    except Exception:
        roots = []
    theme_colors: dict[str, str] | None = None
    for root in roots:
        if root is None:
            continue
        if theme_colors is None:
            theme_colors = _theme_color_map(slide)
        state, color = _xml_bg_state(root, theme_colors)
        if state == _BG_SOLID:
            return color
        if state == _BG_UNSUPPORTED:
            return None
    return None


def _check_fonts(slide_idx: int, slide, issues: list[str]) -> None:
    for shape in slide.shapes:
        if not shape.has_text_frame:
            continue
        for para in shape.text_frame.paragraphs:
            for run in para.runs:
                names = _run_font_names(run)
                if names and not all(is_font_family_allowed(name) for name in names):
                    issues.append(
                        f"P{slide_idx} 字体非{FONT_FAMILY}：{run.text[:20]!r} -> {names}"
                    )
                if run.font.size is not None:
                    size_pt = run.font.size.pt
                    if size_pt < MIN_RUN_SIZE:
                        issues.append(
                            f"P{slide_idx} 字号 {size_pt}pt 低于下限"
                            f" {MIN_RUN_SIZE}：{run.text[:20]!r}"
                        )


def _check_bounds(
    slide_idx: int, slide, width: int, height: int, issues: list[str]
) -> None:
    for shape in slide.shapes:
        if shape.left is None or shape.top is None:
            continue
        right = shape.left + shape.width
        bottom = shape.top + shape.height
        if (
            shape.left < -_TOL_EMU
            or shape.top < -_TOL_EMU
            or right > width + _TOL_EMU
            or bottom > height + _TOL_EMU
        ):
            issues.append(
                f"P{slide_idx} 元素越界：{shape.shape_type} "
                f"({shape.left},{shape.top},{shape.width},{shape.height}) 超出画布"
            )


def _solid_rects(slide) -> list[tuple[float, float, float, float, str]]:
    """收集非文本实心形状的矩形与填充色，按绘制顺序（先画的在下）。"""
    rects: list[tuple[float, float, float, float, str]] = []
    for shape in slide.shapes:
        if shape.has_text_frame and shape.text_frame.text.strip():
            continue
        if None in (shape.left, shape.top, shape.width, shape.height):
            continue
        try:
            color = str(shape.fill.fore_color.rgb)
        except Exception:
            continue
        rects.append(
            (
                shape.left / _EMU_PER_INCH,
                shape.top / _EMU_PER_INCH,
                (shape.left + shape.width) / _EMU_PER_INCH,
                (shape.top + shape.height) / _EMU_PER_INCH,
                color,
            )
        )
    return rects


def _effective_bg(
    rects: list[tuple[float, float, float, float, str]], cx: float, cy: float
) -> str | None:
    """取覆盖该点的最上层实心形状颜色；这正是文字实际压住的背景。"""
    for x0, y0, x1, y1, color in reversed(rects):
        if x0 <= cx <= x1 and y0 <= cy <= y1:
            return color
    return None


def _check_contrast(
    slide_idx: int,
    slide,
    bg_hex: str | None,
    issues: list[str],
    rects: list[tuple[float, float, float, float, str]],
) -> None:
    for shape in slide.shapes:
        if not shape.has_text_frame or not shape.text_frame.text.strip():
            continue
        # 以文字框中心点落在的色块为准；没有色块则回退页面背景
        shape_bg = bg_hex
        if None not in (shape.left, shape.top, shape.width, shape.height):
            # 注意：中心 = left + width/2，不是 (left+width)/2
            cx = (shape.left + shape.width / 2) / _EMU_PER_INCH
            cy = (shape.top + shape.height / 2) / _EMU_PER_INCH
            shape_bg = _effective_bg(rects, cx, cy) or bg_hex
        if shape_bg is None:
            continue
        for para in shape.text_frame.paragraphs:
            for run in para.runs:
                try:
                    fg_hex = str(run.font.color.rgb)
                except Exception:
                    continue
                ratio = _contrast_ratio(fg_hex, shape_bg)
                size_pt = run.font.size.pt if run.font.size is not None else 0
                is_bold = bool(run.font.bold)
                is_large = size_pt >= LARGE_TEXT_PT or (
                    is_bold and size_pt >= BOLD_LARGE_TEXT_PT
                )
                threshold = CONTRAST_LARGE if is_large else CONTRAST_BODY
                if ratio < threshold:
                    issues.append(
                        f"P{slide_idx} 对比度 {ratio:.2f} 低于 {threshold}："
                        f"{run.text[:20]!r}（{fg_hex} 对 {shape_bg}）"
                    )


def _char_em(ch: str) -> float:
    """单字符宽度（以 em 计）：全角按 1.0，半角按 0.55 估算。"""
    return 0.55 if ord(ch) < 128 else 1.0


def _estimate_text_height(shape) -> tuple[float, float] | None:
    """估算文本所需高度与框高（英寸）；无法估算（无字号）返回 None。"""
    if not shape.has_text_frame:
        return None
    if shape.width is None or shape.height is None:
        return None
    # 减去左右内边距，得到可用文本宽度
    box_w = shape.width / _EMU_PER_INCH - 0.10
    box_h = shape.height / _EMU_PER_INCH
    if box_w <= 0.2:
        return None
    need = 0.0
    measured = False
    for para in shape.text_frame.paragraphs:
        runs = [r for r in para.runs if r.font.size is not None]
        if not runs:
            continue
        measured = True
        size = max(r.font.size.pt for r in runs if r.font.size is not None)
        em_width = sum(_char_em(ch) * size / 72 for r in runs for ch in r.text)
        lines = max(1, math.ceil(em_width / box_w))
        need += lines * size * 1.28 / 72
    if not measured:
        return None
    return need, box_h


def _check_text_overflow(slide_idx: int, slide, issues: list[str]) -> None:
    """文本超出文本框容量会压到相邻元素，渲染图上表现为字叠字。"""
    for shape in slide.shapes:
        estimate = _estimate_text_height(shape)
        if estimate is None:
            continue
        need, box_h = estimate
        if need > box_h + OVERFLOW_TOL_IN:
            text = shape.text_frame.text.strip().replace("\n", " ")[:24]
            issues.append(
                f"P{slide_idx} 文本溢出：{text!r} 约需 {need:.2f}in 超出框高 {box_h:.2f}in"
            )


def _check_text_overlap(slide_idx: int, slide, issues: list[str]) -> None:
    """两个含文字的文本框区域相交，说明版面排挤，须重排。"""
    boxes: list[tuple[str, float, float, float, float]] = []
    for shape in slide.shapes:
        if not shape.has_text_frame or not shape.text_frame.text.strip():
            continue
        if None in (shape.left, shape.top, shape.width, shape.height):
            continue
        boxes.append(
            (
                shape.text_frame.text.strip().replace("\n", " ")[:16],
                shape.left / _EMU_PER_INCH,
                shape.top / _EMU_PER_INCH,
                (shape.left + shape.width) / _EMU_PER_INCH,
                (shape.top + shape.height) / _EMU_PER_INCH,
            )
        )
    for i in range(len(boxes)):
        for j in range(i + 1, len(boxes)):
            a, b = boxes[i], boxes[j]
            dx = min(a[3], b[3]) - max(a[1], b[1])
            dy = min(a[4], b[4]) - max(a[2], b[2])
            if dx > 0 and dy > 0 and dx * dy > OVERLAP_MIN_AREA:
                issues.append(
                    f"P{slide_idx} 文本框重叠：{a[0]!r} 与 {b[0]!r} 相交 {dx * dy:.2f}in²"
                )


def run_gates(prs: Presentation) -> GateReport:
    issues: list[str] = []
    width, height = prs.slide_width, prs.slide_height
    assert width is not None and height is not None
    for slide_idx, slide in enumerate(prs.slides, start=1):
        _check_fonts(slide_idx, slide, issues)
        _check_bounds(slide_idx, slide, width, height, issues)
        _check_text_overflow(slide_idx, slide, issues)
        _check_text_overlap(slide_idx, slide, issues)
        bg_hex = _slide_background_hex(slide, width, height)
        rects = _solid_rects(slide)
        _check_contrast(slide_idx, slide, bg_hex, issues, rects)
    return GateReport(issues)
