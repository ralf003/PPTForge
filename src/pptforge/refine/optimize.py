"""Refine optimize strategy (RF-021): deterministic redesign of messy text slides.

策略：仅对 ``role_hint == "content"`` 且全部为普通文本框的页面，把源文本重排到
PPTForge 确定性 ``track`` 骨架（统一微软雅黑字体、主题配色、网格间距与层次），
内容不丢字、不改写数字/引用/专有名词；不满足条件（非文本对象、标题/正文层次
不清、结论条目缺少底部位置线索、超过骨架容量、降级/不支持对象）时显式返回
原因，由计划层记录非阻塞 fallback（页面保留原版式）或 needs_user，不静默改写。
"""

from __future__ import annotations

from typing import Any

from pptforge.engine.skeletons import TRACK_LAYOUT, fit_font_size, text_fits_box
from pptforge.models import Item, Page
from pptforge.refine.ir import SourceElement, SourceSlide
from pptforge.refine.template import TemplateProfile
from pptforge.theme import (
    FONT_FAMILY,
    SLIDE_HEIGHT_IN,
    SLIDE_WIDTH_IN,
    Palette,
    Theme,
)

OPTIMIZE_STRATEGIES = ("preserve", "optimize")
OPTIMIZE_SKELETON = "track"
OPTIMIZE_REASON = "optimize：文本页按 track 骨架重排（统一字体/配色/间距）"
_MIN_CONTRAST = 4.5
_UNKNOWN_FONT_PT = 18.0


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


def build_optimized_page(
    slide: SourceSlide,
    slide_width_in: float | None = None,
    slide_height_in: float | None = None,
) -> tuple[dict[str, Any] | None, str]:
    """Return deterministic optimize spec for an eligible text-only content page."""
    width = slide_width_in if slide_width_in and slide_width_in > 0 else SLIDE_WIDTH_IN
    height = slide_height_in if slide_height_in and slide_height_in > 0 else SLIDE_HEIGHT_IN
    sx = width / SLIDE_WIDTH_IN
    sy = height / SLIDE_HEIGHT_IN
    font_scale = min(sx, sy)
    if slide.role_hint != "content":
        return None, "仅 content 页参与骨架重排"
    elements = slide.flat_elements()
    if not elements:
        return None, "页面无元素"
    for element in elements:
        if element.kind != "text":
            return None, f"含非文本对象（{element.kind}）"
        if element.unsupported_reason or element.degradation_note:
            return None, "含不支持/降级对象"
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
    theme = Theme()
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
    if skeleton != OPTIMIZE_SKELETON:
        raise ValueError(f"未知优化骨架：{skeleton!r}")
    title = spec.get("title")
    raw_items = spec.get("items")
    if (
        not isinstance(title, str)
        or not title.strip()
        or not isinstance(raw_items, list)
        or not raw_items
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
    page = Page(
        role="content",
        title=title,
        items=items,
        skeleton=OPTIMIZE_SKELETON,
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
