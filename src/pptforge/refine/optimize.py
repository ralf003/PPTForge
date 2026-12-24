"""Refine optimize strategy (RF-021): deterministic redesign of messy text slides.

策略：仅对 ``role_hint == "content"`` 且全部为普通文本框的页面，把源文本重排到
PPTForge 确定性 ``track`` 骨架（统一微软雅黑字体、主题配色、网格间距与层次），
内容不丢字、不改写数字/引用/专有名词；不满足条件（非文本对象、超过骨架容量、
文本超出骨架区、降级/不支持对象）时显式返回原因，由计划层决定 needs_user，
绝不静默改写或丢弃内容。
"""

from __future__ import annotations

import math
from typing import Any

from pptforge.engine.text_metrics import measure_text_width_in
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


def _paragraph_texts(element: SourceElement) -> list[str]:
    return [para.text.strip() for para in element.paragraphs if para.text.strip()]


def _max_font_size(element: SourceElement) -> float:
    size = 0.0
    for para in element.paragraphs:
        for run in para.runs:
            if run.size_pt is not None and run.size_pt > size:
                size = run.size_pt
    return size


def _fits_box(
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
    actual_w = box_w * sx
    actual_h = box_h * sy
    usable_w = max(0.2, actual_w - 0.10)
    actual_base = max(min_pt, round(base_pt * font_scale))
    for size in range(int(actual_base), min_pt - 1, -1):
        measured = measure_text_width_in(text, size)
        heuristic = sum(1.0 if ord(ch) >= 128 else 0.55 for ch in text) * size / 72
        width = max(heuristic, measured or 0.0)
        lines = max(1, math.ceil(width / usable_w))
        if lines * size * 1.28 / 72 <= actual_h + 0.05:
            return True
    return False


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
    title_element = sorted(
        nonempty,
        key=lambda element: (
            -_max_font_size(element),
            element.top_in if element.top_in is not None else math.inf,
            element.left_in if element.left_in is not None else math.inf,
            element.id,
        ),
    )[0]
    title_paras = _paragraph_texts(title_element)
    title = " ".join(title_paras)
    body_elements = sorted(
        [element for element in nonempty if element.id != title_element.id],
        key=lambda element: (
            element.top_in if element.top_in is not None else math.inf,
            element.left_in if element.left_in is not None else math.inf,
            element.id,
        ),
    )
    if len(body_elements) < 4:
        return None, "正文条目不足（需 4–5 条：3–4 条轨迹 + 1 条结论带）"
    if len(body_elements) > 5:
        return None, "正文条目超过 track 容量上限（含结论带最多 5 条）"
    items: list[dict[str, Any]] = []
    for element in body_elements[:-1]:
        paras = _paragraph_texts(element)
        if not paras:
            continue
        desc = " ".join(paras[1:]) if len(paras) > 1 else None
        items.append({"name": paras[0], "desc": desc})
    if not items:
        return None, "正文无有效文本"
    last_paras = _paragraph_texts(body_elements[-1])
    if not last_paras:
        return None, "结论条目无有效文本"
    claim_main = last_paras[0]
    claim_sub = " ".join(last_paras[1:]) if len(last_paras) > 1 else None
    claim = f"{claim_main}\n{claim_sub}" if claim_sub else claim_main
    theme = Theme()
    scale = theme.scale
    min_pt = theme.layout.min_font_pt

    def fits(text: str, base_pt: float, box_w: float, box_h: float) -> bool:
        return _fits_box(
            text,
            base_pt,
            box_w,
            box_h,
            min_pt=min_pt,
            sx=sx,
            sy=sy,
            font_scale=font_scale,
        )

    if not fits(title, scale.page_title - 2, 11.4, 0.95):
        return None, "标题超出骨架标题区容量"
    claim_base = scale.item_name + 4 if len(claim_main) <= 26 else scale.item_name
    claim_h = 0.62 if claim_sub else 0.70
    if not fits(claim_main, claim_base, 11.6, claim_h):
        return None, "结论句超出结论带容量"
    if claim_sub and not fits(claim_sub, scale.section_label + 1, 11.6, 0.48):
        return None, "结论支撑句超出结论带容量"
    if len(items) == 1:
        for item in items:
            if not fits(item["name"], scale.item_name + 6, 7.6, 0.60):
                return None, "条目名称超出骨架容量"
            if item["desc"] and not fits(item["desc"], scale.body, 7.6, 0.62):
                return None, "条目描述超出骨架容量"
    else:
        step = (11.0 - 2.1) / (len(items) - 1)
        card_w = min(3.8, max(2.4, step - 0.35))
        for item in items:
            if not fits(item["name"], scale.item_name, card_w, 0.56):
                return None, "条目名称超出骨架容量"
            if item["desc"] and not fits(item["desc"], scale.body - 2, card_w, 0.86):
                return None, "条目描述超出骨架容量"
    return {
        "skeleton": OPTIMIZE_SKELETON,
        "title": title,
        "items": items,
        "claim": claim,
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
    """Build a gate-safe Theme using resolved template/source palette colors."""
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
    return Theme(
        font_family=FONT_FAMILY,
        palette=palette,
        slide_width_in=slide_width_in,
        slide_height_in=slide_height_in,
    )
