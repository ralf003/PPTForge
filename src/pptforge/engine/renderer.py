"""确定性渲染引擎：把 Deck 渲染为本地可编辑 PPTX。

agent 不写坐标；本模块按页型与内容量计算位置，保证投影级字号、
微软雅黑字体、不溢出，并在保存前修复 OOXML 轴 ID。

骨架坐标以 theme 的基准画布（13.333×7.5）声明，渲染时按实际画布尺寸映射，
因此同一份内容在 16:9 / 4:3 等尺寸下均不越界。
"""

from __future__ import annotations

import math
from pathlib import Path
from typing import Any

from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.presentation import Presentation as PptxPresentation
from pptx.util import Inches, Pt

from pptforge.engine.fonts import apply_paragraph_font
from pptforge.engine.ooxml_fix import fix_chart_axis_ids
from pptforge.engine.shapes import rgb as _rgb
from pptforge.engine.shapes import strip_theme_style
from pptforge.engine.theme_xml import apply_theme_xml
from pptforge.models import Deck, Item, Page
from pptforge.theme import SLIDE_HEIGHT_IN, SLIDE_WIDTH_IN, Theme

# 与静态门（gates/checks.py）相同的文本容量估算口径：缩放画布下若骨架选的
# 字号在真实渲染框中超容量，_add_text 在不低于投影下限的前提下收缩字号；
# 默认 16:9 已通过静态门的文本框不会触发收缩（保持既有输出）。
_TEXT_FIT_INSET_IN = 0.10
_TEXT_FIT_LINE_FACTOR = 1.28
_TEXT_FIT_TOL_IN = 0.10


def _safe_bg_hex(value: str, fallback: str) -> str:
    """Validate a 6-digit hex color; fall back to a safe dark theme color."""
    for candidate in (value, fallback, "0B1F3A"):
        if not isinstance(candidate, str):
            continue
        raw = candidate.strip()
        if len(raw) == 6 and all(ch in "0123456789abcdefABCDEF" for ch in raw):
            return raw.upper()
    return "0B1F3A"


class Renderer:
    def __init__(
        self, theme: Theme | None = None, *, use_slide_background: bool = False
    ) -> None:
        self.theme = theme or Theme()
        # 模板基底模式：用 slide 级背景填充代替全幅底矩形，保留母版/版式装饰
        self.use_slide_background = use_slide_background
        t = self.theme
        self.prs = Presentation()
        self.prs.slide_width = Inches(t.slide_width_in)
        self.prs.slide_height = Inches(t.slide_height_in)
        self._blank_layout = self.prs.slide_layouts[6]
        # 基准画布 -> 实际画布映射；字体按较短边缩放并保底 min_font_pt
        self._sx = t.slide_width_in / SLIDE_WIDTH_IN
        self._sy = t.slide_height_in / SLIDE_HEIGHT_IN
        self._font_scale = min(self._sx, self._sy)

    def _box(self, x: float, y: float, w: float, h: float) -> tuple[float, float, float, float]:
        return x * self._sx, y * self._sy, w * self._sx, h * self._sy

    def _font_pt(self, size: int) -> int:
        floor = self.theme.layout.min_font_pt
        return max(floor, round(size * self._font_scale))

    def _add_slide(self, bg_color: str):
        slide = self.prs.slides.add_slide(self._blank_layout)
        if self.use_slide_background:
            slide.background.fill.solid()
            slide.background.fill.fore_color.rgb = _rgb(bg_color)
        else:
            rect = slide.shapes.add_shape(
                MSO_SHAPE.RECTANGLE,
                Inches(0),
                Inches(0),
                self.prs.slide_width,
                self.prs.slide_height,
            )
            rect.fill.solid()
            rect.fill.fore_color.rgb = _rgb(bg_color)
            rect.line.fill.background()
            strip_theme_style(rect)
        # 供骨架层按同一画布映射绘制形状/图片
        slide._pptforge_scale = (self._sx, self._sy)
        return slide

    def _add_background_slide(self, bg_color: str):
        """Create a layout-inheriting slide with slide-level p:bg solid fill.

        No full-bleed shape is added, so shape z-order/legacy extraction order
        stays intact; invalid colors fall back to a safe dark theme color.
        """
        slide = self.prs.slides.add_slide(self._blank_layout)
        slide._pptforge_scale = (self._sx, self._sy)
        safe = _safe_bg_hex(bg_color, self.theme.palette.dark)
        slide.background.fill.solid()
        slide.background.fill.fore_color.rgb = _rgb(safe)
        return slide

    def _add_rect(
        self,
        slide,
        x: float,
        y: float,
        w: float,
        h: float,
        color: str,
        shape=MSO_SHAPE.RECTANGLE,
    ):
        bx, by, bw, bh = self._box(x, y, w, h)
        s = slide.shapes.add_shape(
            shape, Inches(bx), Inches(by), Inches(bw), Inches(bh)
        )
        s.fill.solid()
        s.fill.fore_color.rgb = _rgb(color)
        s.line.fill.background()
        strip_theme_style(s)
        return s

    def _text_fit_sizes(
        self,
        lines: list[tuple[str, int, str, bool]],
        box_w: float,
        box_h: float,
    ) -> list[int]:
        sizes = [self._font_pt(size) for _text, size, _color, _bold in lines]
        # 基准 16:9 画布保持既有字号决策（骨架适配 + 静态门已覆盖），
        # 缩放/非基准画布才按真实框容量兜底收缩，避免破坏默认行为。
        if (
            self.theme.slide_width_in == SLIDE_WIDTH_IN
            and self.theme.slide_height_in == SLIDE_HEIGHT_IN
        ):
            return sizes
        floor = self.theme.layout.min_font_pt
        usable_w = max(0.2, box_w - _TEXT_FIT_INSET_IN)

        def needed_checks(candidate_sizes: list[int]) -> float:
            total = 0.0
            for (text, _size, _color, _bold), size in zip(
                lines, candidate_sizes, strict=True
            ):
                em_width = sum(
                    0.55 if ord(ch) < 128 else 1.0 for ch in text
                ) * size / 72.0
                line_count = max(1, math.ceil(em_width / usable_w))
                total += line_count * size * _TEXT_FIT_LINE_FACTOR / 72.0
            return total

        if needed_checks(sizes) <= box_h + _TEXT_FIT_TOL_IN:
            return sizes
        while needed_checks(sizes) > box_h + _TEXT_FIT_TOL_IN:
            changed = False
            for idx, size in enumerate(sizes):
                if size > floor:
                    sizes[idx] = size - 1
                    changed = True
            if not changed:
                break
        return sizes

    def _add_text(
        self,
        slide,
        x: float,
        y: float,
        w: float,
        h: float,
        lines: list[tuple[str, int, str, bool]],
        anchor: MSO_ANCHOR = MSO_ANCHOR.TOP,
        align: PP_ALIGN = PP_ALIGN.LEFT,
    ):
        bx, by, bw, bh = self._box(x, y, w, h)
        fitted_sizes = self._text_fit_sizes(lines, bw, bh)
        box = slide.shapes.add_textbox(Inches(bx), Inches(by), Inches(bw), Inches(bh))
        tf = box.text_frame
        tf.word_wrap = True
        tf.vertical_anchor = anchor
        for i, (text, _size, color, bold) in enumerate(lines):
            para = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
            para.alignment = align
            run = para.add_run()
            run.text = text
            run.font.size = Pt(fitted_sizes[i])
            run.font.bold = bold
            run.font.color.rgb = _rgb(color)
            apply_paragraph_font(para, self.theme.font_family)
        return box

    # ---- 页型 ----
    def _cover(self, page: Page) -> None:
        p = self.theme.palette
        s = self.theme.scale
        slide = self._add_slide(p.dark)
        # 左侧强调竖条（与骨架统一按基准画布映射）
        self._add_rect(slide, 0.9, 2.55, 0.14, 2.0, p.cyan)

        lines = [(page.title, s.cover_title, p.white, True)]
        if page.subtitle:
            lines.append((page.subtitle, s.cover_sub, p.cyan, False))
        self._add_text(slide, 1.25, 2.4, 11.0, 2.4, lines)
        if page.note:
            slide.notes_slide.notes_text_frame.text = page.note

    def _section(self, page: Page) -> None:
        p = self.theme.palette
        s = self.theme.scale
        slide = self._add_slide(p.panel)
        lines = [(page.title, s.page_title + 6, p.white, True)]
        if page.subtitle:
            lines.append((page.subtitle, s.cover_sub, p.cyan, False))
        self._add_text(
            slide, 1.0, 2.7, 11.3, 2.0, lines, anchor=MSO_ANCHOR.MIDDLE
        )
        if page.note:
            slide.notes_slide.notes_text_frame.text = page.note

    def _content(self, page: Page) -> None:
        p = self.theme.palette
        s = self.theme.scale
        slide = self._add_slide(p.bg)
        # 标题 + 强调竖条
        self._add_rect(slide, 0.7, 0.55, 0.12, 0.7, p.blue)
        self._add_text(
            slide, 0.95, 0.5, 11.6, 0.9,
            [(page.title, s.page_title, p.dark, True)],
        )
        self._layout_items(slide, page.items)
        if page.note:
            slide.notes_slide.notes_text_frame.text = page.note

    def _layout_items(self, slide, items: list[Item]) -> None:
        p = self.theme.palette
        s = self.theme.scale
        top = 1.7
        available = 5.4
        # 条目在可用垂直空间内均匀撑满
        row_h = available / max(1, len(items))
        for i, item in enumerate(items):
            y = top + i * row_h
            lines = [(item.name, s.item_name, p.blue, True)]
            if item.desc:
                lines.append((item.desc, s.body, p.mute, False))
            self._add_text(
                slide, 0.95, y, 11.5, row_h, lines, anchor=MSO_ANCHOR.MIDDLE
            )

    def _summary(self, page: Page) -> None:
        p = self.theme.palette
        s = self.theme.scale
        slide = self._add_slide(p.dark)

        # 标题区与内容页一致的强调竖条，保持全稿视觉语言统一
        self._add_rect(slide, 0.9, 0.62, 0.12, 0.72, p.cyan)
        self._add_text(
            slide, 1.15, 0.55, 11.0, 0.95,
            [(page.title, s.page_title, p.white, True)],
        )
        top_limit = 1.85
        if page.subtitle:
            self._add_text(
                slide, 1.15, 1.58, 11.0, 0.42,
                [(page.subtitle, s.section_label + 2, p.cyan, False)],
            )
            top_limit = 2.16
        bottom_limit = 7.05
        items = page.items
        claim_h = 0.54 if page.claim else 0.0
        items_bottom = bottom_limit - (claim_h + 0.12 if page.claim else 0.0)

        # 结论条目按横向整行排布：左侧强调条 + 判断句 + 支撑句；
        # 条目少时垂直居中，避免旧版“文字堆在左中、右半屏空掉”。
        if items:
            gap = 0.28 if len(items) <= 3 else 0.18
            available = max(0.6, items_bottom - top_limit)
            row_h = min(1.65, (available - gap * (len(items) - 1)) / len(items))
            row_h = max(0.58, row_h)
            total_h = row_h * len(items) + gap * (len(items) - 1)
            y = top_limit + max(0.0, (available - total_h) / 2.0)
            for idx, item in enumerate(items):
                if idx > 0:
                    self._add_rect(slide, 0.95, y - gap / 2, 11.35, 0.012, p.panel)
                self._add_rect(
                    slide, 0.95, y + 0.06, 0.10,
                    max(0.44, min(0.72, row_h - 0.12)), p.cyan,
                )
                self._add_text(
                    slide, 1.28, y, 10.85, 0.52,
                    [(item.name, s.item_name + 2, p.white, True)],
                )
                if item.desc:
                    self._add_text(
                        slide, 1.28, y + 0.52, 10.85, max(0.34, row_h - 0.52),
                        [(item.desc, s.body, p.cyan, False)],
                    )
                y += row_h + gap
        if page.claim:
            self._add_text(
                slide, 1.28, bottom_limit - 0.42, 10.85, 0.42,
                [(page.claim, s.caption + 2, p.white, True)],
            )
        if page.note:
            slide.notes_slide.notes_text_frame.text = page.note

    # ---- 主流程 ----
    def _dispatch(self, page: Page) -> None:
        """有骨架则交给骨架库（坐标由骨架算），否则退回基础四页型。"""
        if page.skeleton:
            from pptforge.engine.skeletons import render_skeleton

            render_skeleton(self, page)
            return
        {
            "cover": self._cover,
            "section": self._section,
            "content": self._content,
            "summary": self._summary,
        }[page.role](page)

    def append_page(self, prs: PptxPresentation, layout: Any, page: Page) -> Any:
        """Render one Page into an existing Presentation using an explicit layout."""
        old_prs = self.prs
        old_layout = self._blank_layout
        self.prs = prs
        self._blank_layout = layout
        try:
            self._dispatch(page)
        finally:
            self.prs = old_prs
            self._blank_layout = old_layout
        return prs.slides[-1]

    def render(self, deck: Deck) -> None:
        problems = deck.validate()
        if problems:
            raise ValueError("Deck 校验失败：" + "；".join(problems))
        for page in deck.pages:
            self._dispatch(page)
        apply_theme_xml(self.prs, self.theme)
        fix_chart_axis_ids(self.prs)

    def save(self, deck: Deck, path: str | Path) -> Path:
        self.render(deck)
        out = Path(path)
        self.prs.save(str(out))
        return out


def render_deck(deck: Deck, path: str | Path, theme: Theme | None = None) -> Path:
    return Renderer(theme).save(deck, path)
