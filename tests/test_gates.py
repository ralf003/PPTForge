"""质量门回归测试：既验证正例通过，也验证反例被抓。"""

from __future__ import annotations

import pytest
from pptx.dml.color import RGBColor
from pptx.oxml.ns import qn
from pptx.util import Inches, Pt

from pptforge.engine.fonts import set_run_font
from pptforge.engine.renderer import Renderer
from pptforge.gates.checks import run_gates
from pptforge.theme import (
    FONT_FAMILY_ALIASES,
    is_font_family_allowed,
    normalize_font_name,
)


def _slide(renderer: Renderer, bg: str = "F4F6FA"):
    return renderer._add_slide(bg)


def test_clean_page_passes() -> None:
    r = Renderer()
    s = _slide(r)
    r._add_text(s, 1.0, 0.6, 11.0, 0.9, [("正常标题", 32, "0B1F3A", True)])
    r._add_text(s, 1.0, 2.0, 11.0, 0.6, [("正常正文一行", 18, "4B5563", False)])
    assert run_gates(r.prs).ok


def test_text_overflow_detected() -> None:
    """框太矮装不下长标题，会压到相邻元素。"""
    r = Renderer()
    s = _slide(r)
    long_title = "规模化的瓶颈是长程轨迹与治理，不是模型能力这句话很长很长"
    r._add_text(s, 1.0, 0.5, 11.4, 0.55, [(long_title, 32, "0B1F3A", True)])
    issues = run_gates(r.prs).issues
    assert any("文本溢出" in i for i in issues)


def test_text_overlap_detected() -> None:
    r = Renderer()
    s = _slide(r)
    r._add_text(s, 1.0, 2.0, 5.0, 1.0, [("上块", 22, "0B1F3A", True)])
    r._add_text(s, 1.5, 2.2, 5.0, 1.0, [("下块", 22, "0B1F3A", True)])
    issues = run_gates(r.prs).issues
    assert any("文本框重叠" in i for i in issues)


def test_low_contrast_on_light_bg_detected() -> None:
    """浅底上的青色小字对比度不足，必须报。"""
    r = Renderer()
    s = _slide(r)
    r._add_text(s, 1.0, 5.0, 6.0, 0.4, [("浅底看不清", 14, "22D3EE", False)])
    issues = run_gates(r.prs).issues
    assert any("对比度" in i for i in issues)


def test_white_text_on_dark_block_not_flagged() -> None:
    """深色色块上的白字不应误报：背景按文字实际压住的色块取。"""
    r = Renderer()
    s = _slide(r)
    block = s.shapes.add_shape(1, Inches(0), Inches(5.9), Inches(13.333), Inches(1.6))
    block.fill.solid()
    block.fill.fore_color.rgb = RGBColor.from_string("0B1F3A")
    block.line.fill.background()
    block.shadow.inherit = False
    r._add_text(s, 0.95, 6.05, 11.6, 0.6, [("深色条上的白字", 26, "FFFFFF", True)])
    assert run_gates(r.prs).ok


def test_yahei_alias_normalization() -> None:
    alias_set = {"microsoft yahei", "microsoft yahei ui", "微软雅黑", "微软雅黑 ui"}
    assert {normalize_font_name(alias) for alias in FONT_FAMILY_ALIASES} == alias_set
    assert all(is_font_family_allowed(alias) for alias in FONT_FAMILY_ALIASES)
    assert is_font_family_allowed("microsoft yahei")
    assert is_font_family_allowed("MICROSOFT YAHEI UI")
    assert is_font_family_allowed("  Microsoft \t  YaHei  ")
    assert not is_font_family_allowed("Arial")
    assert not is_font_family_allowed("Consolas")


@pytest.mark.parametrize(
    "font_name",
    [
        "Microsoft YaHei",
        "Microsoft YaHei UI",
        "微软雅黑",
        "微软雅黑 UI",
        "microsoft yahei",
        "  Microsoft   YaHei  ",
    ],
)
def test_yahei_font_aliases_pass_gate(font_name: str) -> None:
    r = Renderer()
    s = _slide(r)
    box = r._add_text(s, 1.0, 2.0, 11.0, 0.6, [("中文正文", 18, "4B5563", False)])
    set_run_font(box.text_frame.paragraphs[0].runs[0], font_name)
    report = run_gates(r.prs)
    assert report.ok, report.issues


@pytest.mark.parametrize("font_name", ["Arial", "Consolas", "Calibri"])
def test_non_yahei_fonts_still_flagged(font_name: str) -> None:
    r = Renderer()
    s = _slide(r)
    box = r._add_text(s, 1.0, 2.0, 11.0, 0.6, [("正文", 18, "4B5563", False)])
    set_run_font(box.text_frame.paragraphs[0].runs[0], font_name)
    issues = run_gates(r.prs).issues
    assert any("字体非Microsoft YaHei" in issue and font_name in issue for issue in issues)


def test_non_yahei_east_asian_font_still_flagged() -> None:
    r = Renderer()
    s = _slide(r)
    box = r._add_text(s, 1.0, 2.0, 11.0, 0.6, [("中文正文", 18, "4B5563", False)])
    run = box.text_frame.paragraphs[0].runs[0]
    rPr = run._r.get_or_add_rPr()
    ea = rPr.find(qn("a:ea"))
    assert ea is not None
    ea.set("typeface", "Arial")
    issues = run_gates(r.prs).issues
    assert any("字体非Microsoft YaHei" in issue and "Arial" in issue for issue in issues)


def test_low_font_size_threshold_unchanged() -> None:
    r = Renderer()
    s = _slide(r)
    box = r._add_text(s, 1.0, 2.0, 11.0, 0.6, [("字号下限", 18, "4B5563", False)])
    run = box.text_frame.paragraphs[0].runs[0]
    run.font.size = Pt(12)
    issues = run_gates(r.prs).issues
    assert any("低于下限 13" in issue for issue in issues)
    run.font.size = Pt(13)
    assert not any("低于下限" in issue for issue in run_gates(r.prs).issues)
