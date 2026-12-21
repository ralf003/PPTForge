"""布局修复回归：p:style、跨画布、split claim、stat 缺值、主题写入与骨架压力。"""

from __future__ import annotations

import re
import zipfile
from pathlib import Path

import pytest
from PIL import Image
from pptx import Presentation

from pptforge.engine.renderer import Renderer, render_deck
from pptforge.gates.checks import run_gates
from pptforge.models import Deck, Item, Page
from pptforge.theme import FONT_FAMILY, Theme


def test_generated_slides_have_no_theme_style(tmp_path: Path) -> None:
    sample = Path(__file__).resolve().parents[1] / "examples" / "sample_spec.yaml"
    out = Renderer().save(Deck.load(sample), tmp_path / "sample.pptx")
    with zipfile.ZipFile(out) as zf:
        for name in zf.namelist():
            if re.match(r"ppt/slides/slide\d+\.xml$", name):
                assert "<p:style" not in zf.read(name).decode("utf-8"), name


def test_4_3_canvas_passes_static_gates(tmp_path: Path) -> None:
    sample = Path(__file__).resolve().parents[1] / "examples" / "sample_spec.yaml"
    theme = Theme(slide_width_in=10.0, slide_height_in=7.5)
    out = Renderer(theme).save(Deck.load(sample), tmp_path / "fourthree.pptx")
    report = run_gates(Presentation(str(out)))
    assert report.ok, report.issues


def test_split_renders_claim(tmp_path: Path) -> None:
    photo = tmp_path / "p.png"
    Image.new("RGB", (200, 100), (10, 20, 30)).save(photo)
    page = Page(
        role="content",
        skeleton="split",
        title="左文右图",
        claim="这是结论带主张",
        items=[Item(name="一", desc="说明")],
        note="备注",
        image=str(photo),
    )
    out = render_deck(Deck(title="t", pages=[page]), tmp_path / "split.pptx")
    texts = [
        shape.text_frame.text
        for shape in Presentation(str(out)).slides[0].shapes
        if shape.has_text_frame
    ]
    assert any("这是结论带主张" in text for text in texts)


def test_stat_missing_value_has_no_dash_placeholder(tmp_path: Path) -> None:
    page = Page(
        role="content",
        skeleton="stat",
        title="指标",
        items=[Item(name="指标甲"), Item(name="指标乙", value="12%")],
        note="备注",
    )
    out = render_deck(Deck(title="t", pages=[page]), tmp_path / "stat.pptx")
    texts = [
        shape.text_frame.text
        for shape in Presentation(str(out)).slides[0].shapes
        if shape.has_text_frame
    ]
    assert not any(text.strip() == "—" for text in texts)
    assert "指标甲" in texts


def test_theme_xml_carries_font_and_palette(tmp_path: Path) -> None:
    out = render_deck(
        Deck(title="t", pages=[Page(role="cover", title="封面", note="备注")]),
        tmp_path / "theme.pptx",
    )
    with zipfile.ZipFile(out) as zf:
        theme_name = [n for n in zf.namelist() if n.startswith("ppt/theme/theme")][0]
        xml = zf.read(theme_name).decode("utf-8")
    assert FONT_FAMILY in xml
    assert "PPTForge" in xml
    assert "1F6FEB" in xml.upper()


def _stress_page(skeleton: str, image_path: str) -> Page:
    long_name = "很长的节点名称测试换行"
    long_desc = "这是一段用于测试自动换行与字号收缩的长描述文本"
    title = "这是一个特别长的标题用于测试自动缩小字号与换行边界情况"
    if skeleton == "hero":
        return Page(
            role="content",
            skeleton="hero",
            title=title,
            subtitle="一句较长的口径说明用于测试版面容量",
            claim="结论句同样可能比较长需要自适应字号",
            image=image_path,
            note="压力测试",
        )
    if skeleton == "split":
        return Page(
            role="content",
            skeleton="split",
            title=title,
            subtitle="口径句",
            claim="结论判断句",
            items=[
                Item(name=f"{long_name}{i}", desc=long_desc, value="123.4%")
                for i in range(4)
            ],
            image=image_path,
            note="压力测试",
        )
    cap = {"track": 4, "stat": 4, "topology": 5}[skeleton]
    return Page(
        role="content",
        skeleton=skeleton,
        title=title,
        subtitle="口径句",
        claim="结论判断句",
        items=[
            Item(name=f"{long_name}{i}", desc=long_desc, value="123.4%")
            for i in range(cap)
        ],
        note="压力测试",
    )


@pytest.mark.parametrize(
    "theme_name,theme",
    [("16x9", Theme()), ("4x3", Theme(slide_width_in=10.0, slide_height_in=7.5))],
)
@pytest.mark.parametrize("skeleton", ["track", "stat", "topology", "hero", "split"])
def test_all_skeletons_stress_cross_canvas(
    skeleton: str, theme_name: str, theme: Theme, tmp_path
) -> None:
    photo = tmp_path / "photo.png"
    Image.new("RGB", (640, 360), (20, 40, 80)).save(photo)
    page = _stress_page(skeleton, str(photo))
    out = render_deck(
        Deck(title="压力", pages=[page]), tmp_path / f"{skeleton}_{theme_name}.pptx", theme
    )
    report = run_gates(Presentation(str(out)))
    assert report.ok, f"{skeleton}/{theme_name} 未通过：{report.issues}"


def test_summary_layout_with_subtitle_claim_and_items(tmp_path) -> None:
    from tempfile import TemporaryDirectory

    page = Page(
        role="summary",
        title="结论",
        subtitle="三条收束",
        claim="最终判断句",
        items=[
            Item(name="方向成立", desc="能力边界清晰"),
            Item(name="路径可落地", desc="声明式加质量门"),
        ],
        note="备注",
    )
    with TemporaryDirectory() as tmp:
        out = render_deck(Deck(title="t", pages=[page]), f"{tmp}/summary.pptx")
        report = run_gates(Presentation(str(out)))
        assert report.ok, report.issues
        texts = [
            shape.text_frame.text
            for shape in Presentation(str(out)).slides[0].shapes
            if shape.has_text_frame
        ]
        assert any("最终判断句" in t for t in texts)
        assert any("三条收束" in t for t in texts)


def test_summary_layout_many_items_and_claim_do_not_overlap(tmp_path) -> None:
    page = Page(
        role="summary",
        title="结论",
        claim="最终判断句",
        items=[Item(name=f"要点{i}", desc=f"支撑说明{i}") for i in range(1, 5)],
        note="备注",
    )
    out = render_deck(Deck(title="t", pages=[page]), tmp_path / "summary4.pptx")
    report = run_gates(Presentation(str(out)))
    assert report.ok, report.issues


def test_summary_layout_without_items_still_renders_claim(tmp_path) -> None:
    page = Page(role="summary", title="结论", claim="只有结论句", note="备注")
    out = render_deck(Deck(title="t", pages=[page]), tmp_path / "summary0.pptx")
    report = run_gates(Presentation(str(out)))
    assert report.ok, report.issues
    texts = [
        shape.text_frame.text
        for shape in Presentation(str(out)).slides[0].shapes
        if shape.has_text_frame
    ]
    assert any("只有结论句" in t for t in texts)
