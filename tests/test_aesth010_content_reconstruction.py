"""AESTH-010：PPTX 内容层语义重构/去噪/容量与可选 LLM 路径回归（无 skip）。"""

from __future__ import annotations

import json
from pathlib import Path
from typing import Any

import pytest
from pptx import Presentation
from pptx.util import Inches, Pt

from pptforge.design.content_outline import outline_from_pptx
from pptforge.design.html_template import DeckOutline, SlideElement, render_html_deck

STYLES: tuple[str, ...] = ("editorial", "swiss", "technical")


def _add_text_lines(
    slide: Any,
    lines: list[str],
    *,
    left: float,
    top: float,
    width: float,
    height: float,
    size: int,
) -> Any:
    box = slide.shapes.add_textbox(Inches(left), Inches(top), Inches(width), Inches(height))
    frame = box.text_frame
    frame.word_wrap = True
    for index, line in enumerate(lines):
        paragraph = frame.paragraphs[0] if index == 0 else frame.add_paragraph()
        run = paragraph.add_run()
        run.text = line
        run.font.size = Pt(size)
        run.font.name = "Microsoft YaHei"
    return box

def _add_mixed_size_lines(
    slide: Any,
    lines: list[tuple[str, int]],
    *,
    left: float,
    top: float,
    width: float,
    height: float,
) -> Any:
    box = slide.shapes.add_textbox(Inches(left), Inches(top), Inches(width), Inches(height))
    frame = box.text_frame
    frame.word_wrap = True
    for index, (line, size) in enumerate(lines):
        paragraph = frame.paragraphs[0] if index == 0 else frame.add_paragraph()
        run = paragraph.add_run()
        run.text = line
        run.font.size = Pt(size)
        run.font.name = "Microsoft YaHei"
    return box

def _add_chrome(slide: Any, page_number: int) -> None:
    _add_text_lines(
        slide,
        ["星辰科技 · 内部资料"],
        left=0.62,
        top=0.12,
        width=5.0,
        height=0.25,
        size=9,
    )
    _add_text_lines(
        slide,
        ["云原生网关年度复盘 · 架构评审"],
        left=0.62,
        top=7.10,
        width=8.0,
        height=0.26,
        size=9,
    )
    _add_text_lines(
        slide,
        [str(page_number)],
        left=11.80,
        top=7.10,
        width=1.0,
        height=0.26,
        size=9,
    )

def _build_scattered_pptx(tmp_path: Path) -> Path:
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    prs.core_properties.title = "云原生网关年度复盘"
    prs.core_properties.author = "李四"
    blank = prs.slide_layouts[6]

    cover = prs.slides.add_slide(blank)
    _add_text_lines(
        cover, ["云原生网关年度复盘"], left=0.8, top=1.4, width=9.0, height=1.0, size=36
    )
    _add_text_lines(cover, ["2026 年度架构评审"], left=0.8, top=2.6, width=9.0, height=0.6, size=20)
    _add_text_lines(
        cover,
        ["汇报人：李四", "日期：2026-12"],
        left=0.8,
        top=4.8,
        width=6.0,
        height=1.0,
        size=14,
    )

    fragmented = prs.slides.add_slide(blank)
    _add_chrome(fragmented, 2)
    _add_text_lines(
        fragmented, ["一图看懂"], left=0.62, top=0.30, width=4.0, height=0.26, size=10
    )
    _add_text_lines(
        fragmented,
        ["核心架构：三层两个契约"],
        left=0.62,
        top=0.56,
        width=11.0,
        height=0.62,
        size=28,
    )
    _add_text_lines(fragmented, ["03"], left=0.25, top=3.50, width=0.8, height=0.5, size=14)
    _add_text_lines(fragmented, ["→"], left=0.25, top=4.20, width=0.6, height=0.4, size=14)
    _add_mixed_size_lines(
        fragmented,
        [("入口层", 14), ("渠道 / UI / 账号", 10)],
        left=0.62,
        top=1.50,
        width=3.90,
        height=1.20,
    )
    _add_mixed_size_lines(
        fragmented,
        [("执行层", 14), ("AgentCore · Rust 内核", 10)],
        left=4.70,
        top=1.50,
        width=3.90,
        height=1.20,
    )
    _add_mixed_size_lines(
        fragmented,
        [
            ("外置状态（可换）", 12),
            ("· Session 事件日志", 9),
            ("· Memory", 9),
            ("· 观测 / trace", 9),
        ],
        left=8.78,
        top=1.50,
        width=3.90,
        height=1.50,
    )
    _add_text_lines(
        fragmented,
        ["层与层之间只有两个契约："],
        left=0.62,
        top=2.95,
        width=5.90,
        height=0.40,
        size=12,
    )
    _add_text_lines(
        fragmented,
        ["HTTP/SSE（对外）和工具 ABI（对内）。"],
        left=6.60,
        top=2.95,
        width=5.90,
        height=0.40,
        size=12,
    )
    _add_text_lines(
        fragmented,
        ["换任意一层，另外两层不动。"],
        left=0.62,
        top=6.35,
        width=12.09,
        height=0.50,
        size=11,
    )

    overflow = prs.slides.add_slide(blank)
    _add_chrome(overflow, 3)
    _add_text_lines(
        overflow, ["超量要点页"], left=0.62, top=0.56, width=11.0, height=0.62, size=28
    )
    _add_text_lines(
        overflow,
        [
            "指标 A 提升 15%",
            "指标 B 覆盖 12 个区域",
            "指标 C 时延降至 78ms",
            "指标 D 可用性 99.95%",
            "指标 E 成本下降 20%",
            "指标 F 接入 4 个集群",
            "指标 G 引用来源 [1]",
            "指标 H 覆盖 14 个区域",
        ],
        left=0.62,
        top=1.50,
        width=8.50,
        height=4.80,
        size=16,
    )

    timeline = prs.slides.add_slide(blank)
    _add_chrome(timeline, 4)
    _add_text_lines(
        timeline, ["实施路线"], left=0.62, top=0.56, width=11.0, height=0.62, size=28
    )
    dates = [
        ("2027 Q1", "建底座", "内核 ABI 定稿", "Gateway 接入"),
        ("2027 Q2", "通接口", "统一适配层", "首个试点"),
        ("2027 Q3", "扩生态", "兼容第三方", "插件市场"),
        ("2027 Q4", "标杆复用", "端边云产品", "标准与精简"),
    ]
    for index, (date, phase, detail_a, detail_b) in enumerate(dates):
        left = 0.62 + index * 3.05
        _add_mixed_size_lines(
            timeline,
            [(date, 13), (phase, 15)],
            left=left,
            top=1.55,
            width=2.60,
            height=0.70,
        )
        _add_text_lines(
            timeline,
            [detail_a, detail_b],
            left=left,
            top=2.45,
            width=2.55,
            height=0.80,
            size=10,
        )
    _add_text_lines(
        timeline,
        ["Q1 判定标准：内核 RSS < 10MB，启动毫秒级。"],
        left=0.62,
        top=5.30,
        width=12.09,
        height=0.60,
        size=11,
    )

    summary = prs.slides.add_slide(blank)
    _add_chrome(summary, 5)
    _add_text_lines(
        summary, ["下一步行动"], left=0.62, top=0.56, width=11.0, height=0.62, size=28
    )
    _add_text_lines(
        summary,
        ["扩展至 20 个业务域", "引用来源：[1] 年度审计报告"],
        left=0.62,
        top=1.80,
        width=8.50,
        height=1.60,
        size=18,
    )
    summary.notes_slide.notes_text_frame.text = "原始备注：保留"

    output = tmp_path / "scattered.pptx"
    prs.save(str(output))
    return output

def _collect_strings(value: Any) -> list[str]:
    result: list[str] = []
    if isinstance(value, str):
        result.append(value)
    elif isinstance(value, dict):
        for item in value.values():
            result.extend(_collect_strings(item))
    elif isinstance(value, (list, tuple)):
        for item in value:
            result.extend(_collect_strings(item))
    return result

def _element_blocks(element: SlideElement) -> int:
    if element.kind in ("cards", "kv", "stat", "timeline"):
        return len(element.pairs)
    if element.kind == "bullets":
        return len(element.items)
    if element.kind == "callout":
        return 0
    return 1

def _visible_strings(outline: DeckOutline) -> list[str]:
    values: list[str] = []
    for slide in outline.slides:
        values.extend([slide.title, slide.subtitle, slide.kicker, slide.action_title])
        for element in slide.elements:
            values.extend(_collect_strings(element.to_dict()))
    return values

def _assert_three_style_html(outline: DeckOutline, *, must_contain: list[str]) -> None:
    for style_id in STYLES:
        deck = render_html_deck(outline, style_id=style_id)
        html = deck.html
        assert deck.width_px == 1920
        assert deck.height_px == 1080
        assert deck.slide_count == len(outline.slides)
        assert html.count("data-notes=") == len(outline.slides)
        assert "<script" not in html.lower()
        assert "http://" not in html and "https://" not in html
        for needle in must_contain:
            assert needle in html, f"{style_id} missing {needle!r}"

def test_scattered_pptx_is_denoised_aggregated_and_capped(tmp_path: Path) -> None:
    src = _build_scattered_pptx(tmp_path)
    result = outline_from_pptx(src)
    outline = result.outline
    assert DeckOutline.from_dict(outline.to_dict()).to_dict() == outline.to_dict()

    stats = result.semantic_stats
    assert stats["max_page_blocks"] == 6
    assert stats["noise_skipped"]["page_number"] == 4
    assert stats["noise_skipped"]["repeated_header_footer"] >= 8
    assert stats["noise_skipped"]["isolated_number"] >= 1
    assert stats["noise_skipped"]["decorative_symbol"] >= 1
    assert stats["overflow_units"] >= 2
    assert stats["llm"]["enabled"] is False
    assert stats["llm"]["applied"] == 0

    assert outline.author == "李四"
    assert outline.title == "云原生网关年度复盘"
    assert outline.slides[0].role == "cover"
    assert outline.slides[-1].role == "summary"
    assert outline.slides[-1].title == "下一步行动"
    roles = [slide.role for slide in outline.slides]
    assert "timeline" in roles
    assert any(role in ("cards", "key-points", "content") for role in roles[1:-1])

    visible = "\n".join(_visible_strings(outline))
    assert "星辰科技 · 内部资料" not in visible
    assert "云原生网关年度复盘 · 架构评审" not in visible
    assert "\n03\n" not in f"\n{visible}\n"
    assert "→" not in visible
    assert "· Session" not in visible
    assert "Session 事件日志" in visible
    assert "Memory" in visible
    assert "层与层之间只有两个契约：HTTP/SSE（对外）和工具 ABI（对内）。" in visible
    assert "核心架构：三层两个契约" in visible

    for slide in outline.slides[1:-1]:
        blocks = sum(_element_blocks(element) for element in slide.elements)
        assert 1 <= blocks <= 6

    all_text = "\n".join(_collect_strings(outline.to_dict()))
    for expected in (
        "15%",
        "12 个区域",
        "99.95%",
        "HTTP/SSE",
        "工具 ABI",
        "78ms",
        "[1]",
        "14 个区域",
        "20 个业务域",
        "引用来源：[1] 年度审计报告",
        "内核 ABI 定稿",
        "端边云产品",
    ):
        assert expected in all_text
    timeline_slide = next(slide for slide in outline.slides if slide.role == "timeline")
    timeline_element = next(
        element for element in timeline_slide.elements if element.kind == "timeline"
    )
    assert [pair.label for pair in timeline_element.pairs] == [
        "2027 Q1",
        "2027 Q2",
        "2027 Q3",
        "2027 Q4",
    ]
    assert "内核 ABI 定稿" in timeline_element.pairs[0].value
    assert "端边云产品" in timeline_element.pairs[3].value

    overflow_slide = next(slide for slide in outline.slides if slide.title == "超量要点页")
    primary = next(element for element in overflow_slide.elements if element.kind == "bullets")
    assert len(primary.items) <= 6
    assert len(primary.items) == 4
    assert "指标 G 引用来源 [1]" in overflow_slide.notes
    assert "指标 H 覆盖 14 个区域" in overflow_slide.notes
    assert "原文：" in overflow_slide.notes
    summary_slide = outline.slides[-1]
    assert summary_slide.notes.startswith("原始备注：保留")
    assert "原文：" in summary_slide.notes
    assert "扩展至 20 个业务域" in summary_slide.notes

    # 报告/统计/警告严格脱敏：不含源正文/绝对路径
    report_blob = json.dumps(
        {
            "provenance": result.to_dict()["provenance"],
            "warnings": result.to_dict()["warnings"],
            "unsupported": result.to_dict()["unsupported"],
            "semantic_warnings": result.to_dict().get("semantic_warnings", []),
            "semantic_stats": result.to_dict().get("semantic_stats", {}),
        },
        ensure_ascii=False,
    )
    for sensitive in (
        "云原生网关年度复盘",
        "核心架构",
        "星辰科技",
        "HTTP/SSE",
        "指标 A",
        "Session 事件日志",
        str(tmp_path.resolve()),
    ):
        assert sensitive not in report_blob
    assert result.semantic_warnings
    assert any("noise_skipped" in warning for warning in result.semantic_warnings)
    assert any("overflow_to_notes" in warning for warning in result.semantic_warnings)
    assert all("云原生" not in warning for warning in result.semantic_warnings)

    again = outline_from_pptx(src)
    assert again.to_dict() == result.to_dict()
    assert again.to_json() == result.to_json()
    _assert_three_style_html(
        outline,
        must_contain=[
            "云原生网关年度复盘",
            "核心架构：三层两个契约",
            "HTTP/SSE",
            "99.95%",
            "原始备注：保留",
        ],
    )

def test_dedupe_is_shape_local_and_kpi_grid_survives(tmp_path: Path) -> None:
    from pptforge.design.content_semantics import NoiseProfile, SemanticUnit, clean_slide_units

    units = [
        SemanticUnit("s1", "autoshape", 0, 0, "指标", 14, 0.0, 0.0, 1.0, 1.0),
        SemanticUnit("s1", "autoshape", 1, 1, "指标", 14, 0.0, 0.0, 1.0, 1.0),
        SemanticUnit("s2", "autoshape", 2, 0, "指标", 14, 1.0, 0.0, 1.0, 1.0),
    ]
    cleaned = clean_slide_units(
        units,
        slide_index=1,
        profile=NoiseProfile(),
        slide_width=13.333,
        slide_height=7.5,
    )
    assert [unit.text for unit in cleaned.kept] == ["指标", "指标"]
    assert [unit.element_id for unit in cleaned.kept] == ["s1", "s2"]
    assert cleaned.duplicate_count == 1
    assert cleaned.raw_lines.count("指标") == 3

    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    prs.core_properties.title = "KPI 面板"
    prs.core_properties.author = "测试"
    blank = prs.slide_layouts[6]
    cover = prs.slides.add_slide(blank)
    _add_text_lines(cover, ["KPI 面板"], left=0.8, top=1.4, width=9.0, height=0.9, size=36)
    content = prs.slides.add_slide(blank)
    _add_text_lines(content, ["六个指标"], left=0.8, top=0.6, width=9.0, height=0.8, size=30)
    values = []
    for index in range(6):
        row, col = divmod(index, 3)
        value = f"覆盖 {index + 10} 个区域"
        values.append(value)
        _add_mixed_size_lines(
            content,
            [("指标", 14), (value, 11)],
            left=0.6 + col * 4.15,
            top=1.6 + row * 2.1,
            width=3.8,
            height=1.5,
        )
    summary = prs.slides.add_slide(blank)
    _add_text_lines(summary, ["下一步行动"], left=0.8, top=0.6, width=8.5, height=0.8, size=30)
    _add_text_lines(
        summary, ["继续推进 20 个业务域"], left=0.8, top=1.8, width=8.5, height=0.8, size=20
    )
    src = tmp_path / "kpi_grid.pptx"
    prs.save(str(src))
    result = outline_from_pptx(src)
    slide = result.outline.slides[1]
    cards = next(element for element in slide.elements if element.kind == "cards")
    assert len(cards.pairs) == 6
    assert [pair.label for pair in cards.pairs] == ["指标"] * 6
    assert [pair.value for pair in cards.pairs] == values
    assert result.semantic_stats["duplicate_units"] == 0

def test_edge_band_ignores_middle_small_text_and_missing_geometry() -> None:
    from pptforge.design.content_semantics import (
        NoiseProfile,
        SemanticUnit,
        build_noise_profile,
        clean_slide_units,
    )

    def unit(
        slide_index: int,
        order: int,
        text: str,
        *,
        top: float,
        left: float = 1.0,
        height: float = 0.3,
        size: float = 10.0,
    ) -> SemanticUnit:
        return SemanticUnit(
            f"p{slide_index}:s{order}",
            "text",
            order,
            0,
            text,
            size,
            left,
            top,
            3.0,
            height,
        )

    slides = []
    for slide_index in (1, 2, 3):
        slides.append(
            [
                unit(slide_index, 0, "重复小字正文", top=3.0),
                unit(slide_index, 1, "缺失几何重复正文", top=1e9, left=1e9, height=0.0),
                unit(slide_index, 2, "页脚固定文案", top=7.2, height=0.26, size=9.0),
                unit(
                    slide_index,
                    3,
                    "重复正文段落",
                    top=0.8,
                    height=5.0,
                    size=12.0,
                ),
            ]
        )
    profile = build_noise_profile(slides, slide_width=13.333, slide_height=7.5)
    assert profile.repeated_texts == frozenset({"页脚固定文案"})
    cleaned = clean_slide_units(
        slides[0],
        slide_index=1,
        profile=profile,
        slide_width=13.333,
        slide_height=7.5,
    )
    kept = [item.text for item in cleaned.kept]
    assert "重复小字正文" in kept
    assert "缺失几何重复正文" in kept
    assert "重复正文段落" in kept
    assert "页脚固定文案" not in kept
    assert cleaned.skipped_counts.get("repeated_header_footer") == 1
    assert "页脚固定文案" in cleaned.raw_lines
    assert "重复正文段落" not in profile.repeated_texts
    assert NoiseProfile().repeated_texts == frozenset()

def test_heading_applies_to_multi_paragraph_plain_and_preserves_stat_label() -> None:
    from pptforge.design import content_semantics as cs
    from pptforge.design.content_semantics import SemanticUnit

    def u(
        eid: str,
        order: int,
        idx: int,
        text: str,
        size: float,
        top: float,
        left: float = 1.0,
        width: float = 4.0,
        height: float = 0.4,
    ) -> SemanticUnit:
        return SemanticUnit(eid, "text", order, idx, text, size, left, top, width, height)

    plain_units = [
        u("head1", 0, 0, "章节标题", 12, 1.0, width=3.0, height=0.3),
        u("body1", 1, 0, "第一段正文内容。", 12, 1.75, width=4.0),
        u("body1", 2, 1, "第二段正文内容。", 12, 2.25, width=4.0),
    ]
    plain_result = cs.reconstruct_slide_body(
        plain_units,
        slide_index=1,
        slide_width=13.333,
        slide_height=7.5,
        title="页面标题",
        kicker="",
    )
    assert plain_result.elements
    plain_text = "\n".join(_collect_strings(plain_result.elements[0].to_dict()))
    assert "章节标题" in plain_text
    assert "第一段正文内容" in plain_text
    assert "第二段正文内容" in plain_text

    stat_units = [
        u("head2", 0, 0, "补充标题", 12, 1.0, width=3.0, height=0.3),
        u("stat1", 1, 0, "现在", 11, 1.75, left=1.0, width=4.0, height=0.5),
        u("stat1", 2, 1, "424 MB", 32, 2.35, left=1.0, width=3.0, height=0.6),
        u("stat1", 3, 2, "关掉 18 个插件", 10, 3.05, left=1.0, width=4.0, height=0.4),
        u("stat2", 4, 0, "拆开之后", 11, 1.75, left=5.5, width=4.0, height=0.5),
        u("stat2", 5, 1, "3.5 MB", 32, 2.35, left=5.5, width=3.0, height=0.6),
        u("stat2", 6, 2, "带服务 8.6MB", 10, 3.05, left=5.5, width=4.0, height=0.4),
    ]
    stat_result = cs.reconstruct_slide_body(
        stat_units,
        slide_index=2,
        slide_width=13.333,
        slide_height=7.5,
        title="统计标题",
        kicker="",
    )
    stat_element = next(element for element in stat_result.elements if element.kind == "stat")
    first = stat_element.pairs[0]
    assert first.label == "补充标题"
    assert "现在" in first.note
    assert "关掉 18 个插件" in first.note
    assert cs._apply_heading(cs._Atom(kind="plain", items=()), "H") is False

def test_small_numeric_units_preserved_and_discarded_numbers_archived(tmp_path: Path) -> None:
    from pptforge.design.content_semantics import NoiseProfile, SemanticUnit, clean_slide_units

    units = [
        SemanticUnit("kpi", "text", 0, 0, "8", 12, 1.0, 4.2, 0.5, 0.3),
        SemanticUnit("ratio", "text", 1, 0, "12/14", 12, 1.8, 4.2, 1.0, 0.3),
        SemanticUnit("page", "text", 2, 0, "2", 9, 11.8, 7.2, 0.4, 0.26),
        SemanticUnit("frac", "text", 3, 0, "2/14", 9, 11.8, 7.1, 0.6, 0.26),
        SemanticUnit("chapter", "text", 4, 0, "03", 14, 0.3, 4.2, 0.5, 0.4),
        SemanticUnit("page_index_kpi", "text", 5, 0, "2", 12, 1.0, 4.0, 0.5, 0.5),
        SemanticUnit("edge_kpi", "text", 6, 0, "36", 12, 1.0, 6.3, 0.8, 1.0),
    ]
    cleaned = clean_slide_units(
        units,
        slide_index=2,
        profile=NoiseProfile(),
        slide_width=13.333,
        slide_height=7.5,
    )
    kept = [unit.text for unit in cleaned.kept]
    assert "8" in kept
    assert "12/14" in kept
    assert "2" in kept
    assert "36" in kept
    assert kept.count("2") == 1
    assert "2/14" not in kept
    assert "03" not in kept
    assert cleaned.skipped_counts.get("page_number") == 2
    assert cleaned.skipped_counts.get("isolated_number") == 1
    assert "2" in cleaned.raw_lines
    assert "2/14" in cleaned.raw_lines
    assert "03" in cleaned.raw_lines

    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    prs.core_properties.title = "小号指标"
    prs.core_properties.author = "测试"
    blank = prs.slide_layouts[6]
    cover = prs.slides.add_slide(blank)
    _add_text_lines(cover, ["小号指标"], left=0.8, top=1.4, width=9.0, height=0.9, size=36)
    content = prs.slides.add_slide(blank)
    _add_text_lines(content, ["小号指标页"], left=0.8, top=0.6, width=9.0, height=0.8, size=30)
    _add_text_lines(
        content,
        ["覆盖 12 个业务域", "可用性 99.95%"],
        left=0.8,
        top=1.9,
        width=8.5,
        height=1.4,
        size=20,
    )
    _add_text_lines(content, ["8"], left=0.8, top=4.2, width=0.5, height=0.3, size=12)
    _add_text_lines(content, ["12/14"], left=1.8, top=4.2, width=1.0, height=0.3, size=12)
    summary = prs.slides.add_slide(blank)
    _add_text_lines(summary, ["下一步行动"], left=0.8, top=0.6, width=8.5, height=0.8, size=30)
    _add_text_lines(
        summary, ["继续推进 20 个业务域"], left=0.8, top=1.8, width=8.5, height=0.8, size=20
    )
    src = tmp_path / "small_kpi.pptx"
    prs.save(str(src))
    result = outline_from_pptx(src)
    text = "\n".join(_collect_strings(result.outline.to_dict()))
    assert "8" in text
    assert "12/14" in text
    assert "覆盖 12 个业务域" in text

def test_stat_and_timeline_validation_failures_fall_back_to_bullets(
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    from pptforge.design import content_semantics as cs
    from pptforge.design.content_semantics import SemanticUnit
    from pptforge.design.errors import DesignValidationError

    def stat_unit(
        element_id: str,
        order: int,
        index: int,
        text: str,
        size: float,
        top: float,
        left: float,
    ) -> SemanticUnit:
        return SemanticUnit(
            element_id,
            "autoshape",
            order,
            index,
            text,
            size,
            left,
            top,
            4.0,
            0.7,
        )

    stat_units = [
        stat_unit("s1", 0, 0, "现在（常驻 Node 进程）", 11, 1.4, 0.5),
        stat_unit("s1", 1, 1, "424 MB", 32, 2.2, 0.5),
        stat_unit("s1", 2, 2, "关掉 18 个插件后仍有 400MB", 10, 3.0, 0.5),
        stat_unit("s2", 3, 0, "拆开之后（Rust 内核）", 11, 1.4, 5.0),
        stat_unit("s2", 4, 1, "3.5 MB", 32, 2.2, 5.0),
        stat_unit("s2", 5, 2, "带 HTTP 服务 8.6MB", 10, 3.0, 5.0),
        stat_unit("ctx1", 6, 0, "为什么调不动", 11, 5.0, 0.5),
        stat_unit("ctx1", 7, 1, "启动即加载太多", 10, 5.5, 0.5),
    ]
    timeline_units = []
    order = 0
    for idx, (date, phase) in enumerate(
        [("2027 Q1", "建底座"), ("2027 Q2", "通接口"), ("2027 Q3", "扩生态")]
    ):
        timeline_units.append(
            stat_unit(f"t{idx}", order, 0, date, 13, 1.5, 0.5 + idx * 2.6)
        )
        order += 1
        timeline_units.append(
            stat_unit(f"t{idx}", order, 1, phase, 15, 1.5, 0.5 + idx * 2.6)
        )
        order += 1

    original = cs.SlideElement

    def raising_slide_element(*args: Any, **kwargs: Any) -> SlideElement:
        if kwargs.get("kind") in ("stat", "timeline"):
            raise DesignValidationError("forced layout rejection", field="elements")
        return original(*args, **kwargs)

    monkeypatch.setattr(cs, "SlideElement", raising_slide_element)

    stat_result = cs.reconstruct_slide_body(
        stat_units,
        slide_index=1,
        slide_width=13.333,
        slide_height=7.5,
        title="统计页",
        kicker="",
    )
    assert stat_result.elements
    assert stat_result.elements[0].kind == "bullets"
    assert stat_result.role_hint == "key-points"
    stat_text = "\n".join(_collect_strings(stat_result.elements[0].to_dict()))
    assert "424 MB" in stat_text
    assert "3.5 MB" in stat_text
    assert "为什么调不动" in stat_text
    assert "启动即加载太多" in stat_text

    timeline_result = cs.reconstruct_slide_body(
        timeline_units,
        slide_index=2,
        slide_width=13.333,
        slide_height=7.5,
        title="路线图页",
        kicker="",
    )
    assert timeline_result.elements
    assert timeline_result.elements[0].kind == "bullets"
    assert timeline_result.role_hint == "key-points"
    timeline_text = "\n".join(_collect_strings(timeline_result.elements[0].to_dict()))
    assert "2027 Q1" in timeline_text
    assert "2027 Q3" in timeline_text
    assert "建底座" in timeline_text

def test_mixed_fallback_preserves_notes_and_forces_archive() -> None:
    from pptforge.design import content_semantics as cs
    from pptforge.design.content_semantics import SemanticUnit

    def u(
        eid: str,
        order: int,
        idx: int,
        text: str,
        size: float,
        top: float,
        left: float,
    ) -> SemanticUnit:
        return SemanticUnit(eid, "autoshape", order, idx, text, size, left, top, 4.0, 0.5)

    units = [
        u("stat", 0, 0, "现在", 11, 1.4, 0.5),
        u("stat", 1, 1, "424 MB", 32, 2.0, 0.5),
        u("stat", 2, 2, "关掉 18 个插件", 10, 2.7, 0.5),
        u("card", 3, 0, "方案", 14, 1.4, 5.0),
        u("card", 4, 1, "只改配置", 10, 1.9, 5.0),
    ]
    result = cs.reconstruct_slide_body(
        units,
        slide_index=1,
        slide_width=13.333,
        slide_height=7.5,
        title="混合页",
        kicker="",
        raw_lines=("现在", "424 MB", "关掉 18 个插件", "方案", "只改配置"),
    )
    assert result.elements and result.elements[0].kind == "bullets"
    visible = "\n".join(_collect_strings(result.elements[0].to_dict()))
    assert "关掉 18 个插件" in visible
    assert result.needs_archive is True
    assert "关掉 18 个插件" in result.archive_lines

    from pptforge.design.html_template import LabelValue

    items, overflow, trimmed = cs._fallback_bullet_items(
        [LabelValue(label="指标", value="12%", note="备注保留")],
        overflow_notes=[],
    )
    assert overflow == 0 and trimmed == 0
    assert any("备注保留" in item for item in items)

def test_nested_containment_never_drops_inner_content() -> None:
    from pptforge.design import content_semantics as cs
    from pptforge.design.content_semantics import SemanticUnit

    def shape(
        eid: str, order: int, text: str, left: float, top: float, width: float, height: float
    ) -> SemanticUnit:
        return SemanticUnit(eid, "autoshape", order, 0, text, 12, left, top, width, height)

    units = [
        shape("outerA", 0, "大容器", 0.0, 0.0, 6.0, 4.0),
        shape("middleB", 1, "中间容器", 4.0, 1.0, 4.0, 2.0),
        shape("leafC", 2, "最内层内容", 7.0, 1.5, 1.5, 1.0),
    ]
    result = cs.reconstruct_slide_body(
        units,
        slide_index=1,
        slide_width=13.333,
        slide_height=7.5,
        title="嵌套容器页",
        kicker="",
    )
    rendered = "\n".join(_collect_strings([element.to_dict() for element in result.elements]))
    assert "大容器" in rendered
    assert "中间容器" in rendered
    assert "最内层内容" in rendered

def test_cards_split_over_capacity_caps_pairs_and_archives_overflow() -> None:
    from pptforge.design import content_semantics as cs
    from pptforge.design.content_semantics import SemanticUnit

    units: list[SemanticUnit] = []
    order = 0
    for index in range(6):
        row, col = divmod(index, 3)
        left = 0.5 + col * 4.2
        top = 1.5 + row * 2.0
        long_value = "甲" * 305 + f"溢出标记{index}"
        units.append(
            SemanticUnit(
                f"card{index}",
                "autoshape",
                order,
                0,
                f"卡片{index}",
                14,
                left,
                top,
                3.8,
                1.5,
            )
        )
        order += 1
        units.append(
            SemanticUnit(
                f"card{index}",
                "autoshape",
                order,
                1,
                long_value,
                10,
                left,
                top,
                3.8,
                1.5,
            )
        )
        order += 1
    result = cs.reconstruct_slide_body(
        units,
        slide_index=1,
        slide_width=13.333,
        slide_height=7.5,
        title="超长卡片页",
        kicker="",
    )
    assert result.elements and result.elements[0].kind == "cards"
    assert len(result.elements[0].pairs) <= 6
    assert result.stats["overflow_units"] >= 1
    assert any("溢出标记" in line for line in result.archive_lines)

def test_stacked_headings_are_not_consumed_as_targets() -> None:
    from pptforge.design import content_semantics as cs
    from pptforge.design.content_semantics import SemanticUnit

    def u(
        eid: str,
        order: int,
        idx: int,
        text: str,
        top: float,
        height: float = 0.3,
        width: float = 4.0,
    ) -> SemanticUnit:
        return SemanticUnit(eid, "text", order, idx, text, 12, 1.0, top, width, height)

    units = [
        u("h1", 0, 0, "主标题", 1.0),
        u("h2", 1, 0, "副标题", 1.45),
        u("body", 2, 0, "正文第一段。", 1.95, height=0.6),
        u("body", 3, 1, "正文第二段。", 2.35, height=0.6),
    ]
    result = cs.reconstruct_slide_body(
        units,
        slide_index=1,
        slide_width=13.333,
        slide_height=7.5,
        title="页面标题",
        kicker="",
    )
    rendered = "\n".join(_collect_strings([e.to_dict() for e in result.elements]))
    assert rendered.count("主标题") == 1
    assert rendered.count("副标题") == 1
    assert rendered.count("正文第一段") == 1
    assert rendered.count("正文第二段") == 1


def test_core_llm_placeholder_does_not_call_backend(tmp_path: Path) -> None:
    src = _build_scattered_pptx(tmp_path)

    class _BoomBackend:
        def complete(self, prompt: str) -> str:
            raise AssertionError("core must not invoke LLM backend")

    result = outline_from_pptx(src, semantic_llm=True, llm_backend=_BoomBackend())
    assert result.semantic_stats["llm"]["enabled"] is False
    assert result.semantic_stats["llm"]["available"] is False
    assert result.semantic_stats["llm"]["applied"] == 0
    assert any("AESTH-010b" in item for item in result.warnings)


def test_stat_note_over_budget_keeps_visible_prefix_and_archives_tail() -> None:
    from pptforge.design import content_semantics as cs
    from pptforge.design.content_semantics import SemanticUnit

    def u(
        eid: str,
        order: int,
        idx: int,
        text: str,
        size: float,
        top: float,
        left: float,
    ) -> SemanticUnit:
        return SemanticUnit(eid, "text", order, idx, text, size, left, top, 4.5, 0.5)

    units = [
        u("head", 0, 0, "补充标题", 12, 1.0, 1.0),
        u("stat1", 1, 0, "现在（常驻 Node 进程）", 11, 1.75, 1.0),
        u("stat1", 2, 1, "424 MB", 32, 2.35, 1.0),
        u("stat1", 3, 2, "关掉 18 个插件后仍有 400MB", 10, 3.05, 1.0),
        u("stat2", 4, 0, "拆开之后", 11, 1.75, 6.5),
        u("stat2", 5, 1, "3.5 MB", 32, 2.35, 6.5),
        u("stat2", 6, 2, "带服务 8.6MB", 10, 3.05, 6.5),
    ]
    result = cs.reconstruct_slide_body(
        units,
        slide_index=1,
        slide_width=13.333,
        slide_height=7.5,
        title="统计页",
        kicker="",
    )
    stat_element = next(element for element in result.elements if element.kind == "stat")
    first = stat_element.pairs[0]
    assert first.label == "补充标题"
    assert first.note
    assert "现在" in first.note
    assert cs._display_width(first.note) <= cs.STAT_NOTE_UNITS
    assert result.needs_archive is True
    assert any("400MB" in line for line in result.archive_lines)


def test_provenance_fallback_target_when_semantic_elements_empty(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    from pptforge.design import content_semantics as cs
    from pptforge.design.errors import DesignValidationError

    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    prs.core_properties.title = "provenance"
    prs.core_properties.author = "测试"
    blank = prs.slide_layouts[6]
    cover = prs.slides.add_slide(blank)
    _add_text_lines(cover, ["provenance"], left=0.8, top=1.4, width=9.0, height=0.9, size=36)
    content = prs.slides.add_slide(blank)
    _add_text_lines(content, ["正文页"], left=0.8, top=0.6, width=9.0, height=0.8, size=30)
    _add_text_lines(
        content,
        ["第一段正文", "第二段正文"],
        left=0.8,
        top=1.8,
        width=8.5,
        height=1.6,
        size=20,
    )
    summary = prs.slides.add_slide(blank)
    _add_text_lines(summary, ["下一步行动"], left=0.8, top=0.6, width=8.5, height=0.8, size=30)
    _add_text_lines(
        summary, ["继续推进 20 个业务域"], left=0.8, top=1.8, width=8.5, height=0.8, size=20
    )
    src = tmp_path / "provenance_fallback.pptx"
    prs.save(str(src))

    def _reject(*args: Any, **kwargs: Any) -> Any:
        raise DesignValidationError("forced", field="elements")

    monkeypatch.setattr(cs, "SlideElement", _reject)
    result = outline_from_pptx(src)
    record = next(item for item in result.provenance["slide_map"] if item["slide"] == 2)
    all_targets = [
        target for mapping in record["mappings"] for target in mapping["targets"]
    ]
    assert "elements[0:bullets]" in all_targets


def test_bullet_callout_stat_context_tails_are_archived() -> None:
    from pptforge.design import content_semantics as cs
    from pptforge.design.content_semantics import SemanticUnit

    tails: list[str] = []
    items, trimmed = cs._trim_items_budget(
        ["甲" * 76 + "要点尾部标记"], trimmed_notes=tails
    )
    assert trimmed == 1
    assert tails and "要点尾部标记" in tails[0]
    assert items and cs._display_width(items[0]) <= cs._bullet_limit(1)

    notes: list[str] = []
    fallback_items, overflow, trimmed_fb = cs._fallback_bullet_items(
        [cs.LabelValue(label="长项", value="乙" * 120 + "兜底尾部标记")],
        overflow_notes=notes,
    )
    assert fallback_items and trimmed_fb >= 1
    assert overflow == 0
    assert any("兜底尾部标记" in note for note in notes)

    plain_units = [
        SemanticUnit(
            "body",
            "text",
            0,
            0,
            "甲" * 76 + "要点尾部标记",
            20,
            1.0,
            1.5,
            8.0,
            1.0,
        )
    ]
    plain_result = cs.reconstruct_slide_body(
        plain_units,
        slide_index=1,
        slide_width=13.333,
        slide_height=7.5,
        title="长要点页",
        kicker="",
    )
    plain_visible = "\n".join(
        _collect_strings([e.to_dict() for e in plain_result.elements])
    )
    assert "要点尾部标记" not in plain_visible
    assert any("要点尾部标记" in line for line in plain_result.archive_lines)
    assert plain_result.stats["trimmed_units"] >= 1
    assert plain_result.stats["overflow_units"] >= 1

    callout_units = [
        SemanticUnit("card", "autoshape", 0, 0, "要点", 14, 1.0, 1.5, 4.0, 0.5),
        SemanticUnit("card", "autoshape", 1, 1, "内容", 10, 1.0, 1.9, 4.0, 0.5),
        SemanticUnit(
            "callout",
            "text",
            2,
            0,
            "结论：" + "丙" * 40 + "结论尾部标记",
            11,
            1.0,
            5.0,
            10.2,
            0.4,
        ),
    ]
    callout_result = cs.reconstruct_slide_body(
        callout_units,
        slide_index=2,
        slide_width=13.333,
        slide_height=7.5,
        title="结论页",
        kicker="",
    )
    callout_visible = json.dumps(
        [e.to_dict() for e in callout_result.elements], ensure_ascii=False
    )
    assert "结论尾部标记" not in callout_visible
    assert any("结论尾部标记" in line for line in callout_result.archive_lines)
    assert callout_result.stats["trimmed_units"] >= 1
    assert callout_result.stats["overflow_units"] >= 1

    stat_units = [
        SemanticUnit("stat1", "autoshape", 0, 0, "现在", 11, 1.0, 1.4, 4.0, 0.5),
        SemanticUnit("stat1", "autoshape", 1, 1, "424 MB", 32, 1.0, 2.0, 3.0, 0.6),
        SemanticUnit("stat1", "autoshape", 2, 2, "说明一", 10, 1.0, 2.7, 4.0, 0.4),
        SemanticUnit("stat2", "autoshape", 3, 0, "拆开之后", 11, 6.0, 1.4, 4.0, 0.5),
        SemanticUnit("stat2", "autoshape", 4, 1, "3.5 MB", 32, 6.0, 2.0, 3.0, 0.6),
        SemanticUnit("stat2", "autoshape", 5, 2, "说明二", 10, 6.0, 2.7, 4.0, 0.4),
        SemanticUnit("ctx", "autoshape", 6, 0, "解释", 14, 1.0, 4.2, 5.0, 0.5),
        SemanticUnit(
            "ctx", "autoshape", 7, 1, "甲" * 48 + "上下文尾部标记", 10, 1.0, 4.7, 6.0, 0.5
        ),
    ]
    stat_result = cs.reconstruct_slide_body(
        stat_units,
        slide_index=3,
        slide_width=13.333,
        slide_height=7.5,
        title="统计页",
        kicker="",
    )
    stat_visible = json.dumps(
        [e.to_dict() for e in stat_result.elements], ensure_ascii=False
    )
    assert "上下文尾部标记" not in stat_visible
    assert any("上下文尾部标记" in line for line in stat_result.archive_lines)
    assert stat_result.stats["trimmed_units"] >= 1
    assert stat_result.stats["overflow_units"] >= 1


def test_mixed_fallback_and_containment_row_merge_preserve_notes() -> None:
    from pptforge.design import content_semantics as cs
    from pptforge.design.content_semantics import SemanticUnit

    atoms = [
        cs._Atom(
            kind="stat",
            label="指标",
            value="12%",
            note="统计备注标记",
            left=0.0,
            top=0.0,
            width=2.0,
            height=1.0,
            order=0,
        )
    ]
    items, _ = cs._compress_blocks_to_bullets(atoms)
    assert items and "统计备注标记" in items[0]

    mixed_units = [
        SemanticUnit("stat", "autoshape", 0, 0, "现在", 11, 1.0, 1.4, 4.0, 0.5),
        SemanticUnit("stat", "autoshape", 1, 1, "424 MB", 32, 1.0, 2.0, 3.0, 0.6),
        SemanticUnit("stat", "autoshape", 2, 2, "统计备注标记", 10, 1.0, 2.7, 4.0, 0.4),
        SemanticUnit("card", "autoshape", 3, 0, "方案", 14, 6.0, 1.4, 4.0, 0.4),
        SemanticUnit("card", "autoshape", 4, 1, "只改配置", 10, 6.0, 1.9, 4.0, 0.4),
        SemanticUnit("plain", "text", 5, 0, "普通正文内容", 12, 1.0, 4.0, 4.0, 0.4),
    ]
    mixed_result = cs.reconstruct_slide_body(
        mixed_units,
        slide_index=1,
        slide_width=13.333,
        slide_height=7.5,
        title="混合页",
        kicker="",
    )
    mixed_visible = "\n".join(
        _collect_strings([e.to_dict() for e in mixed_result.elements])
    )
    assert "统计备注标记" in mixed_visible

    outer = cs._Atom(
        kind="card",
        label="外容器",
        value="外部值",
        left=0.0,
        top=0.0,
        width=6.0,
        height=4.0,
        order=0,
        element_id="outer",
    )
    child = cs._Atom(
        kind="stat",
        label="子项",
        value="10%",
        note="子项备注标记",
        left=1.0,
        top=1.0,
        width=2.0,
        height=1.0,
        order=1,
        element_id="child",
    )
    contained = cs._apply_containment([outer, child], merged_flag=[])
    assert contained and "子项备注标记" in contained[0].value

    first = cs._Atom(
        kind="card",
        label="行标题",
        value="行值",
        note="行备注一",
        left=0.0,
        top=0.0,
        width=2.0,
        height=1.0,
        order=0,
        element_id="row1",
    )
    second = cs._Atom(
        kind="card",
        label="子卡",
        value="子值",
        note="行备注二",
        left=2.2,
        top=0.0,
        width=4.0,
        height=1.0,
        order=1,
        element_id="row2",
    )
    grouped = cs._apply_row_grouping(
        [first, second], slide_width=13.333, merged_flag=[]
    )
    assert grouped
    assert "行备注一" in grouped[0].note and "行备注二" in grouped[0].note


def test_archive_budget_prioritizes_extra_over_raw_lines() -> None:
    from pptforge.design.content_semantics import _extract_archive_lines

    raw_lines = [f"原始行{i:03d}" for i in range(130)]
    archived = _extract_archive_lines(raw_lines, extra=["尾部归档标记"])
    assert len(archived) <= 120
    assert "尾部归档标记" in archived
    assert "原始行000" in archived

    long_raw = [("甲" * 250 + f"{i:02d}") for i in range(40)]
    archived_chars = _extract_archive_lines(
        long_raw, extra=["字符预算尾部标记"]
    )
    assert "字符预算尾部标记" in archived_chars
    assert sum(len(line) + 1 for line in archived_chars) <= 6000


def test_reconstruct_archive_extra_wins_when_raw_lines_near_budget() -> None:
    from pptforge.design import content_semantics as cs
    from pptforge.design.content_semantics import SemanticUnit

    texts = [
        "要点一。",
        "要点二。",
        "要点三。",
        "要点四。",
        "溢出要点标记五。",
        "要点六。",
        "要点七。",
        "要点八。",
    ]
    units = [
        SemanticUnit("p1", "text", i, i, text, 16, 1.0, 1.0, 6.0, 4.0)
        for i, text in enumerate(texts)
    ]
    raw_lines = tuple(f"原始行{i:03d}" for i in range(125))
    result = cs.reconstruct_slide_body(
        units,
        slide_index=1,
        slide_width=13.333,
        slide_height=7.5,
        title="归档预算页",
        kicker="",
        raw_lines=raw_lines,
    )
    assert result.elements
    assert result.needs_archive is True
    assert len(result.archive_lines) <= cs.MAX_ARCHIVE_LINES
    assert any("溢出要点标记" in line for line in result.archive_lines)
    assert result.stats["overflow_units"] >= 1
