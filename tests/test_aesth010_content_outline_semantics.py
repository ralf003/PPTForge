"""AESTH-010a Part B2：content_outline 语义集成/端到端回归测试（无 skip，纯离线）。"""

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


def _text(
    slide: Any,
    lines: str | list[str],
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
    values = [lines] if isinstance(lines, str) else lines
    for index, line in enumerate(values):
        paragraph = frame.paragraphs[0] if index == 0 else frame.add_paragraph()
        run = paragraph.add_run()
        run.text = line
        run.font.size = Pt(size)
        run.font.name = "Microsoft YaHei"
    return box


def _mixed(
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


def _chrome(slide: Any, page_number: int) -> None:
    _text(slide, "星辰科技 · 内部资料", left=0.62, top=0.12, width=5.0, height=0.25, size=9)
    _text(
        slide,
        "云原生网关年度复盘 · 架构评审",
        left=0.62,
        top=7.10,
        width=8.0,
        height=0.26,
        size=9,
    )
    _text(slide, str(page_number), left=11.80, top=7.10, width=1.0, height=0.26, size=9)


def _build_scattered_pptx(tmp_path: Path) -> Path:
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    prs.core_properties.title = "云原生网关年度复盘"
    prs.core_properties.author = "李四"
    blank = prs.slide_layouts[6]

    cover = prs.slides.add_slide(blank)
    _text(cover, "云原生网关年度复盘", left=0.8, top=1.4, width=9.0, height=1.0, size=36)
    _text(cover, "2026 年度架构评审", left=0.8, top=2.6, width=9.0, height=0.6, size=20)
    _text(
        cover,
        ["汇报人：李四", "日期：2026-12"],
        left=0.8,
        top=4.8,
        width=6.0,
        height=1.0,
        size=14,
    )

    fragmented = prs.slides.add_slide(blank)
    _chrome(fragmented, 2)
    _text(fragmented, "一图看懂", left=0.62, top=0.30, width=4.0, height=0.26, size=10)
    _text(
        fragmented,
        "核心架构：三层两个契约",
        left=0.62,
        top=0.56,
        width=11.0,
        height=0.62,
        size=28,
    )
    _text(fragmented, "03", left=0.25, top=3.50, width=0.8, height=0.5, size=14)
    _text(fragmented, "→", left=0.25, top=4.20, width=0.6, height=0.4, size=14)
    _mixed(
        fragmented,
        [("入口层", 14), ("渠道 / UI / 账号", 10)],
        left=0.62,
        top=1.50,
        width=3.90,
        height=1.20,
    )
    _mixed(
        fragmented,
        [("执行层", 14), ("AgentCore · Rust 内核", 10)],
        left=4.70,
        top=1.50,
        width=3.90,
        height=1.20,
    )
    _mixed(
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
    _text(
        fragmented,
        "层与层之间只有两个契约：",
        left=0.62,
        top=2.95,
        width=5.90,
        height=0.40,
        size=12,
    )
    _text(
        fragmented,
        "HTTP/SSE（对外）和工具 ABI（对内）。",
        left=6.60,
        top=2.95,
        width=5.90,
        height=0.40,
        size=12,
    )
    _text(
        fragmented,
        "换任意一层，另外两层不动。",
        left=0.62,
        top=6.35,
        width=12.09,
        height=0.50,
        size=11,
    )

    overflow = prs.slides.add_slide(blank)
    _chrome(overflow, 3)
    _text(overflow, "超量要点页", left=0.62, top=0.56, width=11.0, height=0.62, size=28)
    _text(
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
    _chrome(timeline, 4)
    _text(timeline, "实施路线", left=0.62, top=0.56, width=11.0, height=0.62, size=28)
    dates = [
        ("2027 Q1", "建底座", "内核 ABI 定稿", "Gateway 接入"),
        ("2027 Q2", "通接口", "统一适配层", "首个试点"),
        ("2027 Q3", "扩生态", "兼容第三方", "插件市场"),
        ("2027 Q4", "标杆复用", "端边云产品", "标准与精简"),
    ]
    for index, (date, phase, detail_a, detail_b) in enumerate(dates):
        left = 0.62 + index * 3.05
        _mixed(
            timeline,
            [(date, 13), (phase, 15)],
            left=left,
            top=1.55,
            width=2.60,
            height=0.70,
        )
        _text(
            timeline,
            [detail_a, detail_b],
            left=left,
            top=2.45,
            width=2.55,
            height=0.80,
            size=10,
        )
    _text(
        timeline,
        "Q1 判定标准：内核 RSS < 10MB，启动毫秒级。",
        left=0.62,
        top=5.30,
        width=12.09,
        height=0.60,
        size=11,
    )

    summary = prs.slides.add_slide(blank)
    _chrome(summary, 5)
    _text(summary, "下一步行动", left=0.62, top=0.56, width=11.0, height=0.62, size=28)
    _text(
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
    assert "扩展至 20 个业务域" in visible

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
    assert len(primary.items) == 4
    assert "指标 G 引用来源 [1]" in overflow_slide.notes
    assert "指标 H 覆盖 14 个区域" in overflow_slide.notes
    assert "原文：" in overflow_slide.notes
    summary_slide = outline.slides[-1]
    assert summary_slide.notes.startswith("原始备注：保留")
    assert "原文：" in summary_slide.notes
    assert "星辰科技 · 内部资料" in summary_slide.notes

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
    assert cleaned.raw_lines == ["指标"]

    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    prs.core_properties.title = "KPI 面板"
    prs.core_properties.author = "测试"
    blank = prs.slide_layouts[6]
    cover = prs.slides.add_slide(blank)
    _text(cover, "KPI 面板", left=0.8, top=1.4, width=9.0, height=0.9, size=36)
    content = prs.slides.add_slide(blank)
    _text(content, "六个指标", left=0.8, top=0.6, width=9.0, height=0.8, size=30)
    values = []
    for index in range(6):
        row, col = divmod(index, 3)
        value = f"覆盖 {index + 10} 个区域"
        values.append(value)
        _mixed(
            content,
            [("指标", 14), (value, 11)],
            left=0.6 + col * 4.15,
            top=1.6 + row * 2.1,
            width=3.8,
            height=1.5,
        )
    summary = prs.slides.add_slide(blank)
    _text(summary, "下一步行动", left=0.8, top=0.6, width=8.5, height=0.8, size=30)
    _text(summary, "继续推进 20 个业务域", left=0.8, top=1.8, width=8.5, height=0.8, size=20)
    src = tmp_path / "kpi_grid.pptx"
    prs.save(str(src))
    result = outline_from_pptx(src)
    slide = result.outline.slides[1]
    cards = next(element for element in slide.elements if element.kind == "cards")
    assert len(cards.pairs) == 6
    assert [pair.label for pair in cards.pairs] == ["指标"] * 6
    assert [pair.value for pair in cards.pairs] == values
    assert result.semantic_stats["duplicate_units"] == 0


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
    assert "8" in kept and "12/14" in kept and "2" in kept and "36" in kept
    assert kept.count("2") == 1
    assert "2/14" not in kept and "03" not in kept
    assert cleaned.skipped_counts.get("page_number") == 2
    assert cleaned.skipped_counts.get("isolated_number") == 1
    assert "2" in cleaned.raw_lines and "2/14" in cleaned.raw_lines and "03" in cleaned.raw_lines

    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    prs.core_properties.title = "小号指标"
    prs.core_properties.author = "测试"
    blank = prs.slide_layouts[6]
    cover = prs.slides.add_slide(blank)
    _text(cover, "小号指标", left=0.8, top=1.4, width=9.0, height=0.9, size=36)
    content = prs.slides.add_slide(blank)
    _text(content, "小号指标页", left=0.8, top=0.6, width=9.0, height=0.8, size=30)
    _text(
        content,
        ["覆盖 12 个业务域", "可用性 99.95%"],
        left=0.8,
        top=1.9,
        width=8.5,
        height=1.4,
        size=20,
    )
    _text(content, "8", left=0.8, top=4.2, width=0.5, height=0.3, size=12)
    _text(content, "12/14", left=1.8, top=4.2, width=1.0, height=0.3, size=12)
    summary = prs.slides.add_slide(blank)
    _text(summary, "下一步行动", left=0.8, top=0.6, width=8.5, height=0.8, size=30)
    _text(summary, "继续推进 20 个业务域", left=0.8, top=1.8, width=8.5, height=0.8, size=20)
    src = tmp_path / "small_kpi.pptx"
    prs.save(str(src))
    result = outline_from_pptx(src)
    text = "\n".join(_collect_strings(result.outline.to_dict()))
    assert "8" in text and "12/14" in text and "覆盖 12 个业务域" in text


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
    _text(cover, "provenance", left=0.8, top=1.4, width=9.0, height=0.9, size=36)
    content = prs.slides.add_slide(blank)
    _text(content, "正文页", left=0.8, top=0.6, width=9.0, height=0.8, size=30)
    _text(
        content,
        ["第一段正文", "第二段正文"],
        left=0.8,
        top=1.8,
        width=8.5,
        height=1.6,
        size=20,
    )
    summary = prs.slides.add_slide(blank)
    _text(summary, "下一步行动", left=0.8, top=0.6, width=8.5, height=0.8, size=30)
    _text(summary, "继续推进 20 个业务域", left=0.8, top=1.8, width=8.5, height=0.8, size=20)
    src = tmp_path / "provenance_fallback.pptx"
    prs.save(str(src))

    def _reject(*args: Any, **kwargs: Any) -> Any:
        raise DesignValidationError("forced", field="elements")

    monkeypatch.setattr(cs, "_new_slide_element", _reject)
    result = outline_from_pptx(src)
    record = next(item for item in result.provenance["slide_map"] if item["slide"] == 2)
    all_targets = [target for mapping in record["mappings"] for target in mapping["targets"]]
    assert "elements[0:bullets]" in all_targets
