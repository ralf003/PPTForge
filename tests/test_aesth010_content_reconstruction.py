"""AESTH-010：PPTX 内容层语义重构/去噪/容量与可选 LLM 路径回归（无 skip）。"""

from __future__ import annotations

import json
from pathlib import Path
from typing import Any

import pytest
from pptx import Presentation
from pptx.util import Inches, Pt

from pptforge.design.content_outline import outline_from_document, outline_from_pptx
from pptforge.design.html_template import DeckOutline, SlideElement, render_html_deck
from pptforge.roles.llm import ReplayBackend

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


def _build_simple_content_pptx(tmp_path: Path) -> Path:
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    prs.core_properties.title = "城市韧性平台"
    prs.core_properties.author = "张三"
    blank = prs.slide_layouts[6]
    cover = prs.slides.add_slide(blank)
    _add_text_lines(cover, ["城市韧性平台"], left=0.8, top=1.4, width=9.0, height=0.9, size=36)
    content = prs.slides.add_slide(blank)
    _add_text_lines(
        content, ["核心发现"], left=0.8, top=0.6, width=8.5, height=0.8, size=30
    )
    _add_text_lines(
        content,
        ["故障响应时间下降 35%", "覆盖 12 个业务域", "API 可用性达到 99.95%"],
        left=0.8,
        top=1.8,
        width=8.5,
        height=2.4,
        size=20,
    )
    summary = prs.slides.add_slide(blank)
    _add_text_lines(
        summary, ["下一步行动"], left=0.8, top=0.6, width=8.5, height=0.8, size=30
    )
    _add_text_lines(
        summary, ["扩展至 20 个业务域"], left=0.8, top=1.8, width=8.5, height=0.8, size=20
    )
    output = tmp_path / "simple.pptx"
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
    assert len(primary.items) == 6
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


def test_document_outline_has_no_semantic_reconstruction_regression(tmp_path: Path) -> None:
    md_path = tmp_path / "brief.md"
    md_path.write_text(
        "# 城市韧性平台年度复盘\n\n"
        "## 一、现状\n"
        "- 覆盖 12 个业务域\n"
        "- API 可用性达到 99.95% [1]\n",
        encoding="utf-8",
    )
    result = outline_from_document(md_path)
    assert result.semantic_warnings == ()
    assert result.semantic_stats == {}
    payload = result.to_dict()
    assert "semantic_warnings" not in payload
    assert "semantic_stats" not in payload
    assert result.outline.slides[0].role == "cover"
    assert result.outline.slides[-1].role == "summary"
    all_text = "\n".join(_collect_strings(result.outline.to_dict()))
    assert "99.95%" in all_text
    assert "覆盖 12 个业务域" in all_text
    assert "来源：line:" in all_text


def test_optional_llm_path_validates_preserves_and_falls_back(tmp_path: Path) -> None:
    src = _build_simple_content_pptx(tmp_path)
    valid_response = json.dumps(
        {
            "title": "故障响应下降 35%，覆盖 12 个业务域",
            "kicker": "核心发现",
            "elements": [
                {
                    "kind": "bullets",
                    "items": [
                        "故障响应时间下降 35%",
                        "覆盖 12 个业务域",
                        "API 可用性达到 99.95%",
                    ],
                },
                {"kind": "callout", "text": "API 可用性达到 99.95%"},
            ],
            "notes": "压缩改写",
        },
        ensure_ascii=False,
    )
    applied = outline_from_pptx(
        src,
        semantic_llm=True,
        llm_backend=ReplayBackend(
            responses={"故障响应时间下降 35%": valid_response}, default=""
        ),
    )
    content_slide = applied.outline.slides[1]
    assert content_slide.title == "故障响应下降 35%，覆盖 12 个业务域"
    assert content_slide.role == "key-points"
    element_kinds = [element.kind for element in content_slide.elements]
    assert element_kinds == ["bullets", "callout"]
    assert content_slide.elements[0].items == (
        "故障响应时间下降 35%",
        "覆盖 12 个业务域",
        "API 可用性达到 99.95%",
    )
    assert "原文：" in content_slide.notes
    assert "故障响应时间下降 35%" in content_slide.notes
    assert applied.semantic_stats["llm"]["applied"] == 1
    assert "P2: llm_applied" in applied.semantic_warnings
    assert applied.provenance["semantic"]["stats"]["llm"]["applied"] == 1

    missing_fact = json.dumps(
        {
            "title": "故障响应下降 35%",
            "elements": [
                {
                    "kind": "bullets",
                    "items": ["故障响应时间下降 35%", "覆盖 12 个业务域"],
                }
            ],
        },
        ensure_ascii=False,
    )
    rejected = outline_from_pptx(
        src,
        semantic_llm=True,
        llm_backend=ReplayBackend(
            responses={"故障响应时间下降 35%": missing_fact}, default=""
        ),
    )
    fallback_slide = rejected.outline.slides[1]
    assert fallback_slide.title == "核心发现"
    fallback_text = "\n".join(_collect_strings(fallback_slide.to_dict()))
    assert "99.95%" in fallback_text
    assert rejected.semantic_stats["llm"]["rejected"] == 1
    assert any("llm_rejected(facts_missing)" in item for item in rejected.semantic_warnings)

    bad_schema = json.dumps(
        {
            "title": "x",
            "elements": [{"kind": "table", "headers": ["a"], "rows": [["b"]]}],
        },
        ensure_ascii=False,
    )
    schema_fallback = outline_from_pptx(
        src,
        semantic_llm=True,
        llm_backend=ReplayBackend(
            responses={"故障响应时间下降 35%": bad_schema}, default=""
        ),
    )
    assert schema_fallback.outline.slides[1].title == "核心发现"
    assert schema_fallback.semantic_stats["llm"]["rejected"] == 1

    over_capacity = json.dumps(
        {
            "title": "故障响应下降 35%",
            "elements": [
                {
                    "kind": "bullets",
                    "items": [
                        "故障响应时间下降 35%",
                        "覆盖 12 个业务域",
                        "API 可用性达到 99.95%",
                        "额外 1",
                        "额外 2",
                        "额外 3",
                        "额外 4",
                    ],
                }
            ],
        },
        ensure_ascii=False,
    )
    capped = outline_from_pptx(
        src,
        semantic_llm=True,
        llm_backend=ReplayBackend(
            responses={"故障响应时间下降 35%": over_capacity}, default=""
        ),
    )
    assert capped.semantic_stats["llm"]["rejected"] == 1
    assert any("capacity_exceeded" in item for item in capped.semantic_warnings)

    class _BrokenBackend:
        def complete(self, prompt: str) -> str:
            raise RuntimeError("endpoint down")

    broken = outline_from_pptx(src, semantic_llm=True, llm_backend=_BrokenBackend())
    assert broken.outline.slides[1].title == "核心发现"
    assert broken.semantic_stats["llm"]["fallback"] >= 1
    assert any(
        "llm_fallback(request_error_RuntimeError)" in item
        for item in broken.semantic_warnings
    )
    report_blob = json.dumps(broken.to_dict()["provenance"], ensure_ascii=False)
    assert "故障响应" not in report_blob

    monkeypatch_env = pytest.MonkeyPatch()
    try:
        monkeypatch_env.delenv("PPTFORGE_LLM_BASE_URL", raising=False)
        monkeypatch_env.delenv("PPTFORGE_LLM_MODEL", raising=False)
        monkeypatch_env.delenv("PPTFORGE_OUTLINE_LLM", raising=False)
        offline = outline_from_pptx(src, semantic_llm=True)
        assert offline.semantic_stats["llm"]["error_code"] == "llm_unavailable"
        assert offline.outline.slides[1].title == "核心发现"
        assert any("llm_unavailable" in item for item in offline.warnings)
        default_offline = outline_from_pptx(src)
        assert default_offline.semantic_stats["llm"]["enabled"] is False
        assert "99.95%" in "\n".join(_collect_strings(default_offline.outline.to_dict()))
    finally:
        monkeypatch_env.undo()


def test_long_card_value_is_trimmed_into_notes_without_data_loss(tmp_path: Path) -> None:
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    prs.core_properties.title = "容量测试"
    prs.core_properties.author = "王五"
    blank = prs.slide_layouts[6]
    cover = prs.slides.add_slide(blank)
    _add_text_lines(cover, ["容量测试"], left=0.8, top=1.4, width=9.0, height=0.9, size=36)
    content = prs.slides.add_slide(blank)
    _add_text_lines(
        content, ["长卡片页"], left=0.8, top=0.6, width=8.5, height=0.8, size=30
    )
    long_value = (
        "这是一段用于测试容量上限的完整说明文字，包含 2026 年 35% 的关键指标与 "
        "12 个业务域，并继续补充更多细节内容直到超过可见宽度预算，剩余内容必须完整保留"
        "在备注原文中。"
    )
    _add_mixed_size_lines(
        content,
        [("超长说明", 14), (long_value, 10)],
        left=0.8,
        top=1.8,
        width=8.5,
        height=2.0,
    )
    summary = prs.slides.add_slide(blank)
    _add_text_lines(
        summary, ["下一步行动"], left=0.8, top=0.6, width=8.5, height=0.8, size=30
    )
    _add_text_lines(
        summary, ["继续推进 20 个业务域"], left=0.8, top=1.8, width=8.5, height=0.8, size=20
    )
    src = tmp_path / "long_card.pptx"
    prs.save(str(src))
    result = outline_from_pptx(src)
    slide = result.outline.slides[1]
    assert slide.role in ("cards", "content")
    visible = "\n".join(_collect_strings([e.to_dict() for e in slide.elements]))
    all_strings = "\n".join(_collect_strings(slide.to_dict()))
    assert "35%" in all_strings
    assert "2026" in all_strings
    assert "12 个业务域" in all_strings
    assert long_value not in visible
    assert "…" in visible
    assert long_value in slide.notes
    assert "原文：" in slide.notes
    assert result.semantic_stats["trimmed_units"] >= 1
    assert any("trimmed_to_notes=" in warning for warning in result.semantic_warnings)
    again = outline_from_pptx(src)
    assert again.to_dict() == result.to_dict()
