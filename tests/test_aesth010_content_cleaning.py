"""AESTH-010a Part A1：清洗 / 文本宽度 / 归档基础原语单元测试（无 skip）。"""

from __future__ import annotations

from pptforge.design.content_semantics import (
    MAX_ARCHIVE_LINES,
    NoiseProfile,
    SemanticUnit,
    _display_width,
    _extract_archive_lines,
    build_noise_profile,
    clean_slide_units,
)


def _unit(
    eid: str,
    order: int,
    text: str,
    *,
    size: float = 10.0,
    left: float = 1.0,
    top: float = 3.0,
    width: float = 3.0,
    height: float = 0.3,
    paragraph_index: int = 0,
) -> SemanticUnit:
    return SemanticUnit(
        eid,
        "text",
        order,
        paragraph_index,
        text,
        size,
        left,
        top,
        width,
        height,
    )


def test_edge_band_noise_profile_and_archive() -> None:
    slides = []
    for slide_index in (1, 2, 3):
        slides.append(
            [
                _unit(f"p{slide_index}:s0", 0, "重复小字正文", top=3.0),
                _unit(
                    f"p{slide_index}:s1",
                    1,
                    "重复正文段落",
                    top=0.8,
                    height=5.0,
                    size=12.0,
                    width=6.0,
                ),
                _unit(
                    f"p{slide_index}:s2",
                    2,
                    "页脚固定文案",
                    top=7.2,
                    height=0.26,
                    size=9.0,
                ),
                _unit(
                    f"p{slide_index}:s3",
                    3,
                    "现在",
                    top=1.4,
                    height=0.5,
                    size=11.0,
                    left=2.0,
                ),
                _unit(
                    f"p{slide_index}:s4",
                    4,
                    "页脚固定文案",
                    top=1.4,
                    height=0.5,
                    size=11.0,
                    left=6.0,
                ),
            ]
        )
    profile = build_noise_profile(slides, slide_width=13.333, slide_height=7.5)
    assert profile.repeated_texts == frozenset({"页脚固定文案"})
    assert "重复正文段落" not in profile.repeated_texts

    cleaned = clean_slide_units(
        slides[0],
        slide_index=1,
        profile=profile,
        slide_width=13.333,
        slide_height=7.5,
    )
    kept = [unit.text for unit in cleaned.kept]
    assert "重复小字正文" in kept
    assert "重复正文段落" in kept
    assert "现在" in kept
    assert "页脚固定文案" in kept  # non-edge duplicate kept
    assert cleaned.skipped_counts == {"repeated_header_footer": 1}
    assert cleaned.raw_lines == ["页脚固定文案"]
    assert "重复正文段落" not in cleaned.raw_lines
    assert "现在" not in cleaned.raw_lines


def test_shape_local_dedupe_and_numeric_kpi_rules() -> None:
    units = [
        _unit("s1", 0, "指标", size=14.0, top=1.0, height=0.5),
        _unit("s1", 1, "指标", size=14.0, top=1.0, height=0.5, paragraph_index=1),
        _unit("s2", 2, "指标", size=14.0, left=5.0, top=1.0, height=0.5),
        _unit("kpi8", 3, "8", size=12.0, left=6.0, top=4.2, width=0.5, height=0.3),
        _unit("ratio", 4, "12/14", size=12.0, left=7.0, top=4.2, width=1.0, height=0.3),
        _unit("pagekpi", 5, "2", size=12.0, left=8.0, top=4.0, width=0.5, height=0.5),
        _unit("edgekpi", 6, "36", size=12.0, left=9.0, top=6.3, width=0.8, height=1.0),
        _unit("pagenum", 7, "2", size=9.0, left=11.8, top=7.1, width=0.6, height=0.26),
        _unit("frac", 8, "2/14", size=9.0, left=11.8, top=7.1, width=0.6, height=0.26),
        _unit("chapter", 9, "03", size=14.0, left=0.3, top=4.2, width=0.5, height=0.4),
        _unit("pagenum45", 10, "45", size=9.0, left=11.8, top=7.1, width=0.6, height=0.26),
        _unit("mid45", 11, "45", size=12.0, left=4.0, top=4.2, width=0.6, height=0.3),
    ]
    cleaned = clean_slide_units(
        units,
        slide_index=2,
        profile=NoiseProfile(),
        slide_width=13.333,
        slide_height=7.5,
    )
    kept = [unit.text for unit in cleaned.kept]
    assert kept.count("指标") == 2
    assert {"8", "12/14", "2", "36"} <= set(kept)
    assert kept.count("2") == 1
    assert "2/14" not in kept
    assert "03" not in kept
    assert cleaned.duplicate_count == 1
    assert cleaned.skipped_counts == {"isolated_number": 1, "page_number": 3}
    assert "45" in kept
    for expected in ("2", "2/14", "03", "45"):
        assert expected in cleaned.raw_lines
    assert cleaned.raw_lines.count("45") == 1


def test_archive_extra_priority_line_and_char_budgets() -> None:
    raw_lines = [f"原始行{i:03d}" for i in range(130)]
    archived = _extract_archive_lines(raw_lines, extra=["尾部归档标记"])
    assert len(archived) <= MAX_ARCHIVE_LINES
    assert "尾部归档标记" in archived
    assert "原始行000" in archived

    long_raw = ["甲" * 250 + f"{i:02d}" for i in range(40)]
    archived_chars = _extract_archive_lines(long_raw, extra=["字符预算尾部标记"])
    assert "字符预算尾部标记" in archived_chars
    assert sum(len(line) + 1 for line in archived_chars) <= 6000


def test_split_long_text_keeps_grapheme_clusters() -> None:
    from pptforge.design.content_semantics import _split_long_text

    family = "👨‍👩‍👧‍👦"
    pieces = _split_long_text(family * 2, 8)
    assert len(pieces) == 2
    assert "".join(pieces) == family * 2
    assert all(piece == family for piece in pieces)

    combining = "e\u0301" * 5
    pieces2 = _split_long_text(combining, 3)
    assert "".join(pieces2) == combining
    assert all(piece.count("e") == piece.count("\u0301") for piece in pieces2)
    assert all(not piece.startswith("\u0301") for piece in pieces2)


def test_marker_norm_narrative_dash_noise_immutation_and_warning_safety() -> None:
    from pptforge.design.content_semantics import (
        _semantic_warning_lines,
        _strip_list_markers,
    )

    slides = []
    for index in range(3):
        slides.append(
            [
                _unit(
                    f"s{index}",
                    0,
                    "• Confidential" if index % 2 == 0 else "· CONFIDENTIAL",
                    size=9.0,
                    left=1.0,
                    top=7.2,
                    width=4.0,
                    height=0.26,
                )
            ]
        )
    profile = build_noise_profile(slides, slide_width=13.333, slide_height=7.5)
    assert profile.repeated_texts == frozenset({"confidential"})
    assert profile.repeated_counts["confidential"] == 3
    try:
        profile.repeated_counts["x"] = 1
        raise AssertionError("repeated_counts must be immutable")
    except TypeError:
        pass
    cleaned = clean_slide_units(
        slides[0],
        slide_index=1,
        profile=profile,
        slide_width=13.333,
        slide_height=7.5,
    )
    assert cleaned.kept == []
    assert cleaned.skipped_counts == {"repeated_header_footer": 1}
    assert cleaned.raw_lines == ["• Confidential"]

    assert _strip_list_markers("— 2024 年度目标") == ("— 2024 年度目标", False)
    assert _strip_list_markers("— 40% 增长") == ("— 40% 增长", False)
    assert _strip_list_markers("- 40% 增长") == ("- 40% 增长", False)
    assert _strip_list_markers("- 枚举项") == ("枚举项", True)
    dash_units = [
        _unit("d1", 0, "— 2024 年度目标", top=2.0, left=1.0),
        _unit("d2", 1, "— 40% 增长", top=2.5, left=1.0),
    ]
    dash_cleaned = clean_slide_units(
        dash_units,
        slide_index=1,
        profile=NoiseProfile(),
        slide_width=13.333,
        slide_height=7.5,
    )
    assert [unit.text for unit in dash_cleaned.kept] == ["— 2024 年度目标", "— 40% 增长"]
    assert all(not unit.bullet_marked for unit in dash_cleaned.kept)

    warnings = _semantic_warning_lines(
        7,
        {
            "skipped": {"bad\ncode]": "2", "x]": "oops", "page_number": "1"},
            "duplicate_units": "oops",
        },
    )
    assert len(warnings) == 1
    assert "\n" not in warnings[0]
    assert "bad_code_=2" in warnings[0]
    assert "page_number=1" in warnings[0]
    assert "P7" in warnings[0]
    assert _semantic_warning_lines("oops", {"duplicate_units": "2"}) == [
        "P0: duplicate_units=2"
    ]


def test_keycap_grapheme_newline_width_and_prefix_conservation() -> None:
    from pptforge.design.content_semantics import (
        _bounded_grapheme_prefix,
        _split_long_text,
        _trim_to_width,
    )

    keycap = "1\ufe0f\u20e3"
    chunks = _split_long_text(keycap * 3, 2)
    assert len(chunks) == 3
    assert all(chunk == keycap for chunk in chunks)
    assert all(not chunk.startswith("\u20e3") for chunk in chunks)
    bounded, tail = _bounded_grapheme_prefix(keycap + "x", 2, char_mode=True)
    assert bounded == keycap
    assert tail == "x"

    full = _trim_to_width("a\nb\nc\nd", 24)
    assert full == ("a\nb\nc\nd", "")
    visible, remainder = _trim_to_width("a\nb\nc\nd", 5)
    assert visible + remainder == "a\nb\nc\nd"
    assert "\n" in remainder

    long_visible, long_remainder = _trim_to_width("甲乙\n丙丁\n戊己", 8)
    assert long_visible + long_remainder == "甲乙\n丙丁\n戊己"
    assert _display_width("a\nb") == _display_width("a") + 2 + _display_width("b")
