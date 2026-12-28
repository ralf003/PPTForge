"""AESTH-010a Part A1：清洗 / 文本宽度 / 归档基础原语单元测试（无 skip）。"""

from __future__ import annotations

from pptforge.design.content_semantics import (
    MAX_ARCHIVE_LINES,
    NoiseProfile,
    SemanticUnit,
    _can_join_boundary,
    _complete_prefix,
    _display_width,
    _expand_complete_units,
    _extract_archive_lines,
    _fallback_bullet_items,
    _fit_card_pairs,
    _fit_card_value,
    _spans_balanced,
    _split_brackets,
    _trim_items_budget,
    _trim_pair_budget,
    build_noise_profile,
    clean_slide_units,
)
from pptforge.design.html_template import LabelValue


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


def test_width_budget_prefix_card_lines_and_slash_guard() -> None:
    visible, tail = _complete_prefix("超" * 80, 26)
    assert visible and tail and _display_width(visible) <= 26
    assert "…" not in visible
    assert len(visible) + len(tail) == 80

    visible_char, tail_char = _complete_prefix("A" * 80, 18, char_mode=True)
    assert len(visible_char) <= 18 and visible_char and tail_char == "A" * 62

    lines, remainder = _fit_card_value("不要。不发布。", 10, 1)
    assert lines.startswith("不要")
    assert "不发布" not in lines and "不发布" in remainder
    assert "…" not in lines

    punct_visible, punct_remainder = _complete_prefix("；；；甲乙", 4)
    assert _display_width(punct_visible) <= 4
    assert punct_visible and punct_remainder
    assert punct_visible + punct_remainder == "；；；甲乙"

    fill_visible, fill_remainder = _fit_card_value("甲乙丙；" + "丁" * 20, 10, 2)
    assert fill_visible == "甲乙丙；丁"
    assert fill_remainder == "丁" * 19
    assert "\n" not in fill_visible

    slash_visible, slash_remainder = _fit_card_value(
        "甲" * 11 + "/；" + "乙" * 13, 26, 2
    )
    slash_lines = slash_visible.split("\n")
    assert len(slash_lines) == 2
    assert all(_display_width(line) <= 26 for line in slash_lines)
    assert slash_lines[1] == "乙" * 13
    assert slash_visible.replace("\n", "") + slash_remainder == "甲" * 11 + "/；" + "乙" * 13


def test_note_prefix_bullet_tails_and_archive() -> None:
    pairs = [
        LabelValue(
            label="标题",
            value="甲" * 12 + "；" + "乙" * 12 + "；尾注",
            note="现在；关掉 18 个插件后仍有 400MB",
        )
    ]
    notes: list[str] = []
    fitted, trimmed = _fit_card_pairs(
        pairs, label_limit=18, value_limit=26, max_value_lines=2, trimmed_notes=notes
    )
    assert trimmed >= 1
    assert fitted[0].note and "现在" in fitted[0].note
    assert _display_width(fitted[0].note) <= 24
    assert any("400MB" in item for item in notes)
    assert any("尾注" in item for item in notes)

    budget_notes: list[str] = []
    budget_pairs, budget_trimmed = _trim_pair_budget(
        [LabelValue(label="统计", value="12%", note="现在；" + "说明" * 20)],
        label_limit=70, value_limit=60, trimmed_notes=budget_notes,
    )
    assert budget_trimmed >= 1
    assert budget_pairs[0].note.startswith("现在")
    assert budget_notes

    item_notes: list[str] = []
    items, item_trimmed = _trim_items_budget(
        ["甲" * 76 + "要点尾部标记"], trimmed_notes=item_notes
    )
    assert item_trimmed == 1 and item_notes
    assert "要点尾部标记" in item_notes[0]
    assert _display_width(items[0]) <= 150

    fallback_notes: list[str] = []
    fallback_items, overflow, fallback_trimmed = _fallback_bullet_items(
        [LabelValue(label="长项", value="乙" * 120 + "兜底尾部标记", note="备注保留")],
        overflow_notes=fallback_notes,
    )
    assert fallback_items and overflow == 0 and fallback_trimmed >= 1
    assert any("兜底尾部标记" in note for note in fallback_notes)
    assert any("备注保留" in text for text in [*fallback_items, *fallback_notes])


def test_fit_card_value_overlong_fills_last_line_and_stops_prefix_order() -> None:
    visible, remainder = _fit_card_value("长项：" + "乙" * 120, 26, 1)
    assert visible.startswith("长项：")
    assert visible.endswith("乙")
    assert _display_width(visible) <= 26
    assert "…" not in visible
    assert visible.count("乙") > 0
    assert visible.count("乙") + remainder.count("乙") == 120
    assert set(remainder) <= {"乙"}

    visible2, remainder2 = _fit_card_value("甲" * 80 + "。短句。", 26, 2)
    assert "短句" not in visible2
    assert "短句" in remainder2
    assert _display_width(visible2) <= 26
    assert "…" not in visible2


def test_content_symbols_prefix_conservation_and_apostrophe_split() -> None:
    from pptforge.design.content_semantics import _split_top_level, _trim_to_width

    visible, remainder = _fit_card_value("C++；" + "甲" * 12, 26, 2)
    assert "C++" in visible
    assert visible.replace("\n", "") + remainder == "C++；" + "甲" * 12

    plus_visible, plus_remainder = _fit_card_value("甲乙丙；＋&·", 12, 1)
    assert plus_visible.replace("\n", "") + plus_remainder == "甲乙丙；＋&·"

    trimmed_visible, trimmed_remainder = _trim_to_width("甲乙；丙", 6)
    assert trimmed_visible == "甲乙"
    assert trimmed_visible + trimmed_remainder == "甲乙；丙"
    assert trimmed_remainder == "；丙"

    pieces = _split_top_level("Don't；甲；乙", "；;")
    assert pieces == ["Don't；", "甲；", "乙"]
    assert _split_top_level("'甲；乙'；丙", "；;") == ["'甲；乙'；", "丙"]

    from pptforge.design.content_semantics import _safe_int, _split_long_text

    assert _split_long_text(" " * 400, 300) == []
    assert _safe_int(float("inf")) == 0
    assert len(_split_long_text("甲" * 700, 300)) == 3
    from pptforge.design.content_semantics import _expand_complete_units

    literal_placeholder = "U00xxxxxxxxx https://x.co"
    assert _expand_complete_units(literal_placeholder, 100) == [literal_placeholder]

    from types import SimpleNamespace

    one_sided = SimpleNamespace(label="", value="12%", note="")
    fitted_one, trimmed_one = _fit_card_pairs(
        [one_sided], label_limit=18, value_limit=60, max_value_lines=2, trimmed_notes=None
    )
    assert fitted_one == [one_sided] and trimmed_one == 0
    budget_one, budget_trimmed_one = _trim_pair_budget(
        [one_sided], value_limit=60, trimmed_notes=None
    )
    assert budget_one == [one_sided] and budget_trimmed_one == 0
    pair_notes: list[str] = []
    real_one = LabelValue(label="A", value="12%", note="注" * 30)
    real_one.label = ""
    for one_long in (SimpleNamespace(label="", value="12%", note="注" * 30), real_one):
        fitted_long, trimmed_long = _fit_card_pairs(
            [one_long], label_limit=18, value_limit=60, max_value_lines=2, trimmed_notes=pair_notes
        )
        budget_long, budget_trimmed_long = _trim_pair_budget(
            [one_long], value_limit=60, trimmed_notes=pair_notes
        )
        assert fitted_long[0].value == budget_long[0].value == "12%"
        assert trimmed_long and budget_trimmed_long and "12%" not in "".join(pair_notes)
    assert isinstance(fitted_long[0], LabelValue) and isinstance(budget_long[0], LabelValue)
    assert real_one.note == "注" * 30
    fitted_trimmed, trimmed_count = _fit_card_pairs(
        [LabelValue(label="A", value="甲")], label_limit=1, value_limit=1, max_value_lines=1,
        trimmed_notes=None,
    )
    assert trimmed_count >= 1 and fitted_trimmed == []
    fitted_valid, trimmed_valid = _fit_card_pairs(
        [LabelValue(label="A", value="B")], label_limit=18, value_limit=60, max_value_lines=2
    )
    assert isinstance(fitted_valid[0], LabelValue) and trimmed_valid == 0
    quoted_visible, quoted_remainder = _fit_card_value("“甲。乙”丙丁戊己庚辛", 10, 1)
    assert "“甲。乙”" in quoted_visible
    assert quoted_visible.count("“") == quoted_visible.count("”") == 1
    assert "”" not in quoted_remainder
    assert quoted_visible + quoted_remainder == "“甲。乙”丙丁戊己庚辛"
    space_visible, space_remainder = _fit_card_value("甲" * 13 + " 乙", 26, 1)
    assert space_visible + space_remainder == "甲" * 13 + " 乙"
    assert space_remainder == " 乙"

    import ast
    import inspect

    from pptforge.design import content_semantics as cs

    tree = ast.parse(inspect.getsource(cs))
    top_imports = [
        node
        for node in tree.body
        if isinstance(node, (ast.Import, ast.ImportFrom))
        and "html_template" in ast.unparse(node)
    ]
    assert top_imports == []


def test_grapheme_width_quotes_markers_norm_and_budget_guards() -> None:
    from pptforge.design.content_semantics import _split_top_level

    assert _display_width("e\u0301") == 1
    family = "👨‍👩‍👧‍👦"
    assert _display_width(family) == 2
    assert _display_width(family * 2) == 4
    assert _display_width("👍🏽") == 2

    assert _split_top_level('15"；甲；乙', "；;") == ['15"；', "甲；", "乙"]
    assert _split_top_level("“未闭合；甲", "；;") == ["“未闭合；", "甲"]
    assert _split_top_level('"甲；乙"；丙', "；;") == ['"甲；乙"；', "丙"]

    units = [
        _unit("page", 0, "• 12", size=9.0, left=11.8, top=7.1, width=0.8, height=0.26),
        _unit("chapter", 1, "· 03", size=12.0, left=0.5, top=4.2, width=0.8, height=0.3),
    ]
    cleaned = clean_slide_units(
        units,
        slide_index=3,
        profile=NoiseProfile(),
        slide_width=13.333,
        slide_height=7.5,
    )
    assert cleaned.kept == []
    assert cleaned.skipped_counts == {"isolated_number": 1, "page_number": 1}
    assert cleaned.raw_lines == ["• 12", "· 03"]

    slides = []
    for index in range(3):
        slides.append(
            [
                _unit(
                    f"s{index}",
                    0,
                    "CONFIDENTIAL" if index % 2 == 0 else "Confidential",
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
    cleaned_norm = clean_slide_units(
        slides[1],
        slide_index=2,
        profile=profile,
        slide_width=13.333,
        slide_height=7.5,
    )
    assert cleaned_norm.kept == []
    assert cleaned_norm.skipped_counts == {"repeated_header_footer": 1}
    assert cleaned_norm.raw_lines == ["Confidential"]

    assert _complete_prefix("abc", 0) == ("", "abc")
    assert _fit_card_value("甲", 1, 1) == ("", "甲")
    notes: list[str] = []
    fitted_pairs, trimmed_pairs = _fit_card_pairs(
        [LabelValue(label="甲", value="乙")], label_limit=1, value_limit=1,
        max_value_lines=1, trimmed_notes=notes,
    )
    assert fitted_pairs == [] and trimmed_pairs >= 1 and notes
    notes2: list[str] = []
    budget_pairs, trimmed_budget = _trim_pair_budget(
        [LabelValue(label="丙", value="丁")],
        label_limit=1,
        value_limit=1,
        trimmed_notes=notes2,
    )
    assert budget_pairs == [] and trimmed_budget >= 1 and notes2


def test_grapheme_flags_archive_prefix_and_pair_surviving_side() -> None:
    from pptforge.design.content_semantics import MAX_ARCHIVE_CHARS

    assert _display_width("🇨🇳") == 2
    assert _display_width("1️⃣") == 2
    assert _display_width("❤️") == 2
    assert _display_width("👍🏽") == 2
    assert _display_width("e\u0301") == 1

    archived = _extract_archive_lines([], extra=["超" * 7000])
    assert len(archived) == 1
    assert archived[0].startswith("超")
    assert len(archived[0]) + 1 <= MAX_ARCHIVE_CHARS

    archived_priority = _extract_archive_lines(
        ["甲" * 100 for _ in range(80)], extra=["乙" * 7000]
    )
    assert archived_priority
    assert archived_priority[0].startswith("乙")
    assert sum(len(line) + 1 for line in archived_priority) <= MAX_ARCHIVE_CHARS

    notes: list[str] = []
    fitted, trimmed = _fit_card_pairs(
        [LabelValue(label="A", value="甲")],
        label_limit=1,
        value_limit=1,
        max_value_lines=1,
        trimmed_notes=notes,
    )
    assert fitted == [] and trimmed >= 1
    assert "A" in notes and "甲" in notes

    notes2: list[str] = []
    budget_pairs, trimmed_budget = _trim_pair_budget(
        [LabelValue(label="A", value="乙")],
        label_limit=1,
        value_limit=1,
        trimmed_notes=notes2,
    )
    assert budget_pairs == [] and trimmed_budget >= 1
    assert "A" in notes2 and "乙" in notes2


def test_archive_early_exit_newline_conservation_and_constants_runtime() -> None:
    from pptforge.design.content_semantics import (
        CARD_LABEL_UNITS,
        STAT_NOTE_UNITS,
        _fit_card_value,
        _pair_bullet_text,
        _trim_pair_budget,
        archive_lines_from_raw,
    )

    exhausted = _extract_archive_lines(
        ["raw-line"], extra=["x" * 5998, "y" * 600, "z"]
    )
    assert isinstance(exhausted, tuple)
    assert isinstance(archive_lines_from_raw(["raw"]), tuple)
    assert exhausted == ("x" * 5998,)
    capped = _extract_archive_lines(["raw"], extra=["x" * 5999, "y"])
    assert isinstance(capped, tuple) and capped == ("x" * 5999,)
    assert _extract_archive_lines(["raw"], extra=["x" * 6000]) == ("x" * 5999,)

    visible, remainder = _fit_card_value("甲\n乙", 26, 2)
    assert visible + remainder == "甲\n乙"
    assert "\n" in visible
    spaces_visible, spaces_remainder = _fit_card_value("甲  乙", 26, 2)
    assert spaces_visible + spaces_remainder == "甲  乙"
    long_spaces = "甲" * 14 + "  乙" * 6
    lines_visible, lines_remainder = _fit_card_value(long_spaces, 10, 2)
    assert lines_visible.replace("\n", "") + lines_remainder == long_spaces
    newline_visible, newline_remainder = _fit_card_value("甲" * 13 + "\n乙", 26, 1)
    assert newline_visible + newline_remainder == "甲" * 13 + "\n乙"
    lead_visible, lead_remainder = _fit_card_value("甲" * 12 + "。" + "  乙丙", 26, 2)
    assert lead_visible.replace("\n", "") + lead_remainder == "甲" * 12 + "。" + "  乙丙"
    assert _fit_card_value("甲", 10, 0) == ("", "甲")

    assert CARD_LABEL_UNITS == 18
    assert STAT_NOTE_UNITS == 24
    pairs, trimmed = _trim_pair_budget(
        [LabelValue(label="A", value="B", note="N" * 30)], value_limit=60
    )
    assert trimmed >= 1 and pairs and _display_width(pairs[0].note) <= 24
    assert "A" in _pair_bullet_text(LabelValue(label="A", value="B", note="N"))


def test_card_fit_contract_invariants_and_regressions() -> None:
    cases = [
        ("甲\n乙\n丙", 26, 2),
        ("甲\n乙\n丙", 26, 1),
        ("甲\n\n乙", 26, 2),
        ("甲\n  \n乙", 26, 2),
        ("“甲甲甲甲甲甲”", 6, 1),
        ("（甲甲甲甲甲甲）", 6, 1),
        ("前“甲甲甲甲”后", 6, 1),
        ("“甲 乙” 后", 6, 2),
        ("前缀 “甲 乙” 后", 8, 2),
        ("甲" * 12 + "/" + "  乙", 25, 2),
        ("甲" * 12 + "/\n  乙", 25, 2),
        ("甲" * 14 + "  乙" * 6, 10, 2),
        ("甲" * 11 + "/；" + "乙" * 13, 26, 2),
        ("“甲。乙”丙丁戊己庚辛", 10, 1),
    ]
    for text, limit, max_lines in cases:
        visible, remainder = _fit_card_value(text, limit, max_lines)
        rendered = visible.split("\n") if visible else []
        assert len(rendered) <= max_lines
        assert all(_display_width(line) <= limit for line in rendered)
        assert "…" not in visible
        assert visible + remainder == text or visible.replace("\n", "") + remainder == text
        assert _spans_balanced(visible) and _spans_balanced(remainder)
    assert _fit_card_value("甲\n乙\n丙", 26, 2) == ("甲\n乙", "\n丙")
    assert _fit_card_value("甲\n乙\n丙", 26, 1) == ("甲", "\n乙\n丙")
    assert _fit_card_value("甲\n\n乙", 26, 2) == ("甲\n", "\n乙")
    assert _fit_card_value("“甲甲甲甲甲甲”", 6, 1) == ("", "“甲甲甲甲甲甲”")
    assert _fit_card_value("（甲甲甲甲甲甲）", 6, 1) == ("", "（甲甲甲甲甲甲）")
    assert "".join(_fit_card_value(" 甲 ", 26, 1)) == " 甲 "
    for bad, limit, ml in (
        ('15"屏幕显示效果非常出色', 10, 1),
        ('15"屏\n17"屏', 3, 2),
        ("说明（含税条款非常长", 10, 1),
    ):
        v, r = _fit_card_value(bad, limit, ml)
        assert v and _display_width(v) <= limit and v + r == bad
    slash_visible, slash_remainder = _fit_card_value("甲" * 12 + "/" + "  乙", 25, 2)
    assert slash_visible == "甲" * 12 + "\n/  乙" and slash_remainder == ""
    assert slash_visible.replace("\n", "") + slash_remainder == "甲" * 12 + "/  乙"
    hard_slash, hard_tail = _fit_card_value("甲" * 12 + "/\n  乙", 25, 2)
    assert hard_slash + hard_tail == "甲" * 12 + "/\n  乙"
    assert _split_brackets("  （乙）") == ["  ", "（乙）"]
    assert _split_brackets("（甲]乙") == ["（甲]乙"]
    assert _split_brackets("【甲）乙") == ["【甲）乙"]
    assert _can_join_boundary("🇨", "🇳") and _can_join_boundary("👩", "\u200d")
    assert _complete_prefix("🇨🇳🇺🇸", 2) == ("🇨🇳", "🇺🇸")
    urls = [f"https://e.co/{index}" for index in range(101)]
    many = " ".join(urls)
    assert _expand_complete_units(many, _display_width(many)) == [many]
    notes: list[str] = []
    items, trimmed = _trim_items_budget(["   ", "", "正常"], trimmed_notes=notes)
    assert items == ["正常"] and trimmed == 2 and notes == ["   "]
    fallback_notes: list[str] = []
    fallback, overflow, fallback_trimmed = _fallback_bullet_items(
        [], overflow_notes=fallback_notes, extra_items=["   ", "", "正常"]
    )
    assert fallback == ["正常"] and overflow == 0 and fallback_trimmed == 2
    assert fallback_notes == ["   "]
