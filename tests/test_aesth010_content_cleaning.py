"""AESTH-010a Part A1：清洗 / 文本宽度 / 归档基础原语单元测试（无 skip）。"""

from __future__ import annotations

import ast
import inspect
from types import SimpleNamespace

from pptforge.design.content_semantics import (
    CARD_LABEL_UNITS,
    MAX_ARCHIVE_CHARS,
    MAX_ARCHIVE_LINES,
    STAT_NOTE_UNITS,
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
    _pair_bullet_text,
    _safe_int,
    _spans_balanced,
    _split_brackets,
    _split_long_text,
    _split_top_level,
    _trim_items_budget,
    _trim_pair_budget,
    _trim_to_width,
    archive_lines_from_raw,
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


fc, fp, tp, cp = _fit_card_value, _fit_card_pairs, _trim_pair_budget, _complete_prefix
dw, LV, ec = _display_width, LabelValue, _expand_complete_units
ea, st = _extract_archive_lines, _split_top_level
fbi, ti = _fallback_bullet_items, _trim_items_budget


def test_width_budget_prefix_card_lines_and_slash_guard() -> None:
    v, t = cp("超" * 80, 26)
    assert v and t and dw(v) <= 26 and "…" not in v and len(v) + len(t) == 80
    vc, tc = cp("A" * 80, 18, char_mode=True)
    assert len(vc) <= 18 and vc and tc == "A" * 62
    ln, rs = fc("不要。不发布。", 10, 1)
    assert ln.startswith("不要") and "不发布" not in ln and "不发布" in rs and "…" not in ln
    pv, pr = cp("；；；甲乙", 4)
    assert dw(pv) <= 4 and pv and pr and pv + pr == "；；；甲乙"
    fv, fr = fc("甲乙丙；" + "丁" * 20, 10, 2)
    assert fv == "甲乙丙；丁" and "\n" not in fv and fr == "丁" * 19
    sv, sr = fc("甲" * 11 + "/；" + "乙" * 13, 26, 2)
    sl = sv.split("\n")
    assert len(sl) == 2 and sl[1] == "乙" * 13 and all(dw(x) <= 26 for x in sl)
    assert sv.replace("\n", "") + sr == "甲" * 11 + "/；" + "乙" * 13


def test_note_prefix_bullet_tails_and_archive() -> None:
    pairs = [LV("标题", "甲" * 12 + "；" + "乙" * 12 + "；尾注",
                "现在；关掉 18 个插件后仍有 400MB")]
    notes: list[str] = []
    f, tr = fp(pairs, label_limit=18, value_limit=26, max_value_lines=2, trimmed_notes=notes)
    assert tr >= 1 and f[0].note and "现在" in f[0].note and dw(f[0].note) <= 24
    assert any("400MB" in x for x in notes) and any("尾注" in x for x in notes)
    bnotes: list[str] = []
    bp, bt = tp([LV("统计", "12%", "现在；" + "说明" * 20)],
                label_limit=70, value_limit=60, trimmed_notes=bnotes)
    assert bt >= 1 and bnotes and bp[0].note.startswith("现在")
    inotes: list[str] = []
    items, it = ti(["甲" * 76 + "要点尾部标记"], trimmed_notes=inotes)
    assert it == 1 and inotes and "要点尾部标记" in inotes[0] and dw(items[0]) <= 150
    fn: list[str] = []
    fi, ov, ft = fbi([LV("长项", "乙" * 120 + "兜底尾部标记", "备注保留")], overflow_notes=fn)
    assert fi and ov == 0 and ft >= 1 and any("兜底尾部标记" in x for x in fn)
    assert any("备注保留" in x for x in [*fi, *fn])


def test_fit_card_value_overlong_fills_last_line_and_stops_prefix_order() -> None:
    v, r = fc("长项：" + "乙" * 120, 26, 1)
    assert v.startswith("长项：") and v.endswith("乙") and dw(v) <= 26 and "…" not in v
    assert v.count("乙") > 0 and v.count("乙") + r.count("乙") == 120 and set(r) <= {"乙"}
    v2, r2 = fc("甲" * 80 + "。短句。", 26, 2)
    assert "短句" not in v2 and "短句" in r2 and dw(v2) <= 26 and "…" not in v2


def test_content_symbols_prefix_conservation_and_apostrophe_split() -> None:
    v, r = fc("C++；" + "甲" * 12, 26, 2)
    assert "C++" in v and v.replace("\n", "") + r == "C++；" + "甲" * 12
    pv, pr = fc("甲乙丙；＋&·", 12, 1)
    assert pv.replace("\n", "") + pr == "甲乙丙；＋&·"
    tv, tr = _trim_to_width("甲乙；丙", 6)
    assert tv == "甲乙" and tr == "；丙" and tv + tr == "甲乙；丙"
    assert st("Don't；甲；乙", "；;") == ["Don't；", "甲；", "乙"]
    assert st("'甲；乙'；丙", "；;") == ["'甲；乙'；", "丙"]
    assert _split_long_text(" " * 400, 300) == [] and _safe_int(float("inf")) == 0
    assert len(_split_long_text("甲" * 700, 300)) == 3
    assert ec("U00xxxxxxxxx https://x.co", 100) == ["U00xxxxxxxxx https://x.co"]
    one = SimpleNamespace(label="", value="12%", note="")
    fo, to = fp([one], label_limit=18, value_limit=60, max_value_lines=2, trimmed_notes=None)
    bo, bto = tp([one], value_limit=60, trimmed_notes=None)
    assert fo == [one] and to == 0 and bo == [one] and bto == 0
    pnotes: list[str] = []
    real = LV("A", "12%", "注" * 30)
    real.label = ""
    for p in (SimpleNamespace(label="", value="12%", note="注" * 30), real):
        xfl, xtl = fp([p], label_limit=18, value_limit=60, max_value_lines=2, trimmed_notes=pnotes)
        xbl, xtb = tp([p], value_limit=60, trimmed_notes=pnotes)
        assert xfl[0].value == xbl[0].value == "12%"
        assert xtl and xtb and "12%" not in "".join(pnotes)
    assert isinstance(xfl[0], LV) and isinstance(xbl[0], LV) and real.note == "注" * 30
    ft, tc = fp([LV("A", "甲")], label_limit=1, value_limit=1,
                max_value_lines=1, trimmed_notes=None)
    fv, tv2 = fp([LV("A", "B")], label_limit=18, value_limit=60, max_value_lines=2)
    assert tc >= 1 and ft == [] and isinstance(fv[0], LV) and tv2 == 0
    qv, qr = fc("“甲。乙”丙丁戊己庚辛", 10, 1)
    sv, sr = fc("甲" * 13 + " 乙", 26, 1)
    assert qv == "“甲。乙”丙" and qr == "丁戊己庚辛"
    assert sv + sr == "甲" * 13 + " 乙" and sr == " 乙"
    from pptforge.design import content_semantics as cs
    body = ast.parse(inspect.getsource(cs)).body
    imps = [n for n in body if isinstance(n, (ast.Import, ast.ImportFrom))]
    assert not [n for n in imps if "html_template" in ast.unparse(n)]


def test_grapheme_width_quotes_markers_norm_and_budget_guards() -> None:
    assert dw("e\u0301") == 1
    family = "👨‍👩‍👧‍👦"
    assert dw(family) == 2 and dw(family * 2) == 4
    assert st('15"；甲；乙', "；;") == ['15"；', "甲；", "乙"]
    assert st("“未闭合；甲", "；;") == ["“未闭合；", "甲"]
    assert st('"甲；乙"；丙', "；;") == ['"甲；乙"；', "丙"]
    units = [
        _unit("page", 0, "• 12", size=9.0, left=11.8, top=7.1, width=0.8, height=0.26),
        _unit("chapter", 1, "· 03", size=12.0, left=0.5, top=4.2, width=0.8, height=0.3),
    ]
    cleaned = clean_slide_units(
        units, slide_index=3, profile=NoiseProfile(), slide_width=13.333, slide_height=7.5
    )
    assert cleaned.kept == [] and cleaned.skipped_counts == {"isolated_number": 1, "page_number": 1}
    assert cleaned.raw_lines == ["• 12", "· 03"]
    slides = [[_unit(f"s{i}", 0, "CONFIDENTIAL" if i % 2 == 0 else "Confidential",
                     size=9.0, left=1.0, top=7.2, width=4.0, height=0.26)] for i in range(3)]
    profile = build_noise_profile(slides, slide_width=13.333, slide_height=7.5)
    assert profile.repeated_texts == frozenset({"confidential"})
    cn = clean_slide_units(slides[1], slide_index=2, profile=profile,
                           slide_width=13.333, slide_height=7.5)
    assert cn.kept == [] and cn.skipped_counts == {"repeated_header_footer": 1}
    assert cn.raw_lines == ["Confidential"]
    assert cp("abc", 0) == ("", "abc") and fc("甲", 1, 1) == ("", "甲")
    notes: list[str] = []
    fpts, tr = fp([LV("甲", "乙")], label_limit=1, value_limit=1,
                  max_value_lines=1, trimmed_notes=notes)
    assert fpts == [] and tr >= 1 and notes
    notes2: list[str] = []
    bpts, bt = tp([LV("丙", "丁")], label_limit=1, value_limit=1, trimmed_notes=notes2)
    assert bpts == [] and bt >= 1 and notes2


def test_grapheme_flags_archive_prefix_and_pair_surviving_side() -> None:
    assert dw("🇨🇳") == 2 and dw("1️⃣") == 2 and dw("❤️") == 2 and dw("👍🏽") == 2
    archived = ea([], extra=["超" * 7000])
    assert len(archived) == 1 and archived[0].startswith("超")
    assert len(archived[0]) + 1 <= MAX_ARCHIVE_CHARS
    ap = ea(["甲" * 100 for _ in range(80)], extra=["乙" * 7000])
    assert ap and ap[0].startswith("乙") and sum(len(x) + 1 for x in ap) <= MAX_ARCHIVE_CHARS
    notes: list[str] = []
    f, tr = fp([LV("A", "甲")], label_limit=1, value_limit=1,
               max_value_lines=1, trimmed_notes=notes)
    assert f == [] and tr >= 1 and "A" in notes and "甲" in notes
    notes2: list[str] = []
    b, bt = tp([LV("A", "乙")], label_limit=1, value_limit=1, trimmed_notes=notes2)
    assert b == [] and bt >= 1 and "A" in notes2 and "乙" in notes2


def test_archive_early_exit_newline_conservation_and_constants_runtime() -> None:
    ex = ea(["raw-line"], extra=["x" * 5998, "y" * 600, "z"])
    assert isinstance(ex, tuple) and ex == ("x" * 5998,)
    assert isinstance(archive_lines_from_raw(["raw"]), tuple)
    cap = ea(["raw"], extra=["x" * 5999, "y"])
    assert isinstance(cap, tuple) and cap == ("x" * 5999,)
    assert ea(["raw"], extra=["x" * 6000]) == ("x" * 5999,)
    v, r = fc("甲\n乙", 26, 2)
    sv, sr = fc("甲  乙", 26, 2)
    ls = "甲" * 14 + "  乙" * 6
    lv, lr = fc(ls, 10, 2)
    nv, nr = fc("甲" * 13 + "\n乙", 26, 1)
    lv2, lr2 = fc("甲" * 12 + "。" + "  乙丙", 26, 2)
    assert v + r == "甲\n乙" and "\n" in v and sv + sr == "甲  乙"
    assert lv.replace("\n", "") + lr == ls
    assert nv + nr == "甲" * 13 + "\n乙"
    assert lv2.replace("\n", "") + lr2 == "甲" * 12 + "。" + "  乙丙"
    assert fc("甲", 10, 0) == ("", "甲") and CARD_LABEL_UNITS == 18 and STAT_NOTE_UNITS == 24
    ps, tr = tp([LV("A", "B", "N" * 30)], value_limit=60)
    assert tr >= 1 and ps and dw(ps[0].note) <= 24
    assert "A" in _pair_bullet_text(LV("A", "B", "N"))


def test_card_fit_contract_invariants_and_regressions() -> None:
    cases = [
        ("甲\n乙\n丙", 26, 2), ("甲\n乙\n丙", 26, 1), ("甲\n\n乙", 26, 2),
        ("甲\n  \n乙", 26, 2), ("“甲甲甲甲甲甲”", 6, 1), ("（甲甲甲甲甲甲）", 6, 1),
        ("“甲。乙”丙丁戊己庚辛", 10, 1),
        ("前“甲甲甲甲”后", 6, 1), ("“甲 乙” 后", 6, 2), ("前缀 “甲 乙” 后", 8, 2),
        ("甲" * 12 + "/" + "  乙", 25, 2), ("甲" * 12 + "/\n  乙", 25, 2),
        ("甲" * 14 + "  乙" * 6, 10, 2), ("甲" * 11 + "/；" + "乙" * 13, 26, 2),
    ]
    for text, limit, ml in cases:
        v, r = fc(text, limit, ml)
        lines = v.split("\n") if v else []
        assert len(lines) <= ml and all(dw(x) <= limit for x in lines)
        assert "…" not in v and _spans_balanced(v) and _spans_balanced(r)
        assert v + r == text or v.replace("\n", "") + r == text
    assert fc("甲\n乙\n丙", 26, 2) == ("甲\n乙", "\n丙")
    assert fc("甲\n乙\n丙", 26, 1) == ("甲", "\n乙\n丙")
    assert fc("甲\n\n乙", 26, 2) == ("甲\n", "\n乙")
    assert fc("“甲甲甲甲甲甲”", 6, 1) == ("", "“甲甲甲甲甲甲”")
    assert fc("（甲甲甲甲甲甲）", 6, 1) == ("", "（甲甲甲甲甲甲）")
    assert "".join(fc(" 甲 ", 26, 1)) == " 甲 "
    for bad, limit, ml in (
        ('15"屏幕显示效果非常出色', 10, 1), ('15"屏\n17"屏', 3, 2), ("说明（含税条款非常长", 10, 1)
    ):
        v, r = fc(bad, limit, ml)
        assert v and dw(v) <= limit and v + r == bad
    sv, sr = fc("甲" * 12 + "/" + "  乙", 25, 2)
    hsv, hsr = fc("甲" * 12 + "/\n  乙", 25, 2)
    assert sv == "甲" * 12 + "\n/  乙" and sr == ""
    assert sv.replace("\n", "") + sr == "甲" * 12 + "/  乙" and hsv + hsr == "甲" * 12 + "/\n  乙"
    assert _split_brackets("  （乙）") == ["  ", "（乙）"]
    assert _split_brackets("（甲]乙") == ["（甲]乙"]
    assert _split_brackets("【甲）乙") == ["【甲）乙"]
    assert _can_join_boundary("🇨", "🇳") and _can_join_boundary("👩", "\u200d")
    assert cp("🇨🇳🇺🇸", 2) == ("🇨🇳", "🇺🇸")
    many = " ".join(f"https://e.co/{i}" for i in range(101))
    assert ec(many, dw(many)) == [many]
    nts: list[str] = []
    items, tr = ti(["   ", "", "正常"], trimmed_notes=nts)
    assert items == ["正常"] and tr == 2 and nts == ["   "]
    fns: list[str] = []
    fb, ov, ft = fbi([], overflow_notes=fns, extra_items=["   ", "", "正常"])
    assert fb == ["正常"] and ov == 0 and ft == 2 and fns == ["   "]
