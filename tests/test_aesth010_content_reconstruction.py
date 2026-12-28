"""AESTH-010a Part B1：确定性内容重建核心单元测试（无 skip，纯离线）。"""

from __future__ import annotations

import json
from typing import Any

import pytest

from pptforge.design import content_semantics as cs
from pptforge.design.content_semantics import SemanticUnit
from pptforge.design.errors import DesignValidationError
from pptforge.design.html_template import LabelValue


def _strings(value: Any) -> list[str]:
    if isinstance(value, str):
        return [value]
    if isinstance(value, dict):
        return [text for item in value.values() for text in _strings(item)]
    if isinstance(value, (list, tuple)):
        return [text for item in value for text in _strings(item)]
    return []


def _visible(elements: Any) -> str:
    return "\n".join(_strings([element.to_dict() for element in elements]))


def _u(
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
    return SemanticUnit(eid, "autoshape", order, idx, text, size, left, top, width, height)


def _reconstruct(units: list[SemanticUnit], *, raw_lines: tuple[str, ...] = ()) -> cs.SemanticSlide:
    return cs.reconstruct_slide_body(
        units,
        slide_index=1,
        slide_width=13.333,
        slide_height=7.5,
        title="页面标题",
        kicker="",
        raw_lines=raw_lines,
    )


def test_heading_applies_to_multi_paragraph_plain_and_preserves_stat_label() -> None:
    plain_units = [
        _u("head1", 0, 0, "章节标题", 12, 1.0, width=3.0, height=0.3),
        _u("body1", 1, 0, "第一段正文内容。", 12, 1.75),
        _u("body1", 2, 1, "第二段正文内容。", 12, 2.25),
    ]
    plain_result = _reconstruct(plain_units)
    assert plain_result.elements
    plain_text = _visible(plain_result.elements)
    assert "章节标题" in plain_text
    assert "第一段正文内容" in plain_text
    assert "第二段正文内容" in plain_text

    stat_units = [
        _u("head2", 0, 0, "补充标题", 12, 1.0, width=3.0, height=0.3),
        _u("stat1", 1, 0, "现在", 11, 1.75, height=0.5),
        _u("stat1", 2, 1, "424 MB", 32, 2.35, width=3.0, height=0.6),
        _u("stat1", 3, 2, "关掉 18 个插件", 10, 3.05),
        _u("stat2", 4, 0, "拆开之后", 11, 1.75, left=5.5, height=0.5),
        _u("stat2", 5, 1, "3.5 MB", 32, 2.35, left=5.5, width=3.0, height=0.6),
        _u("stat2", 6, 2, "带服务 8.6MB", 10, 3.05, left=5.5),
    ]
    stat_result = _reconstruct(stat_units)
    stat_element = next(element for element in stat_result.elements if element.kind == "stat")
    first = stat_element.pairs[0]
    assert first.label == "补充标题"
    assert "现在" in first.note
    assert "关掉 18 个插件" in first.note
    assert cs._apply_heading(cs._Atom(kind="plain", items=()), "H") is False


def test_stat_and_timeline_validation_failures_fall_back_to_bullets(
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    def stat_unit(
        element_id: str, order: int, index: int, text: str, size: float, top: float, left: float
    ) -> SemanticUnit:
        return SemanticUnit(element_id, "autoshape", order, index, text, size, left, top, 4.0, 0.7)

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
        timeline_units.append(stat_unit(f"t{idx}", order, 0, date, 13, 1.5, 0.5 + idx * 2.6))
        order += 1
        timeline_units.append(stat_unit(f"t{idx}", order, 1, phase, 15, 1.5, 0.5 + idx * 2.6))
        order += 1

    original = cs._new_slide_element

    def raising_slide_element(*args: Any, **kwargs: Any) -> Any:
        if kwargs.get("kind") in ("stat", "timeline"):
            raise DesignValidationError("forced layout rejection", field="elements")
        return original(*args, **kwargs)

    monkeypatch.setattr(cs, "_new_slide_element", raising_slide_element)

    stat_result = _reconstruct(stat_units)
    assert stat_result.elements and stat_result.elements[0].kind == "bullets"
    assert stat_result.role_hint == "key-points"
    stat_text = _visible(stat_result.elements)
    assert "424 MB" in stat_text and "3.5 MB" in stat_text
    assert "为什么调不动" in stat_text and "启动即加载太多" in stat_text

    timeline_result = _reconstruct(timeline_units)
    assert timeline_result.elements and timeline_result.elements[0].kind == "bullets"
    assert timeline_result.role_hint == "key-points"
    timeline_text = _visible(timeline_result.elements)
    assert "2027 Q1" in timeline_text and "2027 Q3" in timeline_text
    assert "建底座" in timeline_text


def test_mixed_fallback_preserves_notes_and_forces_archive() -> None:
    units = [
        _u("stat", 0, 0, "现在", 11, 1.4, left=0.5, width=4.0, height=0.5),
        _u("stat", 1, 1, "424 MB", 32, 2.0, left=0.5, width=4.0, height=0.7),
        _u("stat", 2, 2, "关掉 18 个插件", 10, 2.7, left=0.5, width=4.0, height=0.4),
        _u("card", 3, 0, "方案", 14, 1.4, left=5.0, width=4.0, height=0.5),
        _u("card", 4, 1, "只改配置", 10, 1.9, left=5.0, width=4.0, height=0.4),
    ]
    result = _reconstruct(
        units,
        raw_lines=("现在", "424 MB", "关掉 18 个插件", "方案", "只改配置"),
    )
    assert result.elements and result.elements[0].kind == "bullets"
    assert "关掉 18 个插件" in _visible(result.elements)
    assert result.needs_archive is True
    assert "关掉 18 个插件" in result.archive_lines

    items, overflow, trimmed = cs._fallback_bullet_items(
        [LabelValue(label="指标", value="12%", note="备注保留")],
        overflow_notes=[],
    )
    assert overflow == 0 and trimmed == 0
    assert any("备注保留" in item for item in items)


def test_nested_containment_never_drops_inner_content() -> None:
    def shape(
        eid: str, order: int, text: str, left: float, top: float, width: float, height: float
    ) -> SemanticUnit:
        return SemanticUnit(eid, "autoshape", order, 0, text, 12, left, top, width, height)

    units = [
        shape("outerA", 0, "大容器", 0.0, 0.0, 6.0, 4.0),
        shape("middleB", 1, "中间容器", 4.0, 1.0, 4.0, 2.0),
        shape("leafC", 2, "最内层内容", 7.0, 1.5, 1.5, 1.0),
    ]
    rendered = _visible(_reconstruct(units).elements)
    assert "大容器" in rendered and "中间容器" in rendered and "最内层内容" in rendered


def test_cards_split_over_capacity_caps_pairs_and_archives_overflow() -> None:
    units: list[SemanticUnit] = []
    order = 0
    for index in range(6):
        row, col = divmod(index, 3)
        left, top = 0.5 + col * 4.2, 1.5 + row * 2.0
        long_value = "甲" * 305 + f"溢出标记{index}"
        units.append(
            SemanticUnit(
                f"card{index}", "autoshape", order, 0, f"卡片{index}", 14, left, top, 3.8, 1.5
            )
        )
        order += 1
        units.append(
            SemanticUnit(
                f"card{index}", "autoshape", order, 1, long_value, 10, left, top, 3.8, 1.5
            )
        )
        order += 1
    result = _reconstruct(units)
    assert result.elements and result.elements[0].kind == "cards"
    assert len(result.elements[0].pairs) <= 6
    assert result.stats["overflow_units"] >= 1
    assert any("溢出标记" in line for line in result.archive_lines)


def test_stacked_headings_are_not_consumed_as_targets() -> None:
    def u(
        eid: str, order: int, idx: int, text: str, top: float, height: float = 0.3
    ) -> SemanticUnit:
        return SemanticUnit(eid, "text", order, idx, text, 12, 1.0, top, 4.0, height)

    units = [
        u("h1", 0, 0, "主标题", 1.0),
        u("h2", 1, 0, "副标题", 1.45),
        u("body", 2, 0, "正文第一段。", 1.95, height=0.6),
        u("body", 3, 1, "正文第二段。", 2.35, height=0.6),
    ]
    rendered = _visible(_reconstruct(units).elements)
    assert rendered.count("主标题") == 1
    assert rendered.count("副标题") == 1
    assert rendered.count("正文第一段") == 1
    assert rendered.count("正文第二段") == 1


def test_stat_note_over_budget_keeps_visible_prefix_and_archives_tail() -> None:
    def u(
        eid: str, order: int, idx: int, text: str, size: float, top: float, left: float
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
    result = _reconstruct(units)
    stat_element = next(element for element in result.elements if element.kind == "stat")
    first = stat_element.pairs[0]
    assert first.label == "补充标题"
    assert first.note and "现在" in first.note
    assert cs._display_width(first.note) <= cs.STAT_NOTE_UNITS
    assert result.needs_archive is True
    assert any("400MB" in line for line in result.archive_lines)


def test_bullet_callout_stat_context_tails_are_archived() -> None:
    tails: list[str] = []
    items, trimmed = cs._trim_items_budget(["甲" * 76 + "要点尾部标记"], trimmed_notes=tails)
    assert trimmed == 1
    assert tails and "要点尾部标记" in tails[0]
    assert items and cs._display_width(items[0]) <= cs._bullet_limit(1)

    notes: list[str] = []
    fallback_items, overflow, trimmed_fb = cs._fallback_bullet_items(
        [LabelValue(label="长项", value="乙" * 120 + "兜底尾部标记")],
        overflow_notes=notes,
    )
    assert fallback_items and trimmed_fb >= 1 and overflow == 0
    assert any("兜底尾部标记" in note for note in notes)

    plain_result = _reconstruct(
        [SemanticUnit("body", "text", 0, 0, "甲" * 76 + "要点尾部标记", 20, 1.0, 1.5, 8.0, 1.0)]
    )
    assert "要点尾部标记" not in _visible(plain_result.elements)
    assert any("要点尾部标记" in line for line in plain_result.archive_lines)
    assert plain_result.stats["trimmed_units"] >= 1
    assert plain_result.stats["overflow_units"] >= 1

    callout_result = _reconstruct(
        [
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
    )
    callout_visible = json.dumps(
        [element.to_dict() for element in callout_result.elements], ensure_ascii=False
    )
    assert "结论尾部标记" not in callout_visible
    assert any("结论尾部标记" in line for line in callout_result.archive_lines)
    assert callout_result.stats["trimmed_units"] >= 1
    assert callout_result.stats["overflow_units"] >= 1

    stat_result = _reconstruct(
        [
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
    )
    stat_visible = json.dumps(
        [element.to_dict() for element in stat_result.elements], ensure_ascii=False
    )
    assert "上下文尾部标记" not in stat_visible
    assert any("上下文尾部标记" in line for line in stat_result.archive_lines)
    assert stat_result.stats["trimmed_units"] >= 1
    assert stat_result.stats["overflow_units"] >= 1


def test_mixed_fallback_and_containment_row_merge_preserve_notes() -> None:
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

    mixed_result = _reconstruct(
        [
            _u("stat", 0, 0, "现在", 11, 1.4, width=4.0, height=0.5),
            _u("stat", 1, 1, "424 MB", 32, 2.0, width=3.0, height=0.6),
            _u("stat", 2, 2, "统计备注标记", 10, 2.7, height=0.4),
            _u("card", 3, 0, "方案", 14, 1.4, left=6.0, height=0.4),
            _u("card", 4, 1, "只改配置", 10, 1.9, left=6.0, height=0.4),
            _u("plain", 5, 0, "普通正文内容", 12, 4.0, height=0.4),
        ]
    )
    assert "统计备注标记" in _visible(mixed_result.elements)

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
    grouped = cs._apply_row_grouping([first, second], slide_width=13.333, merged_flag=[])
    assert grouped
    assert "行备注一" in grouped[0].note and "行备注二" in grouped[0].note


def test_archive_budget_prioritizes_extra_over_raw_lines() -> None:
    raw_lines = [f"原始行{i:03d}" for i in range(130)]
    archived = cs._extract_archive_lines(raw_lines, extra=["尾部归档标记"])
    assert len(archived) <= 120
    assert "尾部归档标记" in archived
    assert "原始行000" in archived

    long_raw = [("甲" * 250 + f"{i:02d}") for i in range(40)]
    archived_chars = cs._extract_archive_lines(long_raw, extra=["字符预算尾部标记"])
    assert "字符预算尾部标记" in archived_chars
    assert sum(len(line) + 1 for line in archived_chars) <= 6000


def test_reconstruct_archive_extra_wins_when_raw_lines_near_budget() -> None:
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
    result = _reconstruct(units, raw_lines=raw_lines)
    assert result.elements
    assert result.needs_archive is True
    assert len(result.archive_lines) <= cs.MAX_ARCHIVE_LINES
    assert any("溢出要点标记" in line for line in result.archive_lines)
    assert result.stats["overflow_units"] >= 1
