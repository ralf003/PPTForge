"""AESTH-010c 可见摘要边界与原文归档回归。"""

from pptforge.design import content_semantics as cs
from pptforge.design.html_template import LabelValue


def test_card_fit_keeps_numbers_and_english_terms_whole() -> None:
    src = "加载 4,406 个 WorkerModule、8,448 个 JS 文件"
    visible, rest = cs._fit_card_value(src, 26, 2)
    assert visible.replace("\n", "") + rest == src
    assert "4,406" in visible and "8,448" in rest
    assert all(cs._display_width(line) <= 26 for line in visible.split("\n"))
    assert cs._fit_card_value("hello WorkerModule", 10, 1) == ("hello", " WorkerModule")


def test_trim_items_flattens_wrapped_clauses_only() -> None:
    text = cs.pair_bullet_text(LabelValue("③ 回滚步骤", "一个任务失败，\n回滚本批变更"))
    assert text == "③ 回滚步骤：一个任务失败，回滚本批变更"
    items, trimmed = cs.trim_items_budget([text], count_hint=4)
    assert items == [text] and trimmed == 0
    notes: list[str] = []
    assert cs.trim_items_budget(["hello\nworld"], count_hint=4, trimmed_notes=notes) == (
        ["hello"],
        1,
    )
    assert notes == ["\nworld"]


def test_card_pair_summary_keeps_full_content_in_archive() -> None:
    notes: list[str] = []
    pair = LabelValue(
        "为什么停不掉",
        "启动即加载 4,406 个 WorkerModule、8,448 个 JS 文件（269MB），堆里 85MB 是缓存。",
    )
    fitted, trimmed = cs.fit_card_pairs(
        [pair], label_limit=18, value_limit=26, max_value_lines=2, trimmed_notes=notes
    )
    assert trimmed == 1 and len(fitted) == 1
    assert "4,406" in fitted[0].value and "4,\n" not in fitted[0].value
    items, extra = cs.trim_items_budget(
        [cs.pair_bullet_text(fitted[0])], count_hint=4, trimmed_notes=notes
    )
    assert items == ["为什么停不掉：启动即加载 4,406 个"] and extra == 1
    assert all(cs._display_width(item) <= 82 for item in items)
    archived = "".join(notes)
    assert "WorkerModule" in archived and "8,448" in archived
    assert "269MB" in archived and "缓存" in archived
