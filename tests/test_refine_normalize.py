"""RF-008 regression: deterministic normalize mode with diffs and protection."""

from __future__ import annotations

import json
from pathlib import Path

import pytest
from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.enum.chart import XL_CHART_TYPE
from pptx.util import Inches, Pt

from pptforge.refine.extract import extract_deck
from pptforge.refine.normalize import (
    DEFAULT_RULES,
    NORMALIZE_SCHEMA_VERSION,
    NormalizeReport,
    normalize_ir,
    normalize_text,
)


def _source(tmp_path: Path) -> Path:
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    box = slide.shapes.add_textbox(Inches(1), Inches(1), Inches(6), Inches(1.2))
    first = box.text_frame.paragraphs[0].add_run()
    first.text = "  季度复盘。  "
    first.font.name = "Microsoft YaHei"
    first.font.size = Pt(24)
    second = box.text_frame.add_paragraph().add_run()
    second.text = "结论，，要点"
    second.font.name = "Microsoft YaHei"
    second.font.size = Pt(18)
    table = slide.shapes.add_table(2, 2, Inches(1), Inches(2.6), Inches(5), Inches(1.4)).table
    table.cell(0, 0).text = "  68%  "
    table.cell(0, 1).text = "增长  12.5%"
    table.cell(1, 0).text = "指标"
    table.cell(1, 1).text = "值"
    chart_data = CategoryChartData()
    chart_data.categories = ["Q1 ", "Q2"]
    chart_data.add_series(" 改造前 ", [1, 2])
    chart = slide.shapes.add_chart(
        XL_CHART_TYPE.COLUMN_CLUSTERED,
        Inches(7),
        Inches(2.4),
        Inches(5),
        Inches(3),
        chart_data,
    ).chart
    chart.has_title = True
    chart.chart_title.text_frame.text = "趋势。"
    slide.notes_slide.notes_text_frame.text = "  备注   内容  "
    out = tmp_path / "src.pptx"
    prs.save(str(out))
    return out


def test_normalize_text_whitespace() -> None:
    original = "  多个   空格\t与\u3000全角\u3000空格  "
    result = normalize_text(original)
    assert result.changed
    assert result.normalized == "多个 空格 与 全角 空格"
    assert [diff.rule for diff in result.diffs] == ["whitespace"]
    assert result.diffs[0].before == original
    assert result.diffs[0].after == result.normalized


def test_normalize_text_punctuation() -> None:
    result = normalize_text("结论，，这里。。 有空格 ，和冒号 ：结束")
    assert result.normalized == "结论，这里。 有空格，和冒号：结束"
    assert [diff.rule for diff in result.diffs] == ["punctuation"]


def test_normalize_text_linebreak_and_duplicate_empty() -> None:
    result = normalize_text("要点一\n要点一\n\n要点二")
    assert result.normalized == "要点一\n要点二"
    assert [diff.rule for diff in result.diffs] == ["linebreak", "duplicate_empty"]


def test_normalize_text_title_style() -> None:
    result = normalize_text("季度复盘。")
    assert result.normalized == "季度复盘"
    assert [diff.rule for diff in result.diffs] == ["title_style"]
    assert normalize_text("核心结论.").normalized == "核心结论"


def test_normalize_text_protects_numbers_quotes_and_terms() -> None:
    original = "  增长 12.5% ，引用：“原样，，不改！”和 AI  Agent  "
    result = normalize_text(original, protected_terms=("AI  Agent",))
    assert result.normalized == "增长 12.5%，引用：“原样，，不改！”和 AI  Agent"
    assert "12.5%" in result.protected_spans
    assert "“原样，，不改！”" in result.protected_spans
    assert "AI  Agent" in result.protected_spans
    assert result.diffs[0].rule == "whitespace"
    assert result.diffs[0].before == original


def test_normalize_text_unknown_rule_and_noop() -> None:
    with pytest.raises(ValueError, match="未知的规范化规则"):
        normalize_text("x", rules=("bogus",))
    result = normalize_text("无需修改")
    assert not result.changed
    assert result.diffs == []


def test_normalize_ir_requires_confirmation_and_never_mutates(tmp_path: Path) -> None:
    src = _source(tmp_path)
    ir = extract_deck(src)
    snapshot = ir.to_json()
    report = normalize_ir(ir)
    assert isinstance(report, NormalizeReport)
    assert report.schema_version == NORMALIZE_SCHEMA_VERSION
    assert report.confirmed is False
    assert report.status == "needs_confirmation"
    assert ir.to_json() == snapshot  # original IR untouched

    by_key = {(change.element_id, change.target): change for change in report.changes}
    assert len(report.changes) == 8

    para0 = by_key[("p1:s1", "paragraph[0]")]
    assert para0.before == "  季度复盘。  "
    assert para0.after == "季度复盘"
    assert para0.rules == ["whitespace", "title_style"]
    assert para0.confirmed is False

    para1 = by_key[("p1:s1", "paragraph[1]")]
    assert (para1.before, para1.after) == ("结论，，要点", "结论，要点")
    assert para1.rules == ["punctuation"]

    cell = by_key[("p1:s2", "table[0][0]")]
    assert (cell.before, cell.after) == ("  68%  ", "68%")

    growth = by_key[("p1:s2", "table[0][1]")]
    assert (growth.before, growth.after) == ("增长  12.5%", "增长 12.5%")

    title = by_key[("p1:s3", "chart.title")]
    assert (title.before, title.after) == ("趋势。", "趋势")

    category = by_key[("p1:s3", "chart.categories[0]")]
    assert (category.before, category.after) == ("Q1 ", "Q1")

    label = by_key[("p1:s3", "chart.series[0].label")]
    assert (label.before, label.after) == (" 改造前 ", "改造前")

    notes = by_key[(None, "notes")]
    assert (notes.before, notes.after) == ("  备注   内容  ", "备注 内容")

    confirmed = normalize_ir(ir, confirm=True)
    assert confirmed.confirmed is True
    assert confirmed.status == "confirmed"
    assert all(change.confirmed for change in confirmed.changes)
    assert [(c.before, c.after) for c in confirmed.changes] == [
        (c.before, c.after) for c in report.changes
    ]


def test_normalize_ir_clean_deck_reports_no_changes(tmp_path: Path) -> None:
    prs = Presentation()
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    box = slide.shapes.add_textbox(Inches(1), Inches(1), Inches(6), Inches(1))
    run = box.text_frame.paragraphs[0].add_run()
    run.text = "核心结论"
    run.font.name = "Microsoft YaHei"
    run.font.size = Pt(24)
    clean = tmp_path / "clean.pptx"
    prs.save(str(clean))
    report = normalize_ir(extract_deck(clean))
    assert report.changes == []
    assert report.status == "no_changes"


def test_normalize_report_json_and_rules(tmp_path: Path) -> None:
    assert DEFAULT_RULES == (
        "whitespace",
        "linebreak",
        "duplicate_empty",
        "punctuation",
        "title_style",
    )
    report = normalize_ir(extract_deck(_source(tmp_path)))
    payload = json.loads(report.to_json())
    assert payload["schema_version"] == NORMALIZE_SCHEMA_VERSION
    assert payload["status"] == "needs_confirmation"
    assert payload["confirmed"] is False
    assert set(payload["changes"][0]) >= {
        "page",
        "element_id",
        "target",
        "before",
        "after",
        "rules",
        "confirmed",
    }
    assert payload["source_sha256"] == report.source_sha256
