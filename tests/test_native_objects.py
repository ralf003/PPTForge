"""原生表格/图表骨架回归：形状类型、尺寸、静态/OOXML 门与契约校验。"""

from __future__ import annotations

from pathlib import Path

import pytest
from pptx import Presentation

from pptforge.engine.bridge import render_deck_with_report
from pptforge.models import ChartSeries, ChartSpec, Deck, Page


def _table_page(rows: int = 4) -> Page:
    return Page(
        role="content",
        skeleton="table",
        title="指标对比",
        table=[["指标", "前", "后"]]
        + [[f"指标{i}", "1%", "2%"] for i in range(rows - 1)],
        note="备注",
    )


def _chart_page(kind: str = "column") -> Page:
    return Page(
        role="content",
        skeleton="chart",
        title="趋势",
        chart=ChartSpec(
            kind=kind,
            categories=["Q1", "Q2"],
            series=[ChartSeries(label="A", values=[1, 2])],
        ),
        note="备注",
    )


def test_table_skeleton_shapes_and_gates(tmp_path: Path) -> None:
    out, report = render_deck_with_report(
        Deck(title="t", pages=[_table_page()]), tmp_path / "table.pptx"
    )
    assert report.ok, report.issues
    prs = Presentation(str(out))
    shapes = list(prs.slides[0].shapes)
    table_shape = next(shape for shape in shapes if getattr(shape, "has_table", False))
    total_width = sum(col.width for col in table_shape.table.columns)
    total_height = sum(row.height for row in table_shape.table.rows)
    # 防止列宽/行高误用英寸数值直接写入 EMU 导致表格缩成一列小方块
    assert total_width > prs.slide_width * 0.7
    assert total_height > prs.slide_height * 0.2


@pytest.mark.parametrize("kind", ["column", "bar", "line", "pie"])
def test_chart_kinds_shapes_and_gates(kind: str, tmp_path: Path) -> None:
    out, report = render_deck_with_report(
        Deck(title="t", pages=[_chart_page(kind)]), tmp_path / f"chart_{kind}.pptx"
    )
    assert report.ok, report.issues
    prs = Presentation(str(out))
    shapes = list(prs.slides[0].shapes)
    chart_shape = next(
        shape for shape in shapes if getattr(shape, "has_chart", False)
    )
    assert chart_shape.chart.font.name == "Microsoft YaHei"


def test_table_contract_validation() -> None:
    bad_shape = Page(
        role="content",
        skeleton="table",
        title="t",
        table=[["a", "b"], ["only-one"]],
        note="n",
    )
    assert any("列数" in problem for problem in bad_shape.validate())
    empty_cell = Page(
        role="content",
        skeleton="table",
        title="t",
        table=[["a", "b"], ["x", " "]],
        note="n",
    )
    assert any("空单元格" in problem for problem in empty_cell.validate())
    too_wide = Page(
        role="content",
        skeleton="table",
        title="t",
        table=[["h"] * 7, ["v"] * 7],
        note="n",
    )
    assert any("列数上限" in problem for problem in too_wide.validate())
    too_long = Page(
        role="content",
        skeleton="table",
        title="t",
        table=[["h"], ["字" * 60]],
        note="n",
    )
    assert any("字上限" in problem for problem in too_long.validate())


def test_chart_contract_validation() -> None:
    bad = Page(
        role="content",
        skeleton="chart",
        title="t",
        chart=ChartSpec(
            kind="radar",
            categories=["Q1", "Q2"],
            series=[ChartSeries(label="A", values=[1])],
        ),
        note="n",
    )
    problems = bad.validate()
    assert any("kind" in problem for problem in problems)
    assert any("数值个数" in problem for problem in problems)
    missing = Page(role="content", skeleton="chart", title="t", note="n")
    assert any("缺少 chart" in problem for problem in missing.validate())
    pie_multi = Page(
        role="content",
        skeleton="chart",
        title="t",
        chart=ChartSpec(
            kind="pie",
            categories=["Q1", "Q2"],
            series=[
                ChartSeries(label="A", values=[1, 2]),
                ChartSeries(label="B", values=[2, 1]),
            ],
        ),
        note="n",
    )
    assert any("只支持单个 series" in problem for problem in pie_multi.validate())
    bad_values = Page(
        role="content",
        skeleton="chart",
        title="t",
        chart=ChartSpec(
            kind="column",
            categories=["Q1"],
            series=[ChartSeries(label="A", values=[float("nan")])],
        ),
        note="n",
    )
    assert any("有限数" in problem for problem in bad_values.validate())
    pie_negative = Page(
        role="content",
        skeleton="chart",
        title="t",
        chart=ChartSpec(
            kind="pie",
            categories=["A", "B"],
            series=[ChartSeries(label="A", values=[1, -1])],
        ),
        note="n",
    )
    assert any("饼图不接受负值" in problem for problem in pie_negative.validate())


def test_deck_yaml_parses_table_and_chart(tmp_path: Path) -> None:
    spec = tmp_path / "native.yaml"
    spec.write_text(
        "title: 原生\npages:\n"
        "  - role: content\n    skeleton: table\n    title: 表\n"
        "    table: [[h1, h2], [a, b]]\n    note: n\n"
        "  - role: content\n    skeleton: chart\n    title: 图\n"
        "    chart:\n      kind: line\n      categories: [Q1, Q2]\n"
        "      series:\n        - label: A\n          values: [1, 2.5]\n"
        "    note: n\n",
        encoding="utf-8",
    )
    deck = Deck.load(spec)
    assert deck.validate() == []
    assert deck.pages[0].table == [["h1", "h2"], ["a", "b"]]
    chart = deck.pages[1].chart
    assert chart is not None
    assert chart.kind == "line"
    assert chart.series[0].values == [1.0, 2.5]


def test_chart_without_explicit_title_does_not_duplicate_page_title(tmp_path: Path) -> None:
    page = _chart_page("column")
    order = Deck(title="t", pages=[page])
    out, report = render_deck_with_report(order, tmp_path / "no_title.pptx")
    assert report.ok, report.issues
    prs = Presentation(str(out))
    chart_shape = next(
        shape for shape in prs.slides[0].shapes if getattr(shape, "has_chart", False)
    )
    assert chart_shape.chart.has_title is False


def test_pie_chart_keeps_category_legend(tmp_path: Path) -> None:
    page = Page(
        role="content",
        skeleton="chart",
        title="占比",
        chart=ChartSpec(
            kind="pie",
            categories=["A", "B", "C"],
            series=[ChartSeries(label="份额", values=[50, 30, 20])],
        ),
        note="n",
    )
    out, report = render_deck_with_report(Deck(title="t", pages=[page]), tmp_path / "pie.pptx")
    assert report.ok, report.issues
    prs = Presentation(str(out))
    chart_shape = next(
        shape for shape in prs.slides[0].shapes if getattr(shape, "has_chart", False)
    )
    assert chart_shape.chart.has_legend is True


def test_reviewer_screen_fields_include_table_and_chart_text() -> None:
    from pptforge.roles.reviewer import Reviewer

    table_page = Page(
        role="content",
        skeleton="table",
        title="表",
        table=[["指标", "状态"], ["成功率", "TODO 待定"]],
        note="n",
    )
    verdict = Reviewer().review_page(table_page)
    assert any(f.code == "RV006" for f in verdict.findings)

    chart_page = Page(
        role="content",
        skeleton="chart",
        title="图",
        chart=ChartSpec(
            kind="column",
            title="TODO 趋势",
            categories=["Q1", "Q2"],
            series=[ChartSeries(label="进行中", values=[1, 2])],
        ),
        note="n",
    )
    chart_verdict = Reviewer().review_page(chart_page)
    assert sum(1 for f in chart_verdict.findings if f.code == "RV006") >= 2


def test_skeleton_render_rejects_invalid_table_and_chart_directly() -> None:
    from pptforge.engine.renderer import Renderer
    from pptforge.engine.skeletons import render_skeleton

    bad_table = Page(
        role="content",
        skeleton="table",
        title="t",
        table=[["a"], ["x", "y"]],
        note="n",
    )
    with pytest.raises(ValueError, match="数据不合法"):
        render_skeleton(Renderer(), bad_table)

    bad_chart = Page(
        role="content",
        skeleton="chart",
        title="t",
        chart=ChartSpec(
            kind="column",
            categories=["Q1", "Q2"],
            series=[ChartSeries(label="A", values=[1])],
        ),
        note="n",
    )
    with pytest.raises(ValueError, match="数据不合法"):
        render_skeleton(Renderer(), bad_chart)


def test_table_rejects_wrapped_content_overflow(tmp_path: Path) -> None:
    long_cell = "很长的中文单元格内容测试换行行为会不会撑高行高导致表格越界"[:48]
    rows = [["列1", "列2", "列3", "列4", "列5", "列6"]]
    rows.extend([[long_cell] * 6 for _ in range(7)])
    page = Page(
        role="content",
        skeleton="table",
        title="宽表压力测试",
        table=rows,
        claim="结论带是否被表格覆盖",
        note="n",
    )
    with pytest.raises(ValueError, match="超出可用区域"):
        render_deck_with_report(Deck(title="t", pages=[page]), tmp_path / "wide.pptx")


def test_chart_validation_limits_and_empty_labels() -> None:
    too_many_categories = Page(
        role="content",
        skeleton="chart",
        title="t",
        chart=ChartSpec(
            kind="column",
            categories=[f"c{i}" for i in range(13)],
            series=[ChartSeries(label="A", values=[1] * 13)],
        ),
        note="n",
    )
    assert any("categories 数量上限" in p for p in too_many_categories.validate())
    empty_category = Page(
        role="content",
        skeleton="chart",
        title="t",
        chart=ChartSpec(
            kind="column",
            categories=["Q1", "  "],
            series=[ChartSeries(label="A", values=[1, 2])],
        ),
        note="n",
    )
    assert any("不能为空" in p for p in empty_category.validate())
    too_many_series = Page(
        role="content",
        skeleton="chart",
        title="t",
        chart=ChartSpec(
            kind="column",
            categories=["Q1"],
            series=[ChartSeries(label=f"S{i}", values=[1]) for i in range(9)],
        ),
        note="n",
    )
    assert any("series 数量上限" in p for p in too_many_series.validate())
    long_label = Page(
        role="content",
        skeleton="chart",
        title="t",
        chart=ChartSpec(
            kind="column",
            categories=["超长分类" * 12],
            series=[ChartSeries(label="A", values=[1])],
        ),
        note="n",
    )
    assert any("字上限" in p for p in long_label.validate())


def test_chart_font_sets_ea_and_cs_in_schema_order(tmp_path: Path) -> None:
    out, report = render_deck_with_report(
        Deck(title="t", pages=[_chart_page()]), tmp_path / "chart_font.pptx"
    )
    assert report.ok, report.issues
    prs = Presentation(str(out))
    chart_shape = next(
        shape for shape in prs.slides[0].shapes if getattr(shape, "has_chart", False)
    )
    chart = chart_shape.chart
    assert chart.font.name == "Microsoft YaHei"
    xml = chart.part.blob.decode("utf-8")
    start = xml.find("defRPr")
    segment = xml[start : start + 600]
    assert segment.find("<a:latin") != -1
    assert segment.find("<a:ea") != -1
    assert segment.find("<a:cs") != -1
    assert segment.find("<a:latin") < segment.find("<a:ea") < segment.find("<a:cs")
    assert 'typeface="Microsoft YaHei"' in segment


def test_chart_skeleton_guards_available_height(monkeypatch) -> None:
    from pptforge.engine import skeletons
    from pptforge.engine.renderer import Renderer
    from pptforge.engine.skeletons import render_skeleton

    page = Page(
        role="content",
        skeleton="chart",
        title="趋势",
        chart=_chart_page().chart,
        claim="结论带",
        note="n",
    )
    monkeypatch.setattr(skeletons, "_header", lambda *args, **kwargs: 7.0)
    with pytest.raises(ValueError, match="可用高度不足"):
        render_skeleton(Renderer(), page)

