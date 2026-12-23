"""RF-012 regression: apply confirmed normalize report to transform and CLI."""

from __future__ import annotations

import hashlib
import json
from dataclasses import replace
from pathlib import Path

import pytest
from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.enum.chart import XL_CHART_TYPE
from pptx.util import Inches, Pt

from pptforge.refine import cli as refine_cli
from pptforge.refine.extract import extract_deck
from pptforge.refine.normalize import apply_normalize_report, normalize_ir
from pptforge.refine.transform import transform_deck


def _sha(path: Path) -> str:
    return hashlib.sha256(path.read_bytes()).hexdigest()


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
    out = tmp_path / "source.pptx"
    prs.save(str(out))
    return out


def _confirmed_report(src: Path):
    return normalize_ir(extract_deck(src), confirm=True)


def test_apply_normalize_report_updates_copy_only(tmp_path: Path) -> None:
    src = _source(tmp_path)
    ir = extract_deck(src)
    snapshot = ir.to_json()
    report = normalize_ir(ir, confirm=True)
    applied = apply_normalize_report(ir, report)

    assert ir.to_json() == snapshot
    assert applied is not ir
    assert applied.to_json() != snapshot
    assert applied.validate() == []
    by_id = {element.id: element for slide in applied.slides for element in slide.flat_elements()}
    text = by_id["p1:s1"]
    assert [para.text for para in text.paragraphs] == ["季度复盘", "结论，要点"]
    assert [run.text for para in text.paragraphs for run in para.runs] == [
        "季度复盘",
        "结论，要点",
    ]
    assert text.paragraphs[0].runs[0].font_name == "Microsoft YaHei"
    assert text.paragraphs[0].runs[0].size_pt == 24

    table = by_id["p1:s2"]
    assert table.table_rows == [["68%", "增长 12.5%"], ["指标", "值"]]
    chart = by_id["p1:s3"]
    assert chart.chart_title == "趋势"
    assert chart.chart_categories == ["Q1", "Q2"]
    assert chart.chart_series[0].label == "改造前"
    assert applied.slides[0].notes == "备注 内容"


def test_apply_rejects_unconfirmed_and_mismatches(tmp_path: Path) -> None:
    src = _source(tmp_path)
    ir = extract_deck(src)
    snapshot = ir.to_json()

    with pytest.raises(ValueError, match="未确认"):
        apply_normalize_report(ir, normalize_ir(ir))

    confirmed = normalize_ir(ir, confirm=True)
    with pytest.raises(ValueError, match="schema_version"):
        apply_normalize_report(ir, replace(confirmed, schema_version=99))
    with pytest.raises(ValueError, match="不一致"):
        apply_normalize_report(ir, replace(confirmed, source_sha256="deadbeef"))
    with pytest.raises(ValueError, match="未确认"):
        apply_normalize_report(
            ir,
            replace(
                confirmed,
                changes=[replace(confirmed.changes[0], confirmed=False)],
            ),
        )
    stale = replace(
        confirmed,
        changes=[replace(confirmed.changes[0], before="过期原文")],
    )
    with pytest.raises(ValueError, match="不一致"):
        apply_normalize_report(ir, stale)

    growth = next(
        change
        for change in confirmed.changes
        if change.element_id == "p1:s2" and change.target == "table[0][1]"
    )
    tampered = replace(growth, after="增长 13.5%")
    with pytest.raises(ValueError, match="受保护"):
        apply_normalize_report(
            ir,
            replace(
                confirmed,
                changes=[tampered if change is growth else change for change in confirmed.changes],
            ),
        )

    first = confirmed.changes[0]
    with pytest.raises(ValueError, match="重复"):
        apply_normalize_report(ir, replace(confirmed, changes=[first, first]))
    with pytest.raises(ValueError, match="不存在"):
        apply_normalize_report(
            ir,
            replace(
                confirmed,
                changes=[replace(first, element_id="p1:s99")],
            ),
        )
    with pytest.raises(ValueError, match="目标不支持"):
        apply_normalize_report(
            ir,
            replace(confirmed, changes=[replace(first, target="bogus")]),
        )
    assert ir.to_json() == snapshot


def test_transform_requires_confirmed_normalize_report(tmp_path: Path) -> None:
    src = _source(tmp_path)
    before = _sha(src)
    out = tmp_path / "out" / "normalized.pptx"
    report = _confirmed_report(src)

    with pytest.raises(ValueError, match="仅支持 verbatim"):
        transform_deck(src, out, content_mode="normalize")
    with pytest.raises(ValueError, match="不接受 normalize"):
        transform_deck(src, out, normalize_report=report)
    with pytest.raises(ValueError, match="rewrite"):
        transform_deck(src, out, content_mode="rewrite")
    with pytest.raises(ValueError, match="未确认"):
        transform_deck(
            src,
            out,
            content_mode="normalize",
            normalize_report=normalize_ir(extract_deck(src)),
        )
    assert not out.exists()
    assert _sha(src) == before


def test_transform_applies_confirmed_normalize_report(tmp_path: Path) -> None:
    src = _source(tmp_path)
    before = _sha(src)
    report = _confirmed_report(src)
    out = tmp_path / "out" / "normalized.pptx"
    result = transform_deck(src, out, content_mode="normalize", normalize_report=report)

    assert result.content_mode == "normalize"
    assert result.coverage["total"] == 3
    assert result.coverage["preserved"] == 3
    assert out.is_file()
    assert _sha(src) == before

    prs = Presentation(str(out))
    texts: list[str] = []
    cells: list[str] = []
    for slide in prs.slides:
        for shape in slide.shapes:
            if shape.has_text_frame:
                texts.append(shape.text_frame.text)
            if getattr(shape, "has_table", False):
                for row in shape.table.rows:
                    cells.extend(cell.text for cell in row.cells)
            if getattr(shape, "has_chart", False):
                chart = shape.chart
                assert chart.chart_title.text_frame.text == "趋势"
                plot = chart.plots[0]
                assert [label for label in plot.categories] == ["Q1", "Q2"]
                assert plot.series[0].name == "改造前"
        assert slide.notes_slide.notes_text_frame.text == "备注 内容"
    assert "季度复盘\n结论，要点" in texts
    assert "68%" in cells
    assert "增长 12.5%" in cells
    assert all("  季度复盘。  " not in value for value in texts)


def test_normalize_cli_roundtrip_to_transform(tmp_path: Path, capsys) -> None:
    src = _source(tmp_path)
    before = _sha(src)
    report_path = tmp_path / "out" / "normalize.json"
    rc = refine_cli.main(
        ["normalize", str(src), "--confirm", "--out", str(report_path)]
    )
    assert rc == 0
    capsys.readouterr()

    out = tmp_path / "out" / "normalized.pptx"
    transform_report = tmp_path / "out" / "report.json"
    rc = refine_cli.main(
        [
            "transform",
            str(src),
            "--content-mode",
            "normalize",
            "--normalize-report",
            str(report_path),
            "--out",
            str(out),
            "--report",
            str(transform_report),
        ]
    )
    captured = capsys.readouterr()
    assert rc == 0
    assert "transform 完成" in captured.out
    assert out.is_file()
    assert _sha(src) == before
    data = json.loads(transform_report.read_text(encoding="utf-8"))
    assert data["content_mode"] == "normalize"
    prs = Presentation(str(out))
    texts = [
        shape.text_frame.text
        for slide in prs.slides
        for shape in slide.shapes
        if shape.has_text_frame
    ]
    assert "季度复盘\n结论，要点" in texts

    missing = tmp_path / "out" / "missing.pptx"
    rc = refine_cli.main(
        ["transform", str(src), "--content-mode", "normalize", "--out", str(missing)]
    )
    err = capsys.readouterr().err
    assert rc == 2
    assert "仅支持 verbatim" in err
    assert not missing.exists()

    mismatch = tmp_path / "out" / "mismatch.pptx"
    rc = refine_cli.main(
        [
            "transform",
            str(src),
            "--normalize-report",
            str(report_path),
            "--out",
            str(mismatch),
        ]
    )
    err = capsys.readouterr().err
    assert rc == 2
    assert "--normalize-report 仅用于" in err
    assert not mismatch.exists()


def test_transform_cli_rejects_bad_normalize_report(tmp_path: Path, capsys) -> None:
    src = _source(tmp_path)
    before = _sha(src)
    out = tmp_path / "out" / "bad.pptx"

    def run(report_arg: str) -> int:
        return refine_cli.main(
            [
                "transform",
                str(src),
                "--content-mode",
                "normalize",
                "--normalize-report",
                report_arg,
                "--out",
                str(out),
            ]
        )

    assert run(str(tmp_path / "missing.json")) == 2
    assert "normalize 报告不存在" in capsys.readouterr().err

    bad_json = tmp_path / "bad.json"
    bad_json.write_text("{oops", encoding="utf-8")
    assert run(str(bad_json)) == 2
    assert "不是合法 JSON" in capsys.readouterr().err

    list_json = tmp_path / "list.json"
    list_json.write_text("[]", encoding="utf-8")
    assert run(str(list_json)) == 2
    assert "必须是 JSON 对象" in capsys.readouterr().err

    missing_field = tmp_path / "missing-field.json"
    missing_field.write_text('{"schema_version": 1}', encoding="utf-8")
    assert run(str(missing_field)) == 2
    assert "缺少字段" in capsys.readouterr().err

    unconfirmed_path = tmp_path / "unconfirmed.json"
    assert (
        refine_cli.main(["normalize", str(src), "--out", str(unconfirmed_path)]) == 0
    )
    capsys.readouterr()
    assert run(str(unconfirmed_path)) == 2
    assert "未确认" in capsys.readouterr().err
    assert not out.exists()

    confirmed_path = tmp_path / "confirmed.json"
    assert (
        refine_cli.main(
            ["normalize", str(src), "--confirm", "--out", str(confirmed_path)]
        )
        == 0
    )
    capsys.readouterr()
    payload = json.loads(confirmed_path.read_text(encoding="utf-8"))
    payload["changes"][0]["before"] = "过期原文"
    tampered_path = tmp_path / "tampered.json"
    tampered_path.write_text(json.dumps(payload, ensure_ascii=False), encoding="utf-8")
    assert run(str(tampered_path)) == 2
    assert "不一致" in capsys.readouterr().err

    payload = json.loads(confirmed_path.read_text(encoding="utf-8"))
    payload["extra"] = 1
    unknown_path = tmp_path / "unknown.json"
    unknown_path.write_text(json.dumps(payload, ensure_ascii=False), encoding="utf-8")
    assert run(str(unknown_path)) == 2
    assert "未知字段" in capsys.readouterr().err

    payload = json.loads(confirmed_path.read_text(encoding="utf-8"))
    payload["schema_version"] = "1"
    wrong_type = tmp_path / "wrong-type.json"
    wrong_type.write_text(json.dumps(payload, ensure_ascii=False), encoding="utf-8")
    assert run(str(wrong_type)) == 2
    assert "schema_version 必须是整数" in capsys.readouterr().err

    assert not out.exists()
    assert _sha(src) == before


def _multi_run_source(path: Path, *, heterogeneous: bool) -> Path:
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    box = slide.shapes.add_textbox(Inches(1), Inches(1), Inches(6), Inches(1))
    para = box.text_frame.paragraphs[0]
    first = para.add_run()
    first.text = "  季度复盘"
    first.font.name = "Microsoft YaHei"
    first.font.size = Pt(20)
    first.font.bold = True
    second = para.add_run()
    second.text = "。  "
    second.font.name = "Microsoft YaHei"
    second.font.size = Pt(20)
    second.font.bold = None if heterogeneous else True
    prs.save(str(path))
    return path


def test_apply_paragraph_runs_formatting(tmp_path: Path) -> None:
    uniform_src = _multi_run_source(tmp_path / "uniform.pptx", heterogeneous=False)
    uniform_ir = extract_deck(uniform_src)
    applied = apply_normalize_report(uniform_ir, normalize_ir(uniform_ir, confirm=True))
    para = applied.slides[0].flat_elements()[0].paragraphs[0]
    assert para.text == "季度复盘"
    assert len(para.runs) == 1
    assert para.runs[0].text == "季度复盘"
    assert para.runs[0].bold is True
    assert para.runs[0].font_name == "Microsoft YaHei"
    assert para.runs[0].size_pt == 20

    mixed_src = _multi_run_source(tmp_path / "mixed.pptx", heterogeneous=True)
    mixed_ir = extract_deck(mixed_src)
    mixed_report = normalize_ir(mixed_ir, confirm=True)
    with pytest.raises(ValueError, match="run 格式"):
        apply_normalize_report(mixed_ir, mixed_report)


def test_apply_rejects_noncanonical_targets_and_kind_mismatch(tmp_path: Path) -> None:
    src = _source(tmp_path)
    ir = extract_deck(src)
    confirmed = normalize_ir(ir, confirm=True)
    first = confirmed.changes[0]
    table_change = next(
        change for change in confirmed.changes if change.target == "table[0][0]"
    )

    with pytest.raises(ValueError, match="非规范"):
        apply_normalize_report(
            ir,
            replace(confirmed, changes=[replace(first, target="paragraph[00]")]),
        )
    with pytest.raises(ValueError, match="非规范"):
        apply_normalize_report(
            ir,
            replace(
                confirmed,
                changes=[replace(table_change, target="table[00][0]")],
            ),
        )
    with pytest.raises(ValueError, match="元素类型不匹配"):
        apply_normalize_report(
            ir,
            replace(
                confirmed,
                changes=[replace(first, target="chart.title", before="")],
            ),
        )
    with pytest.raises(ValueError, match="元素类型不匹配"):
        apply_normalize_report(
            ir,
            replace(confirmed, changes=[replace(table_change, element_id="p1:s1")]),
        )


def _protected_term_source(tmp_path: Path) -> Path:
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    box = slide.shapes.add_textbox(Inches(1), Inches(1), Inches(7), Inches(1))
    run = box.text_frame.paragraphs[0].add_run()
    run.text = "  服务 AI  Agent 平台  "
    run.font.name = "Microsoft YaHei"
    run.font.size = Pt(20)
    path = tmp_path / "terms.pptx"
    prs.save(str(path))
    return path


def test_apply_requires_caller_protected_terms(tmp_path: Path) -> None:
    src = _protected_term_source(tmp_path)
    ir = extract_deck(src)
    plain = normalize_ir(ir, confirm=True)
    assert plain.protected_terms == []
    with pytest.raises(ValueError, match="缺少必需受保护术语"):
        apply_normalize_report(ir, plain, required_protected_terms=["AI  Agent"])

    protected = normalize_ir(ir, confirm=True, protected_terms=["AI  Agent"])
    applied = apply_normalize_report(
        ir, protected, required_protected_terms=["AI  Agent"]
    )
    para = applied.slides[0].flat_elements()[0].paragraphs[0]
    assert para.text == "服务 AI  Agent 平台"


def test_transform_cli_protected_term_binding(tmp_path: Path, capsys) -> None:
    src = _protected_term_source(tmp_path)
    report_path = tmp_path / "terms.json"
    rc = refine_cli.main(
        [
            "normalize",
            str(src),
            "--protected-term",
            "AI  Agent",
            "--confirm",
            "--out",
            str(report_path),
        ]
    )
    assert rc == 0
    capsys.readouterr()

    out = tmp_path / "bound.pptx"
    rc = refine_cli.main(
        [
            "transform",
            str(src),
            "--content-mode",
            "normalize",
            "--normalize-report",
            str(report_path),
            "--protected-term",
            "AI  Agent",
            "--out",
            str(out),
        ]
    )
    assert rc == 0
    capsys.readouterr()
    assert out.is_file()

    missing = tmp_path / "unbound.pptx"
    rc = refine_cli.main(
        [
            "transform",
            str(src),
            "--content-mode",
            "normalize",
            "--normalize-report",
            str(report_path),
            "--protected-term",
            "另一个术语",
            "--out",
            str(missing),
        ]
    )
    err = capsys.readouterr().err
    assert rc == 2
    assert "缺少必需受保护术语" in err
    assert not missing.exists()


def test_transform_replans_from_post_apply_ir(tmp_path: Path, monkeypatch) -> None:
    import pptforge.refine.transform as transform_module
    from pptforge.refine.plan import plan_deck

    src = _source(tmp_path)
    report = _confirmed_report(src)
    source_plan = plan_deck(src, content_mode="normalize")
    seen: list[list[str]] = []
    real_build_plan = transform_module.build_plan

    def spy(ir, diag_report, profile, **kwargs):
        seen.append(
            [
                para.text
                for slide in ir.slides
                for element in slide.flat_elements()
                if element.kind == "text"
                for para in element.paragraphs
            ]
        )
        return real_build_plan(ir, diag_report, profile, **kwargs)

    monkeypatch.setattr(transform_module, "build_plan", spy)
    out = tmp_path / "out" / "replanned.pptx"
    result = transform_deck(
        src,
        out,
        plan=source_plan,
        content_mode="normalize",
        normalize_report=report,
    )
    assert seen == [["季度复盘", "结论，要点"]]
    assert result.slides_written == 1
