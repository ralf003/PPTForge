"""RF-003 regression: read-only Refine diagnostics over ContentIR."""

from __future__ import annotations

import hashlib
import json
import subprocess
import sys
from pathlib import Path

import pytest
from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE
from pptx.util import Inches, Pt

from pptforge.refine import cli
from pptforge.refine.diagnose import (
    RULE_CODES,
    DiagnoseReport,
    diagnose_file,
    diagnose_ir,
)
from pptforge.refine.extract import extract_deck
from pptforge.refine.report import render_markdown, write_json_report, write_markdown_report


def _add_text(slide, left, top, width, height, text, *, size, font="Microsoft YaHei"):
    box = slide.shapes.add_textbox(Inches(left), Inches(top), Inches(width), Inches(height))
    run = box.text_frame.paragraphs[0].add_run()
    run.text = text
    run.font.name = font
    run.font.size = Pt(size)
    return box


def _issues_source(tmp_path: Path) -> Path:
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    first = prs.slides.add_slide(prs.slide_layouts[6])
    _add_text(first, 1, 1, 6, 1, "封面标题", size=32, font="Arial")
    _add_text(first, 1, 2.2, 6, 0.5, "过小的脚注文字", size=10)
    _add_text(first, 12.8, 6.5, 2.0, 1.5, "越界文本框", size=18)
    _add_text(first, 1, 3.5, 6, 0.8, "重复出现的结论句内容", size=18)

    second = prs.slides.add_slide(prs.slide_layouts[6])
    _add_text(second, 1, 1, 2.0, 0.4, "这是一段明显超出文本框容量的长文本内容" * 3, size=20)
    _add_text(second, 1, 4, 4, 1.2, "重叠区域文本甲", size=18)
    _add_text(second, 2, 4.3, 4, 1.2, "重叠区域文本乙", size=18)
    _add_text(second, 7, 1, 5, 0.8, "重复出现的结论句内容", size=18)
    oval = second.shapes.add_shape(
        MSO_SHAPE.OVAL, Inches(11), Inches(5.5), Inches(0.6), Inches(0.6)
    )
    oval.name = "装饰圆"
    out = tmp_path / "issues.pptx"
    prs.save(str(out))
    return out


def _clean_source(tmp_path: Path, *, font: str = "Microsoft YaHei") -> Path:
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    first = prs.slides.add_slide(prs.slide_layouts[6])
    _add_text(first, 1, 1, 8, 1.2, "季度复盘", size=32, font=font)
    second = prs.slides.add_slide(prs.slide_layouts[6])
    _add_text(second, 1, 1, 8, 0.8, "核心结论", size=20, font=font)
    out = tmp_path / "clean.pptx"
    prs.save(str(out))
    return out


def test_diagnose_issues_fixture(tmp_path: Path) -> None:
    src = _issues_source(tmp_path)
    report = diagnose_file(src)
    assert isinstance(report, DiagnoseReport)
    assert report.slide_count == 2
    assert report.element_count == 9
    assert report.page_limit is None

    codes = [finding.code for finding in report.findings]
    assert codes == [
        "ST001",
        "ST002",
        "ST003",
        "RD004",
        "ST005",
        "ST006",
        "RD002",
        "RD003",
    ]
    counts = report.counts()
    assert counts == {"critical": 5, "warning": 3, "info": 0, "total": 8}

    st001 = next(f for f in report.findings if f.code == "ST001")
    assert st001.page == 1 and st001.element_id == "p1:s1"
    assert "Arial" in st001.evidence and st001.fix

    st002 = next(f for f in report.findings if f.code == "ST002")
    assert st002.page == 1 and st002.element_id == "p1:s2"

    st003 = next(f for f in report.findings if f.code == "ST003")
    assert st003.page == 1 and st003.element_id == "p1:s3"

    st005 = next(f for f in report.findings if f.code == "ST005")
    assert st005.page == 2 and st005.element_id == "p2:s1"
    assert "need=" in st005.evidence

    st006 = next(f for f in report.findings if f.code == "ST006")
    assert st006.page == 2 and st006.element_id == "p2:s2"
    assert "p2:s2∩p2:s3" in st006.evidence

    rd002 = next(f for f in report.findings if f.code == "RD002")
    assert rd002.page == 2 and rd002.element_id == "p2:s5"

    rd003 = next(f for f in report.findings if f.code == "RD003")
    assert rd003.page == 2 and rd003.element_id is None

    rd004 = next(f for f in report.findings if f.code == "RD004")
    assert rd004.page == 1 and rd004.element_id == "p1:s4"
    assert "P1/p1:s4" in rd004.evidence and "P2/p2:s4" in rd004.evidence

    checks = {check.name: check.status for check in report.checks}
    assert checks["ir_static"] == "executed"
    assert checks["template_inheritance"] == "not_evaluated"
    assert checks["layout_match"] == "not_evaluated"
    assert checks["contrast"] == "not_evaluated"
    assert checks["visual_gates"] == "not_evaluated"


def test_diagnose_clean_fixture_has_no_findings(tmp_path: Path) -> None:
    report = diagnose_file(_clean_source(tmp_path))
    assert report.findings == []
    assert report.counts()["total"] == 0


@pytest.mark.parametrize(
    "font",
    [
        "Microsoft YaHei",
        "Microsoft YaHei UI",
        "微软雅黑",
        "微软雅黑 UI",
        "microsoft yahei",
        "  Microsoft   YaHei  ",
    ],
)
def test_yahei_font_aliases_report_no_st001(tmp_path: Path, font: str) -> None:
    report = diagnose_file(_clean_source(tmp_path, font=font))
    assert "ST001" not in {finding.code for finding in report.findings}
    assert report.findings == []


@pytest.mark.parametrize("font", ["Arial", "Consolas"])
def test_non_yahei_font_still_reports_st001(tmp_path: Path, font: str) -> None:
    report = diagnose_file(_clean_source(tmp_path, font=font))
    st001 = [finding for finding in report.findings if finding.code == "ST001"]
    assert len(st001) == 2
    assert all(finding.severity == "critical" for finding in st001)
    assert all(font in finding.evidence for finding in st001)


def test_chinese_yahei_with_low_size_still_reports_st002(tmp_path: Path) -> None:
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    _add_text(slide, 1, 1, 8, 0.8, "低于下限的正文", size=12, font="微软雅黑")
    _add_text(slide, 1, 2.2, 8, 0.8, "达到下限的正文", size=13, font="微软雅黑")
    out = tmp_path / "sizes.pptx"
    prs.save(str(out))
    report = diagnose_file(out)
    assert "ST001" not in {finding.code for finding in report.findings}
    st002 = [finding for finding in report.findings if finding.code == "ST002"]
    assert len(st002) == 1
    assert st002[0].meta["size_pt"] == 12.0


def test_chinese_yahei_and_consolas_mixed_deck(tmp_path: Path) -> None:
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    _add_text(slide, 1, 1, 6, 0.8, "合规中文文本", size=20, font="微软雅黑")
    _add_text(slide, 1, 2.2, 6, 0.8, "代码片段", size=20, font="Consolas")
    out = tmp_path / "mixed.pptx"
    prs.save(str(out))
    report = diagnose_file(out)
    st001 = [finding for finding in report.findings if finding.code == "ST001"]
    assert len(st001) == 1
    assert "Consolas" in st001[0].evidence


def test_page_limit_rule_rd005(tmp_path: Path) -> None:
    src = _issues_source(tmp_path)
    ir = extract_deck(src)
    over = diagnose_ir(ir, page_limit=1)
    rd005 = [f for f in over.findings if f.code == "RD005"]
    assert len(rd005) == 1
    assert rd005[0].page is None
    assert over.page_limit == 1
    assert "slides=2 page_limit=1" in rd005[0].evidence

    ok = diagnose_ir(ir, page_limit=2)
    assert "RD005" not in {f.code for f in ok.findings}
    assert diagnose_ir(ir, page_limit=5).page_limit == 5

    with pytest.raises(ValueError):
        diagnose_ir(ir, page_limit=0)


def test_diagnose_is_deterministic_and_read_only(tmp_path: Path) -> None:
    src = _issues_source(tmp_path)
    before = hashlib.sha256(src.read_bytes()).hexdigest()
    first = diagnose_file(src)
    second = diagnose_file(src)
    after = hashlib.sha256(src.read_bytes()).hexdigest()
    assert before == after
    assert first.to_json() == second.to_json()
    payload = json.loads(first.to_json())
    assert payload["source"]["sha256"] == before
    assert payload["schema_version"] == 1
    assert payload["summary"]["total"] == len(payload["findings"])
    finding = payload["findings"][0]
    assert set(finding) >= {"code", "severity", "message", "fix", "page", "element_id", "evidence"}


def test_rule_codes_registry() -> None:
    for code in ("RD001", "RD002", "RD003", "RD004", "RD005", "RD006", "RD007"):
        assert code in RULE_CODES and RULE_CODES[code]
    for code in ("ST001", "ST002", "ST003", "ST004", "ST005", "ST006", "VS001", "VS002"):
        assert code in RULE_CODES and RULE_CODES[code]


def test_reports_json_and_markdown_roundtrip(tmp_path: Path) -> None:
    src = _issues_source(tmp_path)
    report = diagnose_file(src)
    json_path = write_json_report(report, tmp_path / "out" / "report.json")
    md_path = write_markdown_report(report, tmp_path / "out" / "report.md")
    data = json.loads(json_path.read_text(encoding="utf-8"))
    assert data == report.to_dict()
    markdown = md_path.read_text(encoding="utf-8")
    assert "# Refine 诊断报告（只读）" in markdown
    assert report.source_sha256 in markdown
    assert "### [critical] ST001 P1 / p1:s1" in markdown
    assert "### [warning] RD003 P2" in markdown
    assert render_markdown(report) == markdown
    write_json_report(report, json_path)
    assert json.loads(json_path.read_text(encoding="utf-8")) == report.to_dict()


def test_cli_writes_reports_and_leaves_source_untouched(tmp_path: Path, capsys) -> None:
    src = _issues_source(tmp_path)
    before = hashlib.sha256(src.read_bytes()).hexdigest()
    json_out = tmp_path / "out" / "diagnose.json"
    md_out = tmp_path / "out" / "diagnose.md"
    rc = cli.main(
        [
            "diagnose",
            str(src),
            "--report",
            str(json_out),
            "--markdown",
            str(md_out),
            "--page-limit",
            "1",
        ]
    )
    captured = capsys.readouterr()
    assert rc == 0
    assert "diagnose 完成" in captured.out
    data = json.loads(json_out.read_text(encoding="utf-8"))
    assert data["source"]["sha256"] == before
    assert "RD005" in {finding["code"] for finding in data["findings"]}
    assert "RD005" in md_out.read_text(encoding="utf-8")
    assert hashlib.sha256(src.read_bytes()).hexdigest() == before


def test_cli_prints_json_without_report_paths(tmp_path: Path, capsys) -> None:
    src = _clean_source(tmp_path)
    rc = cli.main(["diagnose", str(src)])
    captured = capsys.readouterr()
    assert rc == 0
    data = json.loads(captured.out)
    assert data["findings"] == []
    assert captured.err == ""


def test_cli_error_paths(tmp_path: Path, capsys) -> None:
    missing = tmp_path / "missing.pptx"
    assert cli.main(["diagnose", str(missing)]) == 2
    assert "错误" in capsys.readouterr().err

    bad = tmp_path / "bad.pptx"
    bad.write_text("not a pptx", encoding="utf-8")
    assert cli.main(["diagnose", str(bad)]) == 2
    assert "错误" in capsys.readouterr().err

    src = _clean_source(tmp_path)
    assert cli.main(["diagnose", str(src), "--page-limit", "0"]) == 2
    assert "错误" in capsys.readouterr().err


def test_module_entrypoint(tmp_path: Path) -> None:
    src = _clean_source(tmp_path)
    proc = subprocess.run(
        [sys.executable, "-m", "pptforge.refine.cli", "diagnose", str(src)],
        capture_output=True,
        text=True,
        check=False,
    )
    assert proc.returncode == 0, proc.stderr
    payload = json.loads(proc.stdout)
    assert payload["findings"] == []
    assert payload["source"]["sha256"] == hashlib.sha256(src.read_bytes()).hexdigest()
