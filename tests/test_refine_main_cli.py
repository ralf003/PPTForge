"""RF-014 regression: main CLI `pptforge refine` full-capability parity."""

from __future__ import annotations

import hashlib
import json
from pathlib import Path

from pptx import Presentation
from pptx.util import Inches, Pt

from pptforge import cli
from pptforge.gates.ooxml import validate_pptx_package

SPLIT_TEXT = "".join(f"第{i}句内容。" for i in range(1, 13))
ORIGINAL_0 = "  季度复盘，增长 12.5%。  "
ORIGINAL_1 = "结论，，要点"
REWRITTEN_0 = "季度复盘：增长 12.5%"
REWRITTEN_1 = "结论，要点"


def _sha(path: Path) -> str:
    return hashlib.sha256(path.read_bytes()).hexdigest()


def _source(tmp_path: Path) -> Path:
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    box = slide.shapes.add_textbox(Inches(1), Inches(1), Inches(6), Inches(1.2))
    frame = box.text_frame
    for idx, text in enumerate((ORIGINAL_0, ORIGINAL_1)):
        para = frame.paragraphs[0] if idx == 0 else frame.add_paragraph()
        run = para.add_run()
        run.text = text
        run.font.name = "Microsoft YaHei"
        run.font.size = Pt(20)
    table = slide.shapes.add_table(2, 2, Inches(1), Inches(2.6), Inches(5), Inches(1.4)).table
    table.cell(0, 0).text = "  68%  "
    table.cell(0, 1).text = "指标"
    table.cell(1, 0).text = "值"
    table.cell(1, 1).text = "12.5%"
    slide.notes_slide.notes_text_frame.text = "  备注   内容  "
    out = tmp_path / "source.pptx"
    prs.save(str(out))
    return out


def _terms_source(tmp_path: Path) -> Path:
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


def _overflow_source(tmp_path: Path) -> Path:
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    box = slide.shapes.add_textbox(Inches(1), Inches(1), Inches(4.0), Inches(0.8))
    run = box.text_frame.paragraphs[0].add_run()
    run.text = SPLIT_TEXT
    run.font.name = "Microsoft YaHei"
    run.font.size = Pt(20)
    path = tmp_path / "overflow.pptx"
    prs.save(str(path))
    return path


def _slides_text(path: Path) -> list[str]:
    prs = Presentation(str(path))
    return [
        shape.text_frame.text
        for slide in prs.slides
        for shape in slide.shapes
        if shape.has_text_frame
    ]


def test_main_cli_refine_plan_split_flag(tmp_path: Path, capsys) -> None:
    src = _overflow_source(tmp_path)
    before = _sha(src)
    plan_path = tmp_path / "out" / "plan.json"
    rc = cli.main(
        ["refine", "plan", str(src), "--split-overflow-text", "--out", str(plan_path)]
    )
    captured = capsys.readouterr()
    assert rc == 0
    assert "refine plan 完成" in captured.out
    data = json.loads(plan_path.read_text(encoding="utf-8"))
    assert data["pages"][0]["action"] == "split"
    assert data["pages"][0]["elements"][0]["fragment_index"] == 0
    assert _sha(src) == before

    default_path = tmp_path / "out" / "default.json"
    rc = cli.main(["refine", "plan", str(src), "--out", str(default_path)])
    assert rc == 0
    capsys.readouterr()
    default = json.loads(default_path.read_text(encoding="utf-8"))
    assert default["pages"][0]["action"] == "layout"
    assert any("仅单个内容元素超容量" in item for item in default["needs_user"])


def test_main_cli_refine_transform_split_and_default_refusal(
    tmp_path: Path, capsys
) -> None:
    src = _overflow_source(tmp_path)
    before = _sha(src)
    out_dir = tmp_path / "deliver_split"
    rc = cli.main(
        ["refine", "transform", str(src), "--split-overflow-text", "--out-dir", str(out_dir)]
    )
    captured = capsys.readouterr()
    assert rc == 0
    assert "refine transform 完成" in captured.out
    optimized = out_dir / "optimized.pptx"
    assert optimized.is_file()
    report = json.loads((out_dir / "report.json").read_text(encoding="utf-8"))
    assert report["mappings"][0]["fragment_index"] == 0
    assert report["mappings"][0]["status"] == "preserved"
    content_map = json.loads((out_dir / "content-map.json").read_text(encoding="utf-8"))
    assert content_map["mappings"][0]["fragment_index"] == 0
    assert validate_pptx_package(optimized).ok
    rendered = "".join(_slides_text(optimized)).replace("\n", "")
    assert rendered == SPLIT_TEXT
    assert _sha(src) == before

    refused_dir = tmp_path / "deliver_refused"
    rc = cli.main(["refine", "transform", str(src), "--out-dir", str(refused_dir)])
    err = capsys.readouterr().err
    assert rc == 2
    assert "仅单个内容元素超容量" in err
    assert not (refused_dir / "optimized.pptx").exists()
    assert not (refused_dir / "report.json").exists()


def test_main_cli_refine_normalize_and_transform_apply(tmp_path: Path, capsys) -> None:
    src = _source(tmp_path)
    before = _sha(src)
    report_path = tmp_path / "out" / "normalize.json"
    rc = cli.main(
        ["refine", "normalize", str(src), "--confirm", "--out", str(report_path)]
    )
    captured = capsys.readouterr()
    assert rc == 0
    assert "normalize 完成" in captured.out
    report = json.loads(report_path.read_text(encoding="utf-8"))
    assert report["status"] == "confirmed"
    assert report["confirmed"] is True
    assert _sha(src) == before

    out_dir = tmp_path / "deliver_norm"
    rc = cli.main(
        [
            "refine",
            "transform",
            str(src),
            "--content-mode",
            "normalize",
            "--normalize-report",
            str(report_path),
            "--out-dir",
            str(out_dir),
        ]
    )
    captured = capsys.readouterr()
    assert rc == 0
    assert "refine transform 完成" in captured.out
    transform_report = json.loads((out_dir / "report.json").read_text(encoding="utf-8"))
    assert transform_report["content_mode"] == "normalize"
    texts = _slides_text(out_dir / "optimized.pptx")
    assert "季度复盘，增长 12.5%\n结论，要点" in texts
    assert _sha(src) == before

    missing_dir = tmp_path / "deliver_missing"
    rc = cli.main(
        [
            "refine",
            "transform",
            str(src),
            "--content-mode",
            "normalize",
            "--out-dir",
            str(missing_dir),
        ]
    )
    err = capsys.readouterr().err
    assert rc == 2
    assert "仅支持 verbatim" in err
    assert not missing_dir.exists()

    mismatch_dir = tmp_path / "deliver_mismatch"
    rc = cli.main(
        [
            "refine",
            "transform",
            str(src),
            "--normalize-report",
            str(report_path),
            "--out-dir",
            str(mismatch_dir),
        ]
    )
    err = capsys.readouterr().err
    assert rc == 2
    assert "--normalize-report 仅用于" in err
    assert not mismatch_dir.exists()

    rewrite_dir = tmp_path / "deliver_rewrite"
    rc = cli.main(
        [
            "refine",
            "transform",
            str(src),
            "--content-mode",
            "rewrite",
            "--out-dir",
            str(rewrite_dir),
        ]
    )
    err = capsys.readouterr().err
    assert rc == 2
    assert "rewrite" in err
    assert not rewrite_dir.exists()

    bad_report = tmp_path / "bad.json"
    bad_report.write_text("{oops", encoding="utf-8")
    rc = cli.main(
        [
            "refine",
            "transform",
            str(src),
            "--content-mode",
            "normalize",
            "--normalize-report",
            str(bad_report),
            "--out-dir",
            str(tmp_path / "deliver_bad"),
        ]
    )
    assert rc == 2
    assert "不是合法 JSON" in capsys.readouterr().err


def test_main_cli_refine_normalize_protected_terms_binding(
    tmp_path: Path, capsys
) -> None:
    src = _terms_source(tmp_path)
    report_path = tmp_path / "out" / "terms.json"
    rc = cli.main(
        [
            "refine",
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

    out_dir = tmp_path / "deliver_terms"
    rc = cli.main(
        [
            "refine",
            "transform",
            str(src),
            "--content-mode",
            "normalize",
            "--normalize-report",
            str(report_path),
            "--protected-term",
            "AI  Agent",
            "--out-dir",
            str(out_dir),
        ]
    )
    assert rc == 0
    capsys.readouterr()
    assert "服务 AI  Agent 平台" in _slides_text(out_dir / "optimized.pptx")

    missing = tmp_path / "deliver_missing_terms"
    rc = cli.main(
        [
            "refine",
            "transform",
            str(src),
            "--content-mode",
            "normalize",
            "--normalize-report",
            str(report_path),
            "--protected-term",
            "另一个术语",
            "--out-dir",
            str(missing),
        ]
    )
    assert rc == 2
    assert "缺少必需受保护术语" in capsys.readouterr().err
    assert not (missing / "optimized.pptx").exists()


def test_main_cli_refine_rewrite_replay_and_errors(
    tmp_path: Path, capsys, monkeypatch
) -> None:
    src = _source(tmp_path)
    before = _sha(src)
    replay = tmp_path / "replay.json"
    replay.write_text(
        json.dumps(
            {
                "responses": {},
                "default": json.dumps(
                    {
                        "items": [
                            {"id": "P1/p1:s1/paragraph[0]", "text": REWRITTEN_0},
                            {"id": "P1/p1:s1/paragraph[1]", "text": REWRITTEN_1},
                        ]
                    },
                    ensure_ascii=False,
                ),
            },
            ensure_ascii=False,
        ),
        encoding="utf-8",
    )
    report_path = tmp_path / "out" / "rewrite.json"
    rc = cli.main(
        [
            "refine",
            "rewrite",
            str(src),
            "--replay",
            str(replay),
            "--confirm",
            "--out",
            str(report_path),
        ]
    )
    captured = capsys.readouterr()
    assert rc == 0
    assert "rewrite 完成" in captured.out
    data = json.loads(report_path.read_text(encoding="utf-8"))
    assert data["status"] == "confirmed"
    assert data["backend"] == "ReplayBackend"
    assert [change["after"] for change in data["changes"]] == [REWRITTEN_0, REWRITTEN_1]
    assert _sha(src) == before

    for name in ("PPTFORGE_LLM_BASE_URL", "PPTFORGE_LLM_API_KEY", "PPTFORGE_LLM_MODEL"):
        monkeypatch.delenv(name, raising=False)
    blocked_path = tmp_path / "out" / "blocked.json"
    rc = cli.main(["refine", "rewrite", str(src), "--out", str(blocked_path)])
    assert rc == 2
    assert "blocked_external" in capsys.readouterr().err
    assert not blocked_path.exists()

    assert (
        cli.main(
            ["refine", "rewrite", str(src), "--replay", str(tmp_path / "missing.json")]
        )
        == 2
    )
    assert "错误" in capsys.readouterr().err
    assert cli.main(["refine", "normalize", str(src), "--rules", "bogus"]) == 2
    assert "错误" in capsys.readouterr().err
