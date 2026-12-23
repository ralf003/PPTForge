"""RF-011 regression: refine CLI normalize/rewrite read-only report subcommands."""

from __future__ import annotations

import hashlib
import json
from pathlib import Path

from pptx import Presentation
from pptx.util import Inches, Pt

from pptforge.refine import cli as refine_cli

ORIGINAL_0 = "  季度复盘，增长 12.5%，服务 AI  Agent。  "
ORIGINAL_1 = "结论，，要点"
NORMALIZED_0 = "季度复盘，增长 12.5%，服务 AI Agent"
NORMALIZED_1 = "结论，要点"
REWRITTEN_0 = "季度复盘：增长 12.5%，服务 AI  Agent"
REWRITTEN_1 = "结论，要点"
PROTECTED_TIGHTER = "季度复盘，增长 12.5%，服务 AI  Agent"


def _sha(path: Path) -> str:
    return hashlib.sha256(path.read_bytes()).hexdigest()


def _source(tmp_path: Path) -> Path:
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    box = slide.shapes.add_textbox(Inches(1), Inches(1), Inches(9), Inches(1.6))
    frame = box.text_frame
    for idx, text in enumerate((ORIGINAL_0, ORIGINAL_1)):
        para = frame.paragraphs[0] if idx == 0 else frame.add_paragraph()
        run = para.add_run()
        run.text = text
        run.font.name = "Microsoft YaHei"
        run.font.size = Pt(20)
    out = tmp_path / "source.pptx"
    prs.save(str(out))
    return out


def _rewrite_response() -> str:
    return json.dumps(
        {
            "items": [
                {"id": "P1/p1:s1/paragraph[0]", "text": REWRITTEN_0},
                {"id": "P1/p1:s1/paragraph[1]", "text": REWRITTEN_1},
            ]
        },
        ensure_ascii=False,
    )


def _replay_file(tmp_path: Path, response: str | None = None) -> Path:
    path = tmp_path / "replay.json"
    path.write_text(
        json.dumps(
            {"responses": {}, "default": _rewrite_response() if response is None else response},
            ensure_ascii=False,
        ),
        encoding="utf-8",
    )
    return path


def test_normalize_cli_stdout_and_out_report(tmp_path: Path, capsys) -> None:
    src = _source(tmp_path)
    before = _sha(src)

    rc = refine_cli.main(["normalize", str(src)])
    out = capsys.readouterr().out
    assert rc == 0
    data = json.loads(out)
    assert data["status"] == "needs_confirmation"
    assert data["confirmed"] is False
    assert data["source_sha256"] == before
    assert [change["target"] for change in data["changes"]] == ["paragraph[0]", "paragraph[1]"]
    assert [change["after"] for change in data["changes"]] == [
        NORMALIZED_0,
        NORMALIZED_1,
    ]
    assert _sha(src) == before

    report_path = tmp_path / "out" / "normalize.json"
    rc = refine_cli.main(["normalize", str(src), "--out", str(report_path)])
    captured = capsys.readouterr()
    assert rc == 0
    assert "normalize 完成" in captured.out
    assert "needs_confirmation" in captured.out
    saved = json.loads(report_path.read_text(encoding="utf-8"))
    assert saved["status"] == "needs_confirmation"
    assert len(saved["changes"]) == 2
    assert not any(
        path.name.startswith(".normalize.json.") for path in report_path.parent.iterdir()
    )
    assert _sha(src) == before


def test_normalize_cli_confirm_rules_and_protected_term(tmp_path: Path, capsys) -> None:
    src = _source(tmp_path)
    before = _sha(src)
    report_path = tmp_path / "confirmed.json"
    rc = refine_cli.main(
        [
            "normalize",
            str(src),
            "--rules",
            "whitespace,title_style",
            "--protected-term",
            "AI  Agent",
            "--confirm",
            "--out",
            str(report_path),
        ]
    )
    captured = capsys.readouterr()
    assert rc == 0
    assert "confirmed" in captured.out
    data = json.loads(report_path.read_text(encoding="utf-8"))
    assert data["status"] == "confirmed"
    assert data["confirmed"] is True
    assert data["protected_terms"] == ["AI  Agent"]
    assert data["changes"][0]["after"] == PROTECTED_TIGHTER
    assert "AI  Agent" in data["changes"][0]["after"]
    assert _sha(src) == before


def test_normalize_cli_error_paths(tmp_path: Path, capsys) -> None:
    src = _source(tmp_path)
    assert refine_cli.main(["normalize", str(tmp_path / "missing.pptx")]) == 2
    assert "错误" in capsys.readouterr().err

    assert refine_cli.main(["normalize", str(src), "--rules", "unknown"]) == 2
    assert "错误" in capsys.readouterr().err

    assert refine_cli.main(["normalize", str(src), "--rules", " , "]) == 2
    assert "至少" in capsys.readouterr().err

    bad_out = tmp_path / "report.txt"
    assert refine_cli.main(["normalize", str(src), "--out", str(bad_out)]) == 2
    assert "--out 路径必须以 .json 结尾" in capsys.readouterr().err
    assert not bad_out.exists()


def test_rewrite_cli_replay_requires_confirmation(tmp_path: Path, capsys) -> None:
    src = _source(tmp_path)
    before = _sha(src)
    replay = _replay_file(tmp_path)

    rc = refine_cli.main(["rewrite", str(src), "--replay", str(replay)])
    out = capsys.readouterr().out
    assert rc == 0
    data = json.loads(out)
    assert data["status"] == "needs_confirmation"
    assert data["confirmed"] is False
    assert data["backend"] == "ReplayBackend"
    assert data["source_sha256"] == before
    assert len(data["changes"]) == 2
    assert [change["after"] for change in data["changes"]] == [REWRITTEN_0, REWRITTEN_1]
    assert "12.5%" in data["changes"][0]["protected_tokens"]
    assert _sha(src) == before

    report_path = tmp_path / "out" / "rewrite.json"
    rc = refine_cli.main(
        [
            "rewrite",
            str(src),
            "--replay",
            str(replay),
            "--protected-term",
            "AI  Agent",
            "--confirm",
            "--out",
            str(report_path),
        ]
    )
    captured = capsys.readouterr()
    assert rc == 0
    assert "rewrite 完成" in captured.out
    assert "confirmed" in captured.out
    saved = json.loads(report_path.read_text(encoding="utf-8"))
    assert saved["status"] == "confirmed"
    assert saved["confirmed"] is True
    assert saved["changes"][0]["protected_tokens"] == ["12.5%", "AI  Agent"]
    assert _sha(src) == before


def test_rewrite_cli_without_backend_is_blocked(tmp_path: Path, capsys, monkeypatch) -> None:
    src = _source(tmp_path)
    for name in (
        "PPTFORGE_LLM_BASE_URL",
        "PPTFORGE_LLM_API_KEY",
        "PPTFORGE_LLM_MODEL",
    ):
        monkeypatch.delenv(name, raising=False)
    report_path = tmp_path / "out" / "rewrite.json"
    rc = refine_cli.main(["rewrite", str(src), "--out", str(report_path)])
    err = capsys.readouterr().err
    assert rc == 2
    assert "错误" in err
    assert "blocked_external" in err
    assert not report_path.exists()


def test_rewrite_cli_invalid_replay_and_failed_status(tmp_path: Path, capsys) -> None:
    src = _source(tmp_path)

    assert (
        refine_cli.main(["rewrite", str(src), "--replay", str(tmp_path / "missing.json")]) == 2
    )
    assert "错误" in capsys.readouterr().err

    bad_json = tmp_path / "bad.json"
    bad_json.write_text("{not json", encoding="utf-8")
    assert refine_cli.main(["rewrite", str(src), "--replay", str(bad_json)]) == 2
    assert "不是合法 JSON" in capsys.readouterr().err

    wrong_list = tmp_path / "list.json"
    wrong_list.write_text("[]", encoding="utf-8")
    assert refine_cli.main(["rewrite", str(src), "--replay", str(wrong_list)]) == 2
    assert "JSON 对象" in capsys.readouterr().err

    unknown_field = tmp_path / "unknown.json"
    unknown_field.write_text('{"responses": {}, "default": "", "extra": 1}', encoding="utf-8")
    assert refine_cli.main(["rewrite", str(src), "--replay", str(unknown_field)]) == 2
    assert "未知字段" in capsys.readouterr().err

    bad_types = tmp_path / "types.json"
    bad_types.write_text('{"responses": {"a": 1}}', encoding="utf-8")
    assert refine_cli.main(["rewrite", str(src), "--replay", str(bad_types)]) == 2
    assert "字符串到字符串" in capsys.readouterr().err

    bad_out = tmp_path / "report.txt"
    replay = _replay_file(tmp_path)
    assert (
        refine_cli.main(["rewrite", str(src), "--replay", str(replay), "--out", str(bad_out)])
        == 2
    )
    assert "--out 路径必须以 .json 结尾" in capsys.readouterr().err
    assert not bad_out.exists()

    assert (
        refine_cli.main(["rewrite", str(src), "--replay", str(replay), "--max-attempts", "0"])
        == 2
    )
    assert "max_attempts" in capsys.readouterr().err

    non_json_response = _replay_file(tmp_path, response="not json at all")
    report_path = tmp_path / "out" / "failed.json"
    rc = refine_cli.main(
        [
            "rewrite",
            str(src),
            "--replay",
            str(non_json_response),
            "--out",
            str(report_path),
        ]
    )
    err = capsys.readouterr().err
    assert rc == 2
    assert "错误" in err
    assert "failed" in err
    assert not report_path.exists()
