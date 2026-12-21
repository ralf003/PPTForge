"""交付验证编排回归：阶段串联、schema 状态、CLI verify 与报告输出。"""

from __future__ import annotations

import json
from pathlib import Path

import pytest
from PIL import Image, ImageDraw

from pptforge import cli
from pptforge.engine import verify as verify_mod
from pptforge.engine.preview import PreviewUnavailableError
from pptforge.engine.verify import verify_deck
from pptforge.gates import ooxml_schema
from pptforge.models import Deck, Page

ROOT = Path(__file__).resolve().parents[1]
SPEC = ROOT / "examples" / "sample_spec.yaml"


def _dense_png(path: Path) -> Path:
    bg = (244, 246, 250)
    ink = (11, 31, 58)
    img = Image.new("RGB", (1467, 825), bg)
    d = ImageDraw.Draw(img)
    d.rectangle([80, 60, 900, 130], fill=ink)
    for i in range(4):
        top = 230 + i * 120
        d.rectangle([100, top, 620, top + 55], fill=ink)
        d.rectangle([760, top, 1340, top + 55], fill=(31, 111, 235))
    d.rectangle([0, 640, 1467, 825], fill=ink)
    img.save(path)
    return path


def _fake_validator(tmp_path: Path, body: str) -> Path:
    script = tmp_path / "fake-validator"
    script.write_text("#!/usr/bin/env bash\nset -euo pipefail\n" + body, encoding="utf-8")
    script.chmod(0o755)
    return script


def test_verify_deck_runs_all_stages_and_forwards_preview_dir(
    monkeypatch, tmp_path: Path
) -> None:
    deck = Deck(title="t", pages=[Page(role="cover", title="封面", note="备注")])
    png = _dense_png(tmp_path / "slide-1.png")
    calls: dict[str, object] = {}

    def fake_preview(pptx, out_dir=None, *, dpi=110):
        calls["out_dir"] = out_dir
        calls["dpi"] = dpi
        return [png]

    monkeypatch.setattr(verify_mod, "preview_pptx", fake_preview)
    preview_dir = tmp_path / "preview"
    result = verify_deck(deck, tmp_path / "out.pptx", preview_dir=preview_dir, dpi=72)
    assert result.ok
    assert result.gate_report.ok
    assert result.visual_report.ok
    assert result.schema_status == "not_checked"
    assert calls == {"out_dir": preview_dir, "dpi": 72}
    summary = result.summary(72)
    assert summary["ok"] is True
    assert summary["schema_status"] == "not_checked"
    assert len(summary["pages"]) == 1


def test_verify_deck_schema_passed_and_failed(monkeypatch, tmp_path: Path) -> None:
    deck = Deck(title="t", pages=[Page(role="cover", title="封面", note="备注")])
    png = _dense_png(tmp_path / "slide-1.png")
    monkeypatch.setattr(verify_mod, "preview_pptx", lambda *_a, **_k: [png])

    ok_validator = _fake_validator(
        tmp_path,
        'echo \'{"results":[{"errors":[]}]}\'\nexit 0\n',
    )
    passed = verify_deck(
        deck,
        tmp_path / "ok.pptx",
        run_schema=True,
        schema_validator=str(ok_validator),
    )
    assert passed.schema_status == "passed"
    assert passed.ok

    bad_validator = _fake_validator(
        tmp_path,
        'echo \'{"results":[{"errors":[{"id":"Sch_Bad","type":"Schema",'
        '"description":"bad","partUri":"/ppt/slides/slide1.xml","xpath":"/p:sld[1]"}]}]}\'\n'
        "exit 1\n",
    )
    failed = verify_deck(
        deck,
        tmp_path / "bad.pptx",
        run_schema=True,
        schema_validator=str(bad_validator),
    )
    assert failed.schema_status == "failed"
    assert not failed.ok
    schema_issues = failed.schema_report.issues if failed.schema_report else []
    assert any("Sch_Bad" in issue for issue in schema_issues)


def test_verify_deck_schema_unavailable_and_required(monkeypatch, tmp_path: Path) -> None:
    deck = Deck(title="t", pages=[Page(role="cover", title="封面", note="备注")])
    png = _dense_png(tmp_path / "slide-1.png")
    monkeypatch.setattr(verify_mod, "preview_pptx", lambda *_a, **_k: [png])
    monkeypatch.setattr(verify_mod, "validator_available", lambda _v=None: False)

    optional = verify_deck(deck, tmp_path / "optional.pptx", run_schema=True)
    assert optional.schema_status == "unavailable"
    assert optional.ok
    assert optional.notes

    with pytest.raises(ooxml_schema.SchemaValidatorUnavailable):
        verify_deck(deck, tmp_path / "required.pptx", require_schema=True)


def test_verify_deck_schema_tool_error_fails_closed(monkeypatch, tmp_path: Path) -> None:
    deck = Deck(title="t", pages=[Page(role="cover", title="封面", note="备注")])
    png = _dense_png(tmp_path / "slide-1.png")
    monkeypatch.setattr(verify_mod, "preview_pptx", lambda *_a, **_k: [png])
    broken = _fake_validator(tmp_path, 'echo "boom" >&2\nexit 2\n')
    result = verify_deck(
        deck, tmp_path / "broken.pptx", run_schema=True, schema_validator=str(broken)
    )
    assert result.schema_status == "error"
    assert not result.ok
    assert result.schema_report is not None and result.schema_report.issues


def test_cli_verify_success_and_report(monkeypatch, tmp_path: Path) -> None:
    monkeypatch.setattr(
        verify_mod, "preview_pptx", lambda *_a, **_k: [_dense_png(tmp_path / "slide-1.png")]
    )
    out = tmp_path / "verified.pptx"
    report = tmp_path / "report.json"
    code = cli.cmd_verify(SPEC, out, report_path=report)
    assert code == 0
    assert out.exists()
    payload = json.loads(report.read_text(encoding="utf-8"))
    assert payload["ok"] is True
    assert payload["schema_status"] == "not_checked"
    assert len(payload["pages"]) >= 1


def test_cli_verify_visual_failure_and_missing_preview(monkeypatch, tmp_path: Path) -> None:
    blank = tmp_path / "blank.png"
    Image.new("RGB", (800, 450), (244, 246, 250)).save(blank)
    monkeypatch.setattr(verify_mod, "preview_pptx", lambda *_a, **_k: [blank])
    assert cli.cmd_verify(SPEC, tmp_path / "bad.pptx") == 1

    def unavailable(*_a, **_k):
        raise PreviewUnavailableError("no soffice")

    monkeypatch.setattr(verify_mod, "preview_pptx", unavailable)
    assert cli.cmd_verify(SPEC, tmp_path / "missing-env.pptx") == 2


def test_cli_verify_require_schema_without_validator_returns_2(
    monkeypatch, tmp_path: Path
) -> None:
    monkeypatch.setattr(
        verify_mod, "preview_pptx", lambda *_a, **_k: [_dense_png(tmp_path / "slide-1.png")]
    )
    monkeypatch.setattr(verify_mod, "validator_available", lambda _v=None: False)
    assert (
        cli.cmd_verify(SPEC, tmp_path / "schema.pptx", require_schema=True) == 2
    )
