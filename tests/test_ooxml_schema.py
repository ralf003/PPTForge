"""Open XML SDK schema-validation adapter regression tests (fake validator CLI)."""

from __future__ import annotations

import json
import os
from pathlib import Path

import pytest

from pptforge.engine.renderer import render_deck
from pptforge.gates import ooxml_schema
from pptforge.gates.ooxml_schema import (
    SchemaValidationError,
    SchemaValidatorUnavailable,
    validate_pptx_schema,
    validator_available,
)
from pptforge.models import Deck, Page

SIMPLE = Deck(title="schema", pages=[Page(role="cover", title="封面", note="备注")])


def _fake_validator(tmp_path: Path, body: str) -> Path:
    script = tmp_path / "fake-ooxml-validate"
    script.write_text("#!/usr/bin/env bash\nset -euo pipefail\n" + body, encoding="utf-8")
    script.chmod(0o755)
    return script


def _sample(tmp_path: Path) -> Path:
    return render_deck(SIMPLE, tmp_path / "deck.pptx")


def test_missing_validator_fails_closed(monkeypatch, tmp_path: Path) -> None:
    monkeypatch.delenv(ooxml_schema.ENV_VALIDATOR, raising=False)
    monkeypatch.setattr(ooxml_schema.shutil, "which", lambda _name: None)
    deck = _sample(tmp_path)
    assert validator_available() is False
    with pytest.raises(SchemaValidatorUnavailable):
        validate_pptx_schema(deck)


def test_clean_validator_result(tmp_path: Path) -> None:
    deck = _sample(tmp_path)
    body = (
        "printf "
        "'{\"format\":\"Microsoft365\",\"results\":"
        "[{\"file\":\"%s\",\"valid\":true,\"errors\":[]}]}\\n' "
        "\"$1\"\n"
    )
    script = _fake_validator(tmp_path, body)
    report = validate_pptx_schema(deck, validator=str(script))
    assert report.ok, report.issues


def test_schema_errors_are_reported_with_location(tmp_path: Path) -> None:
    deck = _sample(tmp_path)
    payload = {
        "format": "Microsoft365",
        "results": [
            {
                "file": str(deck),
                "valid": False,
                "errors": [
                    {
                        "id": "Sch_UndeclaredAttribute",
                        "type": "Schema",
                        "description": "The 'bogus' attribute is not declared.",
                        "partUri": "/ppt/slides/slide1.xml",
                        "xpath": "/p:sld[1]",
                    }
                ],
            }
        ],
    }
    script = _fake_validator(
        tmp_path,
        f"cat <<'JSON'\n{json.dumps(payload)}\nJSON\nexit 1\n",
    )
    report = validate_pptx_schema(deck, validator=str(script))
    assert not report.ok
    assert len(report.issues) == 1
    assert "OOXML-SCHEMA:Sch_UndeclaredAttribute" in report.issues[0]
    assert "/ppt/slides/slide1.xml" in report.issues[0]
    assert "/p:sld[1]" in report.issues[0]


def test_tool_failure_exit_2_is_error_not_clean(tmp_path: Path) -> None:
    deck = _sample(tmp_path)
    script = _fake_validator(tmp_path, 'echo "validator crashed" >&2\nexit 2\n')
    with pytest.raises(SchemaValidationError, match="异常退出"):
        validate_pptx_schema(deck, validator=str(script))


def test_malformed_or_empty_output_is_error(tmp_path: Path) -> None:
    deck = _sample(tmp_path)
    bad_json = _fake_validator(tmp_path, 'echo not-json\nexit 0\n')
    with pytest.raises(SchemaValidationError, match="合法 JSON"):
        validate_pptx_schema(deck, validator=str(bad_json))

    empty_results = _fake_validator(
        tmp_path, 'echo \'{"results":[]}\'\nexit 0\n'
    )
    with pytest.raises(SchemaValidationError, match="results"):
        validate_pptx_schema(deck, validator=str(empty_results))


def test_inconsistent_exit_codes_fail_closed(tmp_path: Path) -> None:
    deck = _sample(tmp_path)
    zero_with_errors = _fake_validator(
        tmp_path,
        'echo \'{"results":[{"errors":[{"id":"X"}]}]}\'\nexit 0\n',
    )
    with pytest.raises(SchemaValidationError, match="不一致"):
        validate_pptx_schema(deck, validator=str(zero_with_errors))

    one_without_errors = _fake_validator(
        tmp_path,
        'echo \'{"results":[{"errors":[]}]}\'\nexit 1\n',
    )
    with pytest.raises(SchemaValidationError, match="不完整"):
        validate_pptx_schema(deck, validator=str(one_without_errors))


def test_env_override_and_timeout(tmp_path: Path) -> None:
    deck = _sample(tmp_path)
    script = _fake_validator(
        tmp_path,
        'printf \'{"results":[{"errors":[]}]}\\n\'\n',
    )
    assert validator_available(str(script)) is True
    os.environ["PPTFORGE_OOXML_VALIDATOR"] = str(script)
    try:
        assert validate_pptx_schema(deck).ok
    finally:
        os.environ.pop("PPTFORGE_OOXML_VALIDATOR", None)

    slow = _fake_validator(tmp_path, "sleep 5\nexit 0\n")
    with pytest.raises(SchemaValidationError, match="超时"):
        validate_pptx_schema(deck, validator=str(slow), timeout=1)


def test_missing_pptx_raises_file_not_found(tmp_path: Path) -> None:
    script = _fake_validator(tmp_path, 'echo "{}"\n')
    with pytest.raises(FileNotFoundError):
        validate_pptx_schema(tmp_path / "missing.pptx", validator=str(script))
