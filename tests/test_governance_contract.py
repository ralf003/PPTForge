from __future__ import annotations

import json
from pathlib import Path
from typing import Any

import yaml

ROOT = Path(__file__).resolve().parents[1]


def _ruleset() -> dict[str, Any]:
    data = json.loads((ROOT / "root" / "ruleset.json").read_text(encoding="utf-8"))
    assert isinstance(data, dict)
    return data


def _harness_config() -> dict[str, Any]:
    data = yaml.safe_load((ROOT / "change-harness.yaml").read_text(encoding="utf-8"))
    assert isinstance(data, dict)
    return data


def _check_parameters(ruleset: dict[str, Any]) -> dict[str, Any]:
    for rule in ruleset["rules"]:
        if rule["type"] == "required_status_checks":
            params = rule["parameters"]
            assert isinstance(params, dict)
            return params
    raise AssertionError("ruleset has no required_status_checks rule")


def test_ruleset_required_checks_match_change_harness_config() -> None:
    ruleset = _ruleset()
    config = _harness_config()
    checks = _check_parameters(ruleset)["required_status_checks"]
    contexts = {item["context"] for item in checks}
    assert contexts == set(config["required_checks"])
    assert "change-harness/root-approval" not in contexts


def test_ruleset_verdict_check_is_pinned_to_harness_app() -> None:
    config = _harness_config()
    checks = _check_parameters(_ruleset())["required_status_checks"]
    verdict = [item for item in checks if item["context"] == "change-harness/verdict"]
    assert len(verdict) == 1
    assert verdict[0]["integration_id"] == config["app"]["app_id"]


def test_ruleset_protections_follow_harness_config() -> None:
    ruleset = _ruleset()
    config = _harness_config()
    params = _check_parameters(ruleset)
    assert params["strict_required_status_checks_policy"] is True
    assert ruleset["name"] == "change-harness-gate"
    assert ruleset["target"] == "branch"
    assert ruleset["enforcement"] == "active"
    assert ruleset["conditions"]["ref_name"]["include"] == [f"refs/heads/{config['branch']}"]
    types = {rule["type"] for rule in ruleset["rules"]}
    assert "merge_queue" not in types
    assert config["merge_queue"]["enabled"] is False
    assert ruleset["bypass_actors"] == []
    protections = config["protections"]
    assert ("non_fast_forward" in types) == bool(protections["block_force_push"])
    assert ("deletion" in types) == bool(protections["block_deletion"])
    assert ("required_linear_history" in types) == bool(protections["require_linear_history"])
