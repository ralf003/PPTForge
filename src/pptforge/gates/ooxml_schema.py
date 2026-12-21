"""Authoritative OOXML schema validation via the Microsoft Open XML SDK CLI.

The lightweight checks in `gates/ooxml.py` are fast structural/security guards.
Full schema and semantic validation is delegated to the mature Open XML SDK
validator wrapped by `ooxml-validate` (or any compatible CLI configured through
``PPTFORGE_OOXML_VALIDATOR``). A missing validator is never treated as a pass.
"""

from __future__ import annotations

import json
import os
import shlex
import shutil
import subprocess
from pathlib import Path
from typing import Any

from pptforge.gates.checks import GateReport

ENV_VALIDATOR = "PPTFORGE_OOXML_VALIDATOR"
DEFAULT_TIMEOUT_SECONDS = 120


class SchemaValidatorUnavailable(RuntimeError):
    """外部 Open XML SDK 校验器不可用（未安装/未配置）。"""


class SchemaValidationError(RuntimeError):
    """校验器运行失败或输出不可解析；调用方必须按失败处理。"""


def _resolve_validator(validator: str | list[str] | None) -> list[str] | None:
    if validator is not None:
        if isinstance(validator, str):
            parts = shlex.split(validator)
            return parts or None
        return list(validator) or None
    override = os.environ.get(ENV_VALIDATOR)
    if override:
        parts = shlex.split(override)
        if parts:
            return parts
    for name in ("ooxml-validate", "OOXMLValidatorCLI"):
        path = shutil.which(name)
        if path:
            return [path]
    return None


def validator_available(validator: str | list[str] | None = None) -> bool:
    """判断是否有可用的 Open XML SDK 校验器。"""
    cmd = _resolve_validator(validator)
    if not cmd:
        return False
    head = cmd[0]
    if Path(head).is_file() and os.access(head, os.X_OK):
        return True
    return shutil.which(head) is not None


def _format_error(error: dict[str, Any]) -> str:
    error_id = str(error.get("id", "SchemaError"))
    error_type = str(error.get("type", "Schema"))
    part_uri = error.get("partUri") or "package"
    xpath = error.get("xpath") or "-"
    description = str(error.get("description", "")).strip()
    return (
        f"[OOXML-SCHEMA:{error_id}] {part_uri} {xpath}: {description}"
        f"（type={error_type}）"
    )


def validate_pptx_schema(
    path: str | Path,
    *,
    validator: str | list[str] | None = None,
    timeout: int = DEFAULT_TIMEOUT_SECONDS,
) -> GateReport:
    """调用 Open XML SDK 校验器验证 PPTX；失败闭合，不把未检查当作通过。

    Raises:
        FileNotFoundError: PPTX 文件不存在。
        SchemaValidatorUnavailable: 未找到/未配置外部校验器。
        SchemaValidationError: 校验器异常退出、超时或输出无法解析。
    """
    p = Path(path)
    if not p.is_file():
        raise FileNotFoundError(f"PPTX 不存在：{p}")
    cmd = _resolve_validator(validator)
    if cmd is None:
        raise SchemaValidatorUnavailable(
            "未找到 Open XML SDK 校验器：请安装 ooxml-validate / OOXMLValidatorCLI，"
            f"或设置 {ENV_VALIDATOR}"
        )
    try:
        proc = subprocess.run(
            [*cmd, str(p)],
            capture_output=True,
            text=True,
            timeout=timeout,
            check=False,
        )
    except FileNotFoundError as exc:
        raise SchemaValidatorUnavailable(f"校验器不可执行：{cmd[0]}：{exc}") from exc
    except subprocess.TimeoutExpired as exc:
        raise SchemaValidationError(f"校验器超时（{timeout}s）") from exc
    except OSError as exc:
        raise SchemaValidationError(f"校验器启动失败：{exc}") from exc

    if proc.returncode not in (0, 1):
        detail = (proc.stderr or proc.stdout or "").strip()[-400:]
        raise SchemaValidationError(
            f"校验器异常退出（exit={proc.returncode}）：{detail or '无输出'}"
        )
    try:
        payload = json.loads(proc.stdout)
    except json.JSONDecodeError as exc:
        raise SchemaValidationError(
            f"校验器输出不是合法 JSON：{proc.stdout[:200]!r}"
        ) from exc
    if not isinstance(payload, dict):
        raise SchemaValidationError("校验器输出顶层必须是 JSON 对象")

    results = payload.get("results")
    if not isinstance(results, list) or not results:
        raise SchemaValidationError("校验器输出缺少 results，拒绝按通过处理")
    result = results[0]
    if not isinstance(result, dict):
        raise SchemaValidationError("校验器 results 项结构非法")
    errors = result.get("errors", [])
    if not isinstance(errors, list):
        raise SchemaValidationError("校验器 errors 字段必须是数组")

    if proc.returncode == 0 and not errors:
        return GateReport(issues=[])
    if proc.returncode == 0 and errors:
        # 与 CLI 退出码契约不符时按失败闭合，不能静默忽略诊断。
        raise SchemaValidationError("校验器退出码为 0 但返回 errors，输出契约不一致")
    if not errors:
        raise SchemaValidationError("校验器退出码为 1 但未返回 errors，输出契约不完整")
    issues = [
        _format_error(err) if isinstance(err, dict) else f"[OOXML-SCHEMA] {err}"
        for err in errors
    ]
    return GateReport(issues=issues)
