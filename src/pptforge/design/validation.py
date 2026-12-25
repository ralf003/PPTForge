"""轻量严格校验与报告脱敏工具（标准库实现，语义对齐 pydantic 严格模式）。

design 子包不引入 pydantic：origin/main 未声明该依赖，且本卡禁止改 pyproject/C0。
所有模型在构造时调用 validate()，字段类型/范围/未知键错误一律显式抛
DesignValidationError（ValueError 子类），不静默接受。
"""

from __future__ import annotations

import math
import re
from collections.abc import Mapping, Sequence
from typing import Any

from pptforge.design.errors import DesignValidationError

_UNC_PATH_RE = re.compile(r"\\\\[^\s\"'<>|]+")
_WINDOWS_PATH_RE = re.compile(r"[A-Za-z]:\\[^\s\"'<>|]*")
_UNIX_PATH_RE = re.compile(r"(?<![\w:/~])/(?:[^\s/\"'<>|]+)(?:/[^\s\"'<>|]*)*")
_HOME_PATH_RE = re.compile(r"(?<![\w])~/[^\s\"'<>|]*")
_BEARER_RE = re.compile(r"(?i)\bBearer\s+[A-Za-z0-9._~+/=-]{12,}")
_KEY_VALUE_RE = re.compile(
    r"(?i)\b(?:api[_-]?key|access[_-]?token|secret(?:_key)?|token|password)"
    r"\s*[:=]\s*[\"']?[^\s\"',;]{6,}[\"']?"
)
_TOKEN_PATTERNS: tuple[tuple[re.Pattern[str], str], ...] = (
    (re.compile(r"\b(?:sk|pk|rk)-[A-Za-z0-9_-]{12,}\b"), "<redacted-secret>"),
    (re.compile(r"\bgh[pousr]_[A-Za-z0-9]{16,}\b"), "<redacted-secret>"),
    (re.compile(r"\bgithub_pat_[A-Za-z0-9_]{16,}\b"), "<redacted-secret>"),
    (re.compile(r"\bAKIA[0-9A-Z]{16}\b"), "<redacted-secret>"),
)


def is_finite_number(value: object) -> bool:
    return (
        isinstance(value, (int, float))
        and not isinstance(value, bool)
        and math.isfinite(float(value))
    )


def ensure_mapping(value: object, field: str) -> Mapping[str, Any]:
    if not isinstance(value, Mapping):
        raise DesignValidationError("必须是对象（mapping）", field=field)
    for key in value:
        if not isinstance(key, str):
            raise DesignValidationError("键必须为字符串", field=field)
    return value


def ensure_sequence(value: object, field: str) -> Sequence[Any]:
    if isinstance(value, (str, bytes, bytearray)) or not isinstance(value, Sequence):
        raise DesignValidationError("必须是数组", field=field)
    return value


def ensure_str(
    value: object, field: str, *, allow_empty: bool = False, max_length: int | None = None
) -> str:
    if not isinstance(value, str):
        raise DesignValidationError("必须是字符串", field=field)
    if not allow_empty and not value.strip():
        raise DesignValidationError("不能为空字符串", field=field)
    if max_length is not None and len(value) > max_length:
        raise DesignValidationError(f"长度超过上限 {max_length}", field=field)
    return value


def ensure_int(
    value: object,
    field: str,
    *,
    minimum: int | None = None,
    maximum: int | None = None,
) -> int:
    if isinstance(value, bool) or not isinstance(value, int):
        raise DesignValidationError("必须是整数", field=field)
    if minimum is not None and value < minimum:
        raise DesignValidationError(f"不得小于 {minimum}", field=field)
    if maximum is not None and value > maximum:
        raise DesignValidationError(f"不得大于 {maximum}", field=field)
    return value


def ensure_float(
    value: object,
    field: str,
    *,
    minimum: float | None = None,
    maximum: float | None = None,
    exclusive_minimum: float | None = None,
) -> float:
    if not is_finite_number(value):
        raise DesignValidationError("必须是有限数值", field=field)
    number = float(value)  # type: ignore[arg-type]
    if minimum is not None and number < minimum:
        raise DesignValidationError(f"不得小于 {minimum}", field=field)
    if maximum is not None and number > maximum:
        raise DesignValidationError(f"不得大于 {maximum}", field=field)
    if exclusive_minimum is not None and number <= exclusive_minimum:
        raise DesignValidationError(f"必须大于 {exclusive_minimum}", field=field)
    return number


def ensure_bool(value: object, field: str) -> bool:
    if not isinstance(value, bool):
        raise DesignValidationError("必须是布尔值", field=field)
    return value


def ensure_keys(
    data: Mapping[str, Any],
    field: str,
    *,
    required: Sequence[str] = (),
    allowed: Sequence[str] | None = None,
) -> None:
    for key in required:
        if key not in data:
            raise DesignValidationError("缺少必填字段", field=f"{field}.{key}" if field else key)
    if allowed is not None:
        allowed_set = set(allowed)
        for key in data:
            if key not in allowed_set:
                raise DesignValidationError(
                    "包含未知字段", field=f"{field}.{key}" if field else key
                )


def redact_report_text(text: str) -> str:
    """统一脱敏报告自由文本：绝对路径/用户目录/凭据模式。"""
    result = text
    for pattern in (_UNC_PATH_RE, _WINDOWS_PATH_RE, _HOME_PATH_RE, _UNIX_PATH_RE):
        result = pattern.sub("<redacted-path>", result)
    for pattern, replacement in _TOKEN_PATTERNS:
        result = pattern.sub(replacement, result)
    result = _BEARER_RE.sub("Bearer <redacted-secret>", result)
    result = _KEY_VALUE_RE.sub("<redacted-secret>", result)
    return result


def redact_paths(text: str) -> str:
    """兼容名称：等价于 redact_report_text（路径 + 凭据模式统一脱敏）。"""
    return redact_report_text(text)


def sanitize_json_value(value: object, field: str = "metadata") -> Any:
    """校验 JSON 可序列化并把字符串中的绝对路径脱敏。"""
    if value is None or isinstance(value, bool) or isinstance(value, int):
        return value
    if isinstance(value, float):
        if not math.isfinite(value):
            raise DesignValidationError("必须为有限数", field=field)
        return value
    if isinstance(value, str):
        return redact_paths(value)
    if isinstance(value, (list, tuple)):
        return [
            sanitize_json_value(item, f"{field}[{idx}]") for idx, item in enumerate(value)
        ]
    if isinstance(value, Mapping):
        cleaned: dict[str, Any] = {}
        for key, item in value.items():
            if not isinstance(key, str):
                raise DesignValidationError("键必须为字符串", field=field)
            cleaned[key] = sanitize_json_value(item, f"{field}.{key}")
        return cleaned
    raise DesignValidationError(
        f"不支持的 JSON 值类型：{type(value).__name__}", field=field
    )
