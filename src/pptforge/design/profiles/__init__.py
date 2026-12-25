"""设计评审 profile 加载/校验（内置 JSON 资产，不依赖外部文件）。"""

from __future__ import annotations

import json
from collections.abc import Mapping
from pathlib import Path
from typing import Any

from pptforge.design.errors import (
    DesignValidationError,
    ProfileNotFoundError,
    ProfileValidationError,
)
from pptforge.design.models import (
    DEFAULT_PROFILE_ID,
    PROFILE_SCHEMA_VERSION,
    DesignProfile,
)

PROFILES_DIR = Path(__file__).resolve().parent


def list_profiles() -> tuple[str, ...]:
    """列出内置 profile id（按字典序，确定性）。"""
    if not PROFILES_DIR.is_dir():
        return ()
    return tuple(sorted(path.stem for path in PROFILES_DIR.glob("*.json") if path.is_file()))


def _semantic_check(profile: DesignProfile) -> DesignProfile:
    try:
        profile.validate()
    except DesignValidationError as exc:
        if isinstance(exc, ProfileValidationError):
            raise
        raise ProfileValidationError(exc.message, field=exc.field) from exc
    redline_ids = profile.redline_rule_ids
    for criterion in profile.criteria:
        for rule_id in criterion.redline_rule_ids:
            if rule_id not in redline_ids:
                raise ProfileValidationError(
                    f"criterion {criterion.id} 引用的红线 {rule_id} 未列入 profile redlines",
                    field="criteria",
                )
    return profile


def validate_profile_data(data: Mapping[str, Any]) -> DesignProfile:
    """校验 profile JSON 数据（结构 + 语义），返回 DesignProfile。"""
    if not isinstance(data, Mapping):
        raise ProfileValidationError("profile 顶层必须是 JSON 对象", field="profile")
    try:
        profile = DesignProfile.model_validate(data)
    except DesignValidationError as exc:
        if isinstance(exc, ProfileValidationError):
            raise
        raise ProfileValidationError(exc.message, field=exc.field) from exc
    return _semantic_check(profile)


def validate_profile(profile: DesignProfile) -> DesignProfile:
    """校验已构造的 DesignProfile（防止绕过 loader 直接改字段）。"""
    if not isinstance(profile, DesignProfile):
        raise ProfileValidationError("必须是 DesignProfile")
    return _semantic_check(profile)


def load_profile_from_file(path: str | Path) -> DesignProfile:
    """从外部 JSON 文件加载 profile（可选扩展入口）；失败显式报错。"""
    file_path = Path(path)
    if not file_path.is_file():
        raise ProfileNotFoundError("profile 文件不存在")
    try:
        raw = file_path.read_text(encoding="utf-8")
    except OSError as exc:
        raise ProfileNotFoundError("profile 文件无法读取") from exc
    try:
        data = json.loads(raw)
    except json.JSONDecodeError as exc:
        raise ProfileValidationError("profile 不是合法 JSON", field="profile") from exc
    if not isinstance(data, Mapping):
        raise ProfileValidationError("profile JSON 顶层必须是对象", field="profile")
    return validate_profile_data(data)


def load_profile(profile_id: str) -> DesignProfile:
    """按 id 加载内置 profile；未知 id 显式 ValueError（不静默回退默认）。"""
    available = list_profiles()
    if not isinstance(profile_id, str) or not profile_id.strip():
        raise ProfileNotFoundError(
            f"profile_id 必须是非空字符串；内置可用：{', '.join(available)}"
        )
    pid = profile_id.strip()
    if pid not in available:
        raise ProfileNotFoundError(
            f"未知 design profile {profile_id!r}；内置可用：{', '.join(available)}"
        )
    path = PROFILES_DIR / f"{pid}.json"
    try:
        raw = path.read_text(encoding="utf-8")
    except OSError as exc:
        raise ProfileNotFoundError(f"内置 profile {pid!r} 无法读取") from exc
    try:
        data = json.loads(raw)
    except json.JSONDecodeError as exc:
        raise ProfileValidationError(
            f"内置 profile {pid!r} 不是合法 JSON", field="profile"
        ) from exc
    if not isinstance(data, Mapping):
        raise ProfileValidationError(f"内置 profile {pid!r} 顶层必须是对象", field="profile")
    profile = validate_profile_data(data)
    if profile.profile_id != pid:
        raise ProfileValidationError(
            f"profile_id={profile.profile_id!r} 与文件名 {pid!r} 不一致", field="profile_id"
        )
    return profile


def default_profile() -> DesignProfile:
    """默认内置 profile（consulting）；无需任何外部文件。"""
    return load_profile(DEFAULT_PROFILE_ID)


__all__ = [
    "PROFILES_DIR",
    "PROFILE_SCHEMA_VERSION",
    "default_profile",
    "list_profiles",
    "load_profile",
    "load_profile_from_file",
    "validate_profile",
    "validate_profile_data",
]
