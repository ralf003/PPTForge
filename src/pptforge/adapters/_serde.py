"""Small JSON-serialization helpers for adapter contracts and blueprints.

Only stdlib is used; all public contract/blueprint dataclasses expose
``to_dict()`` built on :func:`jsonable` so outputs are deterministic and
serializable with ``json.dumps``.
"""

from __future__ import annotations

from dataclasses import fields, is_dataclass
from enum import Enum
from pathlib import Path
from typing import Any


def jsonable(value: Any) -> Any:
    """Recursively convert dataclasses/Enums/Paths/tuples into JSON-safe values."""
    if isinstance(value, Enum):
        return value.value
    if isinstance(value, Path):
        return str(value)
    if is_dataclass(value) and not isinstance(value, type):
        return {item.name: jsonable(getattr(value, item.name)) for item in fields(value)}
    if isinstance(value, dict):
        return {str(key): jsonable(item) for key, item in value.items()}
    if isinstance(value, (list, tuple)):
        return [jsonable(item) for item in value]
    return value
