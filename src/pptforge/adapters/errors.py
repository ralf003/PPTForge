"""Explicit error types for the adapter layer.

Input/validation errors subclass :class:`ValueError` so callers can map them
to a deterministic non-zero CLI exit code; post-build quality failures
subclass :class:`RuntimeError` and carry the blocking issues.
"""

from __future__ import annotations


class AdapterInputError(ValueError):
    """Adapter request or blueprint input is invalid (explicit ValueError)."""


class BlueprintValidationError(AdapterInputError):
    """Native blueprint failed validation (geometry, schema, missing image)."""


class AdapterOutputError(AdapterInputError):
    """Output location is invalid or would overwrite existing artifacts."""


class AdapterQualityError(RuntimeError):
    """Built PPTX failed PPTForge static/OOXML/semantic gates."""

    def __init__(self, message: str, issues: list[str] | None = None) -> None:
        self.issues = list(issues or [])
        if self.issues and "：" not in message:
            message = message + "：" + "；".join(self.issues)
        super().__init__(message)
