"""版本化 JSON Schema 导出（design profile / design review）。

schema_version 同时写入 JSON 实例（profile/review）与 JSON Schema 文档
（x-schema-version），未知版本在模型加载时显式报错。这里不依赖 jsonschema 包，
schema 为自描述契约，供 CLI / 后续 VLM adapter / 外部集成生成与校验使用。
"""

from __future__ import annotations

import copy
from typing import Any

from pptforge.design.models import (
    DESIGN_SCHEMA_VERSION,
    DIMENSIONS,
    PROFILE_SCHEMA_VERSION,
    SEVERITIES,
    VERDICTS,
)

SCHEMA_DIALECT = "https://json-schema.org/draft/2020-12/schema"
PROFILE_SCHEMA_ID = "https://pptforge.local/schema/design-profile-v1.json"
REVIEW_SCHEMA_ID = "https://pptforge.local/schema/design-review-v1.json"

_DIMENSION_ENUM = list(DIMENSIONS)


def _finding_def() -> dict[str, Any]:
    return {
        "type": "object",
        "additionalProperties": False,
        "required": [
            "severity",
            "dimension",
            "rule_id",
            "page",
            "element",
            "evidence",
            "message",
            "actionable_fix",
        ],
        "properties": {
            "severity": {"type": "string", "enum": list(SEVERITIES)},
            "dimension": {"type": "string", "enum": _DIMENSION_ENUM},
            "rule_id": {"type": "string", "pattern": "^[A-Z]{2,8}[0-9]{3}$"},
            "page": {"type": ["integer", "null"], "minimum": 1},
            "element": {"type": ["string", "null"]},
            "evidence": {"type": "string"},
            "message": {"type": "string", "minLength": 1},
            "actionable_fix": {"type": "string", "minLength": 1},
        },
    }


def _backend_def() -> dict[str, Any]:
    return {
        "type": "object",
        "additionalProperties": False,
        "required": ["name", "version", "kind", "metadata"],
        "properties": {
            "name": {"type": "string", "minLength": 1},
            "version": {"type": "string", "minLength": 1},
            "kind": {"type": "string", "minLength": 1},
            "metadata": {"type": "object"},
        },
    }


def _page_review_def() -> dict[str, Any]:
    return {
        "type": "object",
        "additionalProperties": False,
        "required": ["page", "role", "score", "findings"],
        "properties": {
            "page": {"type": "integer", "minimum": 1},
            "role": {"type": ["string", "null"]},
            "score": {"type": "number", "minimum": 0, "maximum": 100},
            "findings": {"type": "array", "items": {"$ref": "#/$defs/finding"}},
        },
    }


def review_json_schema() -> dict[str, Any]:
    """DeckDesignReview 的 JSON Schema（draft 2020-12，带 x-schema-version）。"""
    schema: dict[str, Any] = {
        "$schema": SCHEMA_DIALECT,
        "$id": REVIEW_SCHEMA_ID,
        "title": "PPTForge DeckDesignReview",
        "x-schema-version": DESIGN_SCHEMA_VERSION,
        "type": "object",
        "additionalProperties": False,
        "required": [
            "schema_version",
            "profile_id",
            "profile_version",
            "input_sha256",
            "slide_count",
            "verdict",
            "confidence",
            "total_score",
            "dimension_scores",
            "redlines",
            "backend",
            "findings",
            "page_reviews",
            "needs_human_reasons",
            "capability_notes",
            "unassessed_dimensions",
            "errors",
            "truncated",
        ],
        "properties": {
            "schema_version": {
                "type": "integer",
                "const": DESIGN_SCHEMA_VERSION,
            },
            "profile_id": {"type": "string", "minLength": 1},
            "profile_version": {"type": "string", "pattern": "^[0-9]+\\.[0-9]+\\.[0-9]+$"},
            "input_sha256": {"type": "string", "pattern": "^[0-9a-f]{64}$"},
            "slide_count": {"type": "integer", "minimum": 1},
            "verdict": {"type": "string", "enum": list(VERDICTS)},
            "confidence": {"type": "number", "minimum": 0, "maximum": 1},
            "total_score": {"type": "number", "minimum": 0, "maximum": 100},
            "dimension_scores": {
                "type": "object",
                "additionalProperties": False,
                "properties": {
                    dim: {"type": "number", "minimum": 0, "maximum": 100}
                    for dim in DIMENSIONS
                },
            },
            "redlines": {
                "type": "array",
                "uniqueItems": True,
                "items": {"type": "string", "pattern": "^[A-Z]{2,8}[0-9]{3}$"},
            },
            "backend": {"$ref": "#/$defs/backend"},
            "findings": {"type": "array", "items": {"$ref": "#/$defs/finding"}},
            "page_reviews": {"type": "array", "items": {"$ref": "#/$defs/page_review"}},
            "needs_human_reasons": {"type": "array", "items": {"type": "string"}},
            "capability_notes": {"type": "array", "items": {"type": "string"}},
            "unassessed_dimensions": {
                "type": "array",
                "items": {"type": "string", "enum": _DIMENSION_ENUM},
            },
            "errors": {"type": "array", "items": {"type": "string"}},
            "truncated": {"type": "boolean"},
            "appendix": {"type": ["object", "null"]},
        },
        "$defs": {
            "finding": _finding_def(),
            "backend": _backend_def(),
            "page_review": _page_review_def(),
        },
    }
    return schema


def _criterion_def() -> dict[str, Any]:
    return {
        "type": "object",
        "additionalProperties": False,
        "required": [
            "id",
            "dimension",
            "name",
            "description",
            "positive_rule",
            "scoring_anchors",
            "redline_rule_ids",
        ],
        "properties": {
            "id": {"type": "string", "minLength": 1},
            "dimension": {"type": "string", "enum": _DIMENSION_ENUM},
            "name": {"type": "string", "minLength": 1},
            "description": {"type": "string", "minLength": 1},
            "positive_rule": {"type": "string", "minLength": 1},
            "scoring_anchors": {
                "type": "array",
                "minItems": 2,
                "items": {
                    "type": "object",
                    "additionalProperties": False,
                    "required": ["score", "descriptor"],
                    "properties": {
                        "score": {"type": "number", "minimum": 0, "maximum": 100},
                        "descriptor": {"type": "string", "minLength": 1},
                    },
                },
            },
            "redline_rule_ids": {
                "type": "array",
                "items": {"type": "string", "pattern": "^[A-Z]{2,8}[0-9]{3}$"},
            },
        },
    }


def profile_json_schema() -> dict[str, Any]:
    """DesignProfile 的 JSON Schema（draft 2020-12，带 x-schema-version）。"""
    schema: dict[str, Any] = {
        "$schema": SCHEMA_DIALECT,
        "$id": PROFILE_SCHEMA_ID,
        "title": "PPTForge DesignProfile",
        "x-schema-version": PROFILE_SCHEMA_VERSION,
        "type": "object",
        "additionalProperties": False,
        "required": [
            "schema_version",
            "profile_id",
            "version",
            "display_name",
            "description",
            "dimensions",
            "weights",
            "criteria",
            "positive_rules",
            "ai_slop_banned",
            "redlines",
            "thresholds",
            "layout_constraints",
            "typography_constraints",
            "color_constraints",
            "evaluation",
        ],
        "properties": {
            "schema_version": {"type": "integer", "const": PROFILE_SCHEMA_VERSION},
            "profile_id": {"type": "string", "pattern": "^[a-z][a-z0-9_-]*$"},
            "version": {"type": "string", "pattern": "^[0-9]+\\.[0-9]+\\.[0-9]+$"},
            "display_name": {"type": "string", "minLength": 1},
            "description": {"type": "string", "minLength": 1},
            "dimensions": {
                "type": "array",
                "minItems": len(DIMENSIONS),
                "items": {
                    "type": "object",
                    "additionalProperties": False,
                    "required": ["id", "name", "description"],
                    "properties": {
                        "id": {"type": "string", "enum": _DIMENSION_ENUM},
                        "name": {"type": "string", "minLength": 1},
                        "description": {"type": "string", "minLength": 1},
                    },
                },
            },
            "weights": {
                "type": "object",
                "additionalProperties": False,
                "required": list(DIMENSIONS),
                "properties": {
                    dim: {"type": "number", "exclusiveMinimum": 0, "maximum": 1}
                    for dim in DIMENSIONS
                },
            },
            "criteria": {
                "type": "array",
                "minItems": 1,
                "items": {"$ref": "#/$defs/criterion"},
            },
            "positive_rules": {
                "type": "array",
                "minItems": 1,
                "items": {"type": "string", "minLength": 1},
            },
            "ai_slop_banned": {
                "type": "array",
                "minItems": 5,
                "items": {
                    "type": "object",
                    "additionalProperties": False,
                    "required": ["rule_id", "name", "description", "severity", "heuristic_check"],
                    "properties": {
                        "rule_id": {"type": "string", "pattern": "^[A-Z]{2,8}[0-9]{3}$"},
                        "name": {"type": "string", "minLength": 1},
                        "description": {"type": "string", "minLength": 1},
                        "severity": {"type": "string", "enum": list(SEVERITIES)},
                        "heuristic_check": {"type": "boolean"},
                    },
                },
            },
            "redlines": {
                "type": "array",
                "minItems": 1,
                "items": {
                    "type": "object",
                    "additionalProperties": False,
                    "required": ["rule_id", "name", "description"],
                    "properties": {
                        "rule_id": {"type": "string", "pattern": "^[A-Z]{2,8}[0-9]{3}$"},
                        "name": {"type": "string", "minLength": 1},
                        "description": {"type": "string", "minLength": 1},
                    },
                },
            },
            "thresholds": {
                "type": "object",
                "additionalProperties": False,
                "required": ["pass_score", "min_confidence", "disagreement_spread", "max_critical"],
                "properties": {
                    "pass_score": {"type": "number", "exclusiveMinimum": 0, "maximum": 100},
                    "min_confidence": {"type": "number", "exclusiveMinimum": 0, "maximum": 1},
                    "disagreement_spread": {
                        "type": "number",
                        "exclusiveMinimum": 0,
                        "maximum": 100,
                    },
                    "max_critical": {"type": "integer", "minimum": 0},
                },
            },
            "layout_constraints": {"type": "object"},
            "typography_constraints": {"type": "object"},
            "color_constraints": {"type": "object"},
            "evaluation": {"type": "object"},
        },
        "$defs": {"criterion": _criterion_def()},
    }
    return schema


def json_schema(kind: str) -> dict[str, Any]:
    """按 kind 取 JSON Schema：profile | review | finding | page_review。"""
    normalized = kind.strip().lower()
    if normalized in ("profile", "design_profile"):
        return profile_json_schema()
    if normalized in ("review", "deck_design_review", "design_review"):
        return review_json_schema()
    if normalized in ("finding", "review_finding"):
        return {
            "$schema": SCHEMA_DIALECT,
            "$id": "https://pptforge.local/schema/design-finding-v1.json",
            "title": "PPTForge ReviewFinding",
            "x-schema-version": DESIGN_SCHEMA_VERSION,
            **_finding_def(),
        }
    if normalized in ("page_review",):
        return {
            "$schema": SCHEMA_DIALECT,
            "$id": "https://pptforge.local/schema/design-page-review-v1.json",
            "title": "PPTForge PageReview",
            "x-schema-version": DESIGN_SCHEMA_VERSION,
            "$defs": {"finding": _finding_def()},
            **_page_review_def(),
        }
    raise ValueError(f"未知 schema kind={kind!r}（可选 profile/review/finding/page_review）")


def schema_for_model(model_cls: type) -> dict[str, Any]:
    """DesignModel.model_json_schema 的分派入口。"""
    name = getattr(model_cls, "__name__", "")
    if name == "DesignProfile":
        return profile_json_schema()
    if name == "DeckDesignReview":
        return review_json_schema()
    if name == "ReviewFinding":
        return json_schema("finding")
    if name == "PageReview":
        return json_schema("page_review")
    if name == "Criterion":
        return {
            "$schema": SCHEMA_DIALECT,
            "$id": "https://pptforge.local/schema/design-criterion-v1.json",
            "title": "PPTForge Criterion",
            "x-schema-version": PROFILE_SCHEMA_VERSION,
            **_criterion_def(),
        }
    raise ValueError(f"未为模型 {name!r} 注册 JSON Schema")


def schema_bundle() -> dict[str, Any]:
    """一次导出全部公共 schema，便于外部集成做版本化校验。"""
    return {
        "schema_version": DESIGN_SCHEMA_VERSION,
        "profile_schema_version": PROFILE_SCHEMA_VERSION,
        "schemas": {
            "profile": copy.deepcopy(profile_json_schema()),
            "review": copy.deepcopy(review_json_schema()),
            "finding": copy.deepcopy(json_schema("finding")),
            "page_review": copy.deepcopy(json_schema("page_review")),
        },
    }
