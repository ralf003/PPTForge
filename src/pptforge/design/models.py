"""设计评审数据模型：profile / finding / page / deck review / critic result。

说明：origin/main 的 pyproject.toml 未声明 pydantic（且本卡禁止改依赖/C0），
因此这里用标准库 dataclass 实现与 pydantic 严格模型等价的契约：
- 构造时立即校验（类型/范围/未知字段/权重和/红线引用/catalog 规则）；
- `model_validate` / `model_validate_json` / `model_dump` / `model_dump_json` /
  `model_json_schema` 与 pydantic v2 命名对齐；
- schema_version 显式写入 profile 与 review JSON，未知版本显式报错。
"""

from __future__ import annotations

import json
import re
from collections.abc import Mapping
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any, Self

from pptforge.design.errors import DesignValidationError
from pptforge.design.rules import (
    KNOWN_RULE_IDS,
    REQUIRED_AI_SLOP_RULE_IDS,
    REQUIRED_REDLINE_RULE_IDS,
)
from pptforge.design.validation import (
    ensure_bool,
    ensure_float,
    ensure_int,
    ensure_keys,
    ensure_mapping,
    ensure_sequence,
    ensure_str,
    sanitize_json_value,
)

DIMENSIONS: tuple[str, ...] = (
    "hierarchy",
    "layout",
    "typography",
    "color",
    "content",
    "consistency",
    "craft",
)

SEVERITIES: tuple[str, ...] = ("redline", "critical", "warning", "info")
SEVERITY_ORDER: dict[str, int] = {name: idx for idx, name in enumerate(SEVERITIES)}

VERDICTS: tuple[str, ...] = ("pass", "fail", "needs_human")

ELEMENT_KINDS: tuple[str, ...] = (
    "text",
    "shape",
    "line",
    "picture",
    "table",
    "chart",
    "other",
)

DESIGN_SCHEMA_VERSION = 1
PROFILE_SCHEMA_VERSION = 1
REPLAY_SCHEMA_VERSION = 1

DEFAULT_PROFILE_ID = "consulting"

_RULE_ID_RE = re.compile(r"^[A-Z]{2,8}[0-9]{3}$")
_PROFILE_ID_RE = re.compile(r"^[a-z][a-z0-9_-]*$")
_SEMVER_RE = re.compile(r"^[0-9]+\.[0-9]+\.[0-9]+$")
_SHA256_RE = re.compile(r"^[0-9a-f]{64}$")
_HEX_RE = re.compile(r"^[0-9A-Fa-f]{6}$")


def _validate_str_list(
    value: object, field_name: str, *, allow_empty_list: bool = True
) -> list[str]:
    seq = ensure_sequence(value, field_name)
    if not allow_empty_list and len(seq) == 0:
        raise DesignValidationError("数组不能为空", field=field_name)
    out: list[str] = []
    for idx, item in enumerate(seq):
        out.append(ensure_str(item, f"{field_name}[{idx}]"))
    return out


class DesignModel:
    """标准库严格模型基类（pydantic 风格 API）。"""

    def __post_init__(self) -> None:
        self.validate()

    def validate(self) -> None:  # pragma: no cover - 子类必须覆盖
        raise NotImplementedError

    def to_dict(self) -> dict[str, Any]:  # pragma: no cover - 子类必须覆盖
        raise NotImplementedError

    def model_dump(self) -> dict[str, Any]:
        return self.to_dict()

    def model_dump_json(self, *, indent: int = 2) -> str:
        return json.dumps(self.to_dict(), ensure_ascii=False, indent=indent)

    def to_json(self, *, indent: int = 2) -> str:
        return self.model_dump_json(indent=indent)

    @classmethod
    def from_dict(cls, data: Mapping[str, Any]) -> Self:  # pragma: no cover
        raise NotImplementedError

    @classmethod
    def model_validate(cls, data: Mapping[str, Any]) -> Self:
        if not isinstance(data, Mapping):
            raise DesignValidationError("顶层必须是对象（mapping）")
        return cls.from_dict(data)

    @classmethod
    def model_validate_json(cls, text: str) -> Self:
        try:
            data = json.loads(text)
        except (json.JSONDecodeError, TypeError) as exc:
            raise DesignValidationError("不是合法 JSON") from exc
        if not isinstance(data, Mapping):
            raise DesignValidationError("JSON 顶层必须是对象")
        return cls.from_dict(data)

    @classmethod
    def model_json_schema(cls) -> dict[str, Any]:
        from pptforge.design.schema import schema_for_model

        return schema_for_model(cls)


# ---------------------------------------------------------------------------
# Profile 子模型
# ---------------------------------------------------------------------------


@dataclass
class DimensionDefinition(DesignModel):
    id: str
    name: str
    description: str

    def validate(self) -> None:
        ensure_str(self.id, "id")
        if self.id not in DIMENSIONS:
            raise DesignValidationError(
                f"未知维度 {self.id!r}，可选 {DIMENSIONS}", field="id"
            )
        ensure_str(self.name, "name")
        ensure_str(self.description, "description")

    def to_dict(self) -> dict[str, Any]:
        return {"id": self.id, "name": self.name, "description": self.description}

    @classmethod
    def from_dict(cls, data: Mapping[str, Any]) -> Self:
        ensure_keys(
            data,
            "dimension",
            required=("id", "name", "description"),
            allowed=("id", "name", "description"),
        )
        return cls(
            id=ensure_str(data["id"], "dimension.id"),
            name=ensure_str(data["name"], "dimension.name"),
            description=ensure_str(data["description"], "dimension.description"),
        )


@dataclass
class ScoringAnchor(DesignModel):
    score: float
    descriptor: str

    def validate(self) -> None:
        ensure_float(self.score, "score", minimum=0.0, maximum=100.0)
        ensure_str(self.descriptor, "descriptor")

    def to_dict(self) -> dict[str, Any]:
        return {"score": self.score, "descriptor": self.descriptor}

    @classmethod
    def from_dict(cls, data: Mapping[str, Any]) -> Self:
        ensure_keys(
            data,
            "anchor",
            required=("score", "descriptor"),
            allowed=("score", "descriptor"),
        )
        return cls(
            score=ensure_float(data["score"], "anchor.score", minimum=0.0, maximum=100.0),
            descriptor=ensure_str(data["descriptor"], "anchor.descriptor"),
        )


@dataclass
class Criterion(DesignModel):
    id: str
    dimension: str
    name: str
    description: str
    positive_rule: str
    scoring_anchors: list[ScoringAnchor]
    redline_rule_ids: list[str] = field(default_factory=list)

    def validate(self) -> None:
        ensure_str(self.id, "id")
        ensure_str(self.dimension, "dimension")
        if self.dimension not in DIMENSIONS:
            raise DesignValidationError(
                f"未知维度 {self.dimension!r}，可选 {DIMENSIONS}", field="dimension"
            )
        ensure_str(self.name, "name")
        ensure_str(self.description, "description")
        ensure_str(self.positive_rule, "positive_rule")
        anchors = ensure_sequence(self.scoring_anchors, "scoring_anchors")
        if len(anchors) < 2:
            raise DesignValidationError("评分锚点至少需要 2 个", field="scoring_anchors")
        seen_scores: list[float] = []
        for idx, anchor in enumerate(anchors):
            if not isinstance(anchor, ScoringAnchor):
                raise DesignValidationError(
                    "必须是 ScoringAnchor", field=f"scoring_anchors[{idx}]"
                )
            seen_scores.append(anchor.score)
        if len(set(seen_scores)) != len(seen_scores):
            raise DesignValidationError("评分锚点分数不得重复", field="scoring_anchors")
        if seen_scores != sorted(seen_scores, reverse=True):
            raise DesignValidationError(
                "评分锚点必须按分数从高到低排列", field="scoring_anchors"
            )
        for idx, rule_id in enumerate(
            _validate_str_list(self.redline_rule_ids, "redline_rule_ids")
        ):
            if rule_id not in KNOWN_RULE_IDS:
                raise DesignValidationError(
                    f"未知规则码 {rule_id!r}", field=f"redline_rule_ids[{idx}]"
                )

    def to_dict(self) -> dict[str, Any]:
        return {
            "id": self.id,
            "dimension": self.dimension,
            "name": self.name,
            "description": self.description,
            "positive_rule": self.positive_rule,
            "scoring_anchors": [anchor.to_dict() for anchor in self.scoring_anchors],
            "redline_rule_ids": list(self.redline_rule_ids),
        }

    @classmethod
    def from_dict(cls, data: Mapping[str, Any]) -> Self:
        allowed = (
            "id",
            "dimension",
            "name",
            "description",
            "positive_rule",
            "scoring_anchors",
            "redline_rule_ids",
        )
        required = allowed[:-1]
        ensure_keys(data, "criterion", required=required, allowed=allowed)
        raw_anchors = ensure_sequence(data["scoring_anchors"], "criterion.scoring_anchors")
        anchors = [
            ScoringAnchor.from_dict(ensure_mapping(item, f"criterion.scoring_anchors[{idx}]"))
            for idx, item in enumerate(raw_anchors)
        ]
        raw_redlines = data.get("redline_rule_ids", [])
        redlines = _validate_str_list(raw_redlines, "criterion.redline_rule_ids")
        return cls(
            id=ensure_str(data["id"], "criterion.id"),
            dimension=ensure_str(data["dimension"], "criterion.dimension"),
            name=ensure_str(data["name"], "criterion.name"),
            description=ensure_str(data["description"], "criterion.description"),
            positive_rule=ensure_str(data["positive_rule"], "criterion.positive_rule"),
            scoring_anchors=anchors,
            redline_rule_ids=redlines,
        )


@dataclass
class AiSlopRule(DesignModel):
    rule_id: str
    name: str
    description: str
    severity: str = "redline"
    heuristic_check: bool = True

    def validate(self) -> None:
        for attr in ("rule_id", "name", "description", "severity"):
            ensure_str(getattr(self, attr), attr)
        if self.severity not in SEVERITIES:
            raise DesignValidationError(
                f"未知 severity {self.severity!r}，可选 {SEVERITIES}", field="severity"
            )
        if self.rule_id not in KNOWN_RULE_IDS:
            raise DesignValidationError(f"未知规则码 {self.rule_id!r}", field="rule_id")
        ensure_bool(self.heuristic_check, "heuristic_check")

    def to_dict(self) -> dict[str, Any]:
        return {
            "rule_id": self.rule_id,
            "name": self.name,
            "description": self.description,
            "severity": self.severity,
            "heuristic_check": self.heuristic_check,
        }

    @classmethod
    def from_dict(cls, data: Mapping[str, Any]) -> Self:
        allowed = ("rule_id", "name", "description", "severity", "heuristic_check")
        ensure_keys(
            data,
            "ai_slop_banned",
            required=("rule_id", "name", "description"),
            allowed=allowed,
        )
        return cls(
            rule_id=ensure_str(data["rule_id"], "ai_slop_banned.rule_id"),
            name=ensure_str(data["name"], "ai_slop_banned.name"),
            description=ensure_str(data["description"], "ai_slop_banned.description"),
            severity=ensure_str(data.get("severity", "redline"), "ai_slop_banned.severity"),
            heuristic_check=ensure_bool(
                data.get("heuristic_check", True), "ai_slop_banned.heuristic_check"
            ),
        )


@dataclass
class RedlineSpec(DesignModel):
    rule_id: str
    name: str
    description: str

    def validate(self) -> None:
        ensure_str(self.rule_id, "rule_id")
        ensure_str(self.name, "name")
        ensure_str(self.description, "description")
        if self.rule_id not in KNOWN_RULE_IDS:
            raise DesignValidationError(f"未知规则码 {self.rule_id!r}", field="rule_id")

    def to_dict(self) -> dict[str, Any]:
        return {
            "rule_id": self.rule_id,
            "name": self.name,
            "description": self.description,
        }

    @classmethod
    def from_dict(cls, data: Mapping[str, Any]) -> Self:
        ensure_keys(
            data,
            "redline",
            required=("rule_id", "name", "description"),
            allowed=("rule_id", "name", "description"),
        )
        return cls(
            rule_id=ensure_str(data["rule_id"], "redline.rule_id"),
            name=ensure_str(data["name"], "redline.name"),
            description=ensure_str(data["description"], "redline.description"),
        )


@dataclass
class LayoutConstraints(DesignModel):
    max_elements_per_page: int = 16
    max_text_chars_per_page: int = 420
    max_title_chars: int = 36
    max_same_layout_ratio: float = 0.85
    allow_rounded_cards: bool = True
    allow_decorative_bars: bool = False
    allow_title_underline: bool = False
    allow_emoji_icons: bool = False
    diagram_min_primitives: int = 4
    diagram_density_multiplier: float = 4.0

    def validate(self) -> None:
        ensure_int(self.max_elements_per_page, "max_elements_per_page", minimum=1, maximum=200)
        ensure_int(
            self.max_text_chars_per_page, "max_text_chars_per_page", minimum=1, maximum=10000
        )
        ensure_int(self.max_title_chars, "max_title_chars", minimum=1, maximum=500)
        ensure_float(
            self.max_same_layout_ratio,
            "max_same_layout_ratio",
            exclusive_minimum=0.0,
            maximum=1.0,
        )
        for attr in (
            "allow_rounded_cards",
            "allow_decorative_bars",
            "allow_title_underline",
            "allow_emoji_icons",
        ):
            ensure_bool(getattr(self, attr), attr)
        ensure_int(
            self.diagram_min_primitives,
            "diagram_min_primitives",
            minimum=1,
            maximum=500,
        )
        ensure_float(
            self.diagram_density_multiplier,
            "diagram_density_multiplier",
            minimum=1.0,
            maximum=10.0,
        )

    def to_dict(self) -> dict[str, Any]:
        return {
            "max_elements_per_page": self.max_elements_per_page,
            "max_text_chars_per_page": self.max_text_chars_per_page,
            "max_title_chars": self.max_title_chars,
            "max_same_layout_ratio": self.max_same_layout_ratio,
            "allow_rounded_cards": self.allow_rounded_cards,
            "allow_decorative_bars": self.allow_decorative_bars,
            "allow_title_underline": self.allow_title_underline,
            "allow_emoji_icons": self.allow_emoji_icons,
            "diagram_min_primitives": self.diagram_min_primitives,
            "diagram_density_multiplier": self.diagram_density_multiplier,
        }

    @classmethod
    def from_dict(cls, data: Mapping[str, Any]) -> Self:
        allowed = (
            "max_elements_per_page",
            "max_text_chars_per_page",
            "max_title_chars",
            "max_same_layout_ratio",
            "allow_rounded_cards",
            "allow_decorative_bars",
            "allow_title_underline",
            "allow_emoji_icons",
            "diagram_min_primitives",
            "diagram_density_multiplier",
        )
        ensure_keys(data, "layout_constraints", allowed=allowed)
        defaults = cls()
        return cls(
            max_elements_per_page=ensure_int(
                data.get("max_elements_per_page", defaults.max_elements_per_page),
                "layout_constraints.max_elements_per_page",
                minimum=1,
                maximum=200,
            ),
            max_text_chars_per_page=ensure_int(
                data.get("max_text_chars_per_page", defaults.max_text_chars_per_page),
                "layout_constraints.max_text_chars_per_page",
                minimum=1,
                maximum=10000,
            ),
            max_title_chars=ensure_int(
                data.get("max_title_chars", defaults.max_title_chars),
                "layout_constraints.max_title_chars",
                minimum=1,
                maximum=500,
            ),
            max_same_layout_ratio=ensure_float(
                data.get("max_same_layout_ratio", defaults.max_same_layout_ratio),
                "layout_constraints.max_same_layout_ratio",
                exclusive_minimum=0.0,
                maximum=1.0,
            ),
            allow_rounded_cards=ensure_bool(
                data.get("allow_rounded_cards", defaults.allow_rounded_cards),
                "layout_constraints.allow_rounded_cards",
            ),
            allow_decorative_bars=ensure_bool(
                data.get("allow_decorative_bars", defaults.allow_decorative_bars),
                "layout_constraints.allow_decorative_bars",
            ),
            allow_title_underline=ensure_bool(
                data.get("allow_title_underline", defaults.allow_title_underline),
                "layout_constraints.allow_title_underline",
            ),
            allow_emoji_icons=ensure_bool(
                data.get("allow_emoji_icons", defaults.allow_emoji_icons),
                "layout_constraints.allow_emoji_icons",
            ),
            diagram_min_primitives=ensure_int(
                data.get("diagram_min_primitives", defaults.diagram_min_primitives),
                "layout_constraints.diagram_min_primitives",
                minimum=1,
                maximum=500,
            ),
            diagram_density_multiplier=ensure_float(
                data.get(
                    "diagram_density_multiplier", defaults.diagram_density_multiplier
                ),
                "layout_constraints.diagram_density_multiplier",
                minimum=1.0,
                maximum=10.0,
            ),
        )


@dataclass
class TypographyConstraints(DesignModel):
    allowed_fonts: list[str]
    min_font_pt: int = 13
    min_body_pt: int = 18
    min_title_pt: int = 24
    min_title_body_ratio: float = 1.25
    max_font_families: int = 1
    font_size_mode: str = "projection"
    reading_min_font_pt: float = 9.0

    def effective_min_font_pt(self) -> float:
        if self.font_size_mode == "reading":
            return float(self.reading_min_font_pt)
        return float(self.min_font_pt)

    def validate(self) -> None:
        _validate_str_list(self.allowed_fonts, "allowed_fonts", allow_empty_list=False)
        min_font = ensure_int(self.min_font_pt, "min_font_pt", minimum=1, maximum=200)
        min_body = ensure_int(self.min_body_pt, "min_body_pt", minimum=1, maximum=200)
        min_title = ensure_int(self.min_title_pt, "min_title_pt", minimum=1, maximum=200)
        if min_body < min_font:
            raise DesignValidationError("min_body_pt 不得小于 min_font_pt", field="min_body_pt")
        if min_title < min_font:
            raise DesignValidationError("min_title_pt 不得小于 min_font_pt", field="min_title_pt")
        ensure_float(
            self.min_title_body_ratio,
            "min_title_body_ratio",
            minimum=0.5,
            maximum=5.0,
        )
        ensure_int(self.max_font_families, "max_font_families", minimum=1, maximum=10)
        if self.font_size_mode not in ("projection", "reading"):
            raise DesignValidationError(
                "font_size_mode 必须是 projection 或 reading", field="font_size_mode"
            )
        ensure_float(
            self.reading_min_font_pt,
            "reading_min_font_pt",
            exclusive_minimum=0.0,
            maximum=200.0,
        )

    def to_dict(self) -> dict[str, Any]:
        return {
            "allowed_fonts": list(self.allowed_fonts),
            "min_font_pt": self.min_font_pt,
            "min_body_pt": self.min_body_pt,
            "min_title_pt": self.min_title_pt,
            "min_title_body_ratio": self.min_title_body_ratio,
            "max_font_families": self.max_font_families,
            "font_size_mode": self.font_size_mode,
            "reading_min_font_pt": self.reading_min_font_pt,
        }

    @classmethod
    def from_dict(cls, data: Mapping[str, Any]) -> Self:
        allowed = (
            "allowed_fonts",
            "min_font_pt",
            "min_body_pt",
            "min_title_pt",
            "min_title_body_ratio",
            "max_font_families",
            "font_size_mode",
            "reading_min_font_pt",
        )
        ensure_keys(data, "typography_constraints", required=("allowed_fonts",), allowed=allowed)
        fonts = _validate_str_list(
            data["allowed_fonts"], "typography_constraints.allowed_fonts", allow_empty_list=False
        )
        return cls(
            allowed_fonts=fonts,
            min_font_pt=ensure_int(
                data.get("min_font_pt", 13),
                "typography_constraints.min_font_pt",
                minimum=1,
                maximum=200,
            ),
            min_body_pt=ensure_int(
                data.get("min_body_pt", 18),
                "typography_constraints.min_body_pt",
                minimum=1,
                maximum=200,
            ),
            min_title_pt=ensure_int(
                data.get("min_title_pt", 24),
                "typography_constraints.min_title_pt",
                minimum=1,
                maximum=200,
            ),
            min_title_body_ratio=ensure_float(
                data.get("min_title_body_ratio", 1.25),
                "typography_constraints.min_title_body_ratio",
                minimum=0.5,
                maximum=5.0,
            ),
            max_font_families=ensure_int(
                data.get("max_font_families", 1),
                "typography_constraints.max_font_families",
                minimum=1,
                maximum=10,
            ),
            font_size_mode=ensure_str(
                data.get("font_size_mode", "projection"),
                "typography_constraints.font_size_mode",
            ),
            reading_min_font_pt=ensure_float(
                data.get("reading_min_font_pt", 9.0),
                "typography_constraints.reading_min_font_pt",
                exclusive_minimum=0.0,
                maximum=200.0,
            ),
        )


@dataclass
class ColorConstraints(DesignModel):
    min_contrast_body: float = 4.5
    min_contrast_large: float = 3.0
    max_accent_colors: int = 3

    def validate(self) -> None:
        body = ensure_float(
            self.min_contrast_body, "min_contrast_body", minimum=1.0, maximum=21.0
        )
        large = ensure_float(
            self.min_contrast_large, "min_contrast_large", minimum=1.0, maximum=21.0
        )
        if large > body:
            raise DesignValidationError(
                "min_contrast_large 不得高于 min_contrast_body", field="min_contrast_large"
            )
        ensure_int(self.max_accent_colors, "max_accent_colors", minimum=1, maximum=12)

    def to_dict(self) -> dict[str, Any]:
        return {
            "min_contrast_body": self.min_contrast_body,
            "min_contrast_large": self.min_contrast_large,
            "max_accent_colors": self.max_accent_colors,
        }

    @classmethod
    def from_dict(cls, data: Mapping[str, Any]) -> Self:
        allowed = ("min_contrast_body", "min_contrast_large", "max_accent_colors")
        ensure_keys(data, "color_constraints", allowed=allowed)
        return cls(
            min_contrast_body=ensure_float(
                data.get("min_contrast_body", 4.5),
                "color_constraints.min_contrast_body",
                minimum=1.0,
                maximum=21.0,
            ),
            min_contrast_large=ensure_float(
                data.get("min_contrast_large", 3.0),
                "color_constraints.min_contrast_large",
                minimum=1.0,
                maximum=21.0,
            ),
            max_accent_colors=ensure_int(
                data.get("max_accent_colors", 3),
                "color_constraints.max_accent_colors",
                minimum=1,
                maximum=12,
            ),
        )


@dataclass
class Thresholds(DesignModel):
    pass_score: float = 75.0
    min_confidence: float = 0.7
    disagreement_spread: float = 18.0
    max_critical: int = 0

    def validate(self) -> None:
        ensure_float(self.pass_score, "pass_score", exclusive_minimum=0.0, maximum=100.0)
        ensure_float(
            self.min_confidence,
            "min_confidence",
            exclusive_minimum=0.0,
            maximum=1.0,
        )
        ensure_float(
            self.disagreement_spread,
            "disagreement_spread",
            exclusive_minimum=0.0,
            maximum=100.0,
        )
        ensure_int(self.max_critical, "max_critical", minimum=0, maximum=1000)

    def to_dict(self) -> dict[str, Any]:
        return {
            "pass_score": self.pass_score,
            "min_confidence": self.min_confidence,
            "disagreement_spread": self.disagreement_spread,
            "max_critical": self.max_critical,
        }

    @classmethod
    def from_dict(cls, data: Mapping[str, Any]) -> Self:
        allowed = ("pass_score", "min_confidence", "disagreement_spread", "max_critical")
        ensure_keys(data, "thresholds", allowed=allowed)
        return cls(
            pass_score=ensure_float(
                data.get("pass_score", 75.0),
                "thresholds.pass_score",
                exclusive_minimum=0.0,
                maximum=100.0,
            ),
            min_confidence=ensure_float(
                data.get("min_confidence", 0.7),
                "thresholds.min_confidence",
                exclusive_minimum=0.0,
                maximum=1.0,
            ),
            disagreement_spread=ensure_float(
                data.get("disagreement_spread", 18.0),
                "thresholds.disagreement_spread",
                exclusive_minimum=0.0,
                maximum=100.0,
            ),
            max_critical=ensure_int(
                data.get("max_critical", 0),
                "thresholds.max_critical",
                minimum=0,
                maximum=1000,
            ),
        )


@dataclass
class EvaluationMetadata(DesignModel):
    rubric_version: str
    calibration: str
    human_signoff_required: bool = True
    notes: list[str] = field(default_factory=list)

    def validate(self) -> None:
        ensure_str(self.rubric_version, "rubric_version")
        ensure_str(self.calibration, "calibration")
        ensure_bool(self.human_signoff_required, "human_signoff_required")
        _validate_str_list(self.notes, "notes")

    def to_dict(self) -> dict[str, Any]:
        return {
            "rubric_version": self.rubric_version,
            "calibration": self.calibration,
            "human_signoff_required": self.human_signoff_required,
            "notes": list(self.notes),
        }

    @classmethod
    def from_dict(cls, data: Mapping[str, Any]) -> Self:
        allowed = ("rubric_version", "calibration", "human_signoff_required", "notes")
        ensure_keys(
            data,
            "evaluation",
            required=("rubric_version", "calibration"),
            allowed=allowed,
        )
        return cls(
            rubric_version=ensure_str(data["rubric_version"], "evaluation.rubric_version"),
            calibration=ensure_str(data["calibration"], "evaluation.calibration"),
            human_signoff_required=ensure_bool(
                data.get("human_signoff_required", True),
                "evaluation.human_signoff_required",
            ),
            notes=_validate_str_list(data.get("notes", []), "evaluation.notes"),
        )


@dataclass
class DesignProfile(DesignModel):
    profile_id: str
    version: str
    display_name: str
    description: str
    dimensions: list[DimensionDefinition]
    weights: dict[str, float]
    criteria: list[Criterion]
    positive_rules: list[str]
    ai_slop_banned: list[AiSlopRule]
    redlines: list[RedlineSpec]
    thresholds: Thresholds
    layout_constraints: LayoutConstraints
    typography_constraints: TypographyConstraints
    color_constraints: ColorConstraints
    evaluation: EvaluationMetadata
    schema_version: int = PROFILE_SCHEMA_VERSION

    def validate(self) -> None:
        ensure_int(self.schema_version, "schema_version")
        if self.schema_version != PROFILE_SCHEMA_VERSION:
            raise DesignValidationError(
                f"不支持的 profile schema_version={self.schema_version}，"
                f"仅支持 {PROFILE_SCHEMA_VERSION}",
                field="schema_version",
            )
        ensure_str(self.profile_id, "profile_id")
        if not _PROFILE_ID_RE.match(self.profile_id):
            raise DesignValidationError(
                "profile_id 只允许小写字母、数字、下划线和连字符", field="profile_id"
            )
        ensure_str(self.version, "version")
        if not _SEMVER_RE.match(self.version):
            raise DesignValidationError("version 必须为 x.y.z 语义化版本", field="version")
        ensure_str(self.display_name, "display_name")
        ensure_str(self.description, "description")

        dims = ensure_sequence(self.dimensions, "dimensions")
        dim_ids: list[str] = []
        for idx, dim in enumerate(dims):
            if not isinstance(dim, DimensionDefinition):
                raise DesignValidationError(
                    "必须是 DimensionDefinition", field=f"dimensions[{idx}]"
                )
            dim_ids.append(dim.id)
        if len(set(dim_ids)) != len(dim_ids):
            raise DesignValidationError("维度 id 不得重复", field="dimensions")
        if set(dim_ids) != set(DIMENSIONS):
            raise DesignValidationError(
                f"dimensions 必须完整覆盖 {DIMENSIONS}", field="dimensions"
            )

        weights_map = ensure_mapping(self.weights, "weights")
        if set(weights_map.keys()) != set(DIMENSIONS):
            raise DesignValidationError(
                f"weights 键必须恰好为 {DIMENSIONS}", field="weights"
            )
        total_weight = 0.0
        for dim in DIMENSIONS:
            weight = ensure_float(
                weights_map[dim], f"weights.{dim}", exclusive_minimum=0.0, maximum=1.0
            )
            total_weight += weight
        if abs(total_weight - 1.0) > 1e-6:
            raise DesignValidationError(
                f"weights 之和必须为 1.0，当前 {total_weight:.6f}", field="weights"
            )

        criteria = ensure_sequence(self.criteria, "criteria")
        if not criteria:
            raise DesignValidationError("criteria 不得为空", field="criteria")
        criterion_ids: list[str] = []
        covered_dims: set[str] = set()
        for idx, criterion in enumerate(criteria):
            if not isinstance(criterion, Criterion):
                raise DesignValidationError("必须是 Criterion", field=f"criteria[{idx}]")
            criterion_ids.append(criterion.id)
            covered_dims.add(criterion.dimension)
        if len(set(criterion_ids)) != len(criterion_ids):
            raise DesignValidationError("criterion id 不得重复", field="criteria")
        if covered_dims != set(DIMENSIONS):
            raise DesignValidationError(
                f"criteria 必须覆盖全部维度 {DIMENSIONS}", field="criteria"
            )

        _validate_str_list(self.positive_rules, "positive_rules", allow_empty_list=False)

        slop = ensure_sequence(self.ai_slop_banned, "ai_slop_banned")
        if not slop:
            raise DesignValidationError("ai_slop_banned 不得为空", field="ai_slop_banned")
        slop_ids: list[str] = []
        slop_severities: dict[str, str] = {}
        for idx, rule in enumerate(slop):
            if not isinstance(rule, AiSlopRule):
                raise DesignValidationError("必须是 AiSlopRule", field=f"ai_slop_banned[{idx}]")
            if rule.rule_id in slop_ids:
                raise DesignValidationError(
                    f"重复的规则码 {rule.rule_id!r}", field="ai_slop_banned"
                )
            slop_ids.append(rule.rule_id)
            slop_severities[rule.rule_id] = rule.severity
        missing_slop = [rid for rid in REQUIRED_AI_SLOP_RULE_IDS if rid not in slop_ids]
        if missing_slop:
            raise DesignValidationError(
                f"AI-slop 禁用清单缺少必需规则 {missing_slop}", field="ai_slop_banned"
            )

        redlines = ensure_sequence(self.redlines, "redlines")
        if not redlines:
            raise DesignValidationError("redlines 不得为空", field="redlines")
        redline_ids: list[str] = []
        for idx, redline in enumerate(redlines):
            if not isinstance(redline, RedlineSpec):
                raise DesignValidationError("必须是 RedlineSpec", field=f"redlines[{idx}]")
            if redline.rule_id in redline_ids:
                raise DesignValidationError(
                    f"重复的红线规则码 {redline.rule_id!r}", field="redlines"
                )
            redline_ids.append(redline.rule_id)
        missing_redlines = [rid for rid in REQUIRED_REDLINE_RULE_IDS if rid not in redline_ids]
        if missing_redlines:
            raise DesignValidationError(
                f"红线缺少必需规则 {missing_redlines}", field="redlines"
            )
        for rid, severity in slop_severities.items():
            if severity == "redline" and rid not in redline_ids:
                raise DesignValidationError(
                    f"AI-slop 规则 {rid} 标为 redline 但未列入 redlines",
                    field="redlines",
                )

        for field_name, expected_type in (
            ("thresholds", Thresholds),
            ("layout_constraints", LayoutConstraints),
            ("typography_constraints", TypographyConstraints),
            ("color_constraints", ColorConstraints),
            ("evaluation", EvaluationMetadata),
        ):
            if not isinstance(getattr(self, field_name), expected_type):
                raise DesignValidationError(
                    f"必须是 {expected_type.__name__}", field=field_name
                )

    @property
    def redline_rule_ids(self) -> frozenset[str]:
        return frozenset(rule.rule_id for rule in self.redlines)

    def to_dict(self) -> dict[str, Any]:
        return {
            "schema_version": self.schema_version,
            "profile_id": self.profile_id,
            "version": self.version,
            "display_name": self.display_name,
            "description": self.description,
            "dimensions": [dim.to_dict() for dim in self.dimensions],
            "weights": {dim: self.weights[dim] for dim in DIMENSIONS},
            "criteria": [criterion.to_dict() for criterion in self.criteria],
            "positive_rules": list(self.positive_rules),
            "ai_slop_banned": [rule.to_dict() for rule in self.ai_slop_banned],
            "redlines": [redline.to_dict() for redline in self.redlines],
            "thresholds": self.thresholds.to_dict(),
            "layout_constraints": self.layout_constraints.to_dict(),
            "typography_constraints": self.typography_constraints.to_dict(),
            "color_constraints": self.color_constraints.to_dict(),
            "evaluation": self.evaluation.to_dict(),
        }

    @classmethod
    def from_dict(cls, data: Mapping[str, Any]) -> Self:
        allowed = (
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
        )
        required = allowed[1:]
        ensure_keys(data, "profile", required=required, allowed=allowed)
        schema_version = ensure_int(
            data.get("schema_version", PROFILE_SCHEMA_VERSION), "schema_version"
        )
        dims = [
            DimensionDefinition.from_dict(ensure_mapping(item, f"dimensions[{idx}]"))
            for idx, item in enumerate(ensure_sequence(data["dimensions"], "dimensions"))
        ]
        weights_raw = ensure_mapping(data["weights"], "weights")
        weights: dict[str, float] = {}
        for key, value in weights_raw.items():
            if key not in DIMENSIONS:
                raise DesignValidationError(
                    f"未知维度 {key!r}，可选 {DIMENSIONS}", field=f"weights.{key}"
                )
            weights[key] = ensure_float(value, f"weights.{key}", exclusive_minimum=0.0, maximum=1.0)
        criteria = [
            Criterion.from_dict(ensure_mapping(item, f"criteria[{idx}]"))
            for idx, item in enumerate(ensure_sequence(data["criteria"], "criteria"))
        ]
        slop = [
            AiSlopRule.from_dict(ensure_mapping(item, f"ai_slop_banned[{idx}]"))
            for idx, item in enumerate(ensure_sequence(data["ai_slop_banned"], "ai_slop_banned"))
        ]
        redlines = [
            RedlineSpec.from_dict(ensure_mapping(item, f"redlines[{idx}]"))
            for idx, item in enumerate(ensure_sequence(data["redlines"], "redlines"))
        ]
        return cls(
            schema_version=schema_version,
            profile_id=ensure_str(data["profile_id"], "profile_id"),
            version=ensure_str(data["version"], "version"),
            display_name=ensure_str(data["display_name"], "display_name"),
            description=ensure_str(data["description"], "description"),
            dimensions=dims,
            weights=weights,
            criteria=criteria,
            positive_rules=_validate_str_list(
                data["positive_rules"], "positive_rules", allow_empty_list=False
            ),
            ai_slop_banned=slop,
            redlines=redlines,
            thresholds=Thresholds.from_dict(ensure_mapping(data["thresholds"], "thresholds")),
            layout_constraints=LayoutConstraints.from_dict(
                ensure_mapping(data["layout_constraints"], "layout_constraints")
            ),
            typography_constraints=TypographyConstraints.from_dict(
                ensure_mapping(data["typography_constraints"], "typography_constraints")
            ),
            color_constraints=ColorConstraints.from_dict(
                ensure_mapping(data["color_constraints"], "color_constraints")
            ),
            evaluation=EvaluationMetadata.from_dict(
                ensure_mapping(data["evaluation"], "evaluation")
            ),
        )


# ---------------------------------------------------------------------------
# Review 模型
# ---------------------------------------------------------------------------


@dataclass
class ReviewFinding(DesignModel):
    severity: str
    dimension: str
    rule_id: str
    message: str
    actionable_fix: str
    page: int | None = None
    element: str | None = None
    evidence: str = ""

    def validate(self) -> None:
        ensure_str(self.severity, "severity")
        if self.severity not in SEVERITIES:
            raise DesignValidationError(
                f"未知 severity {self.severity!r}，可选 {SEVERITIES}", field="severity"
            )
        ensure_str(self.dimension, "dimension")
        if self.dimension not in DIMENSIONS:
            raise DesignValidationError(
                f"未知维度 {self.dimension!r}，可选 {DIMENSIONS}", field="dimension"
            )
        ensure_str(self.rule_id, "rule_id")
        if not _RULE_ID_RE.match(self.rule_id):
            raise DesignValidationError(
                "rule_id 必须匹配大写前缀+3位数字（如 TYPO001）", field="rule_id"
            )
        ensure_str(self.message, "message")
        ensure_str(self.actionable_fix, "actionable_fix")
        if self.page is not None:
            ensure_int(self.page, "page", minimum=1)
        if self.element is not None:
            ensure_str(self.element, "element")
        ensure_str(self.evidence, "evidence", allow_empty=True)

    def to_dict(self) -> dict[str, Any]:
        return {
            "severity": self.severity,
            "dimension": self.dimension,
            "rule_id": self.rule_id,
            "page": self.page,
            "element": self.element,
            "evidence": self.evidence,
            "message": self.message,
            "actionable_fix": self.actionable_fix,
        }

    @classmethod
    def from_dict(cls, data: Mapping[str, Any]) -> Self:
        allowed = (
            "severity",
            "dimension",
            "rule_id",
            "message",
            "actionable_fix",
            "page",
            "element",
            "evidence",
        )
        ensure_keys(
            data,
            "finding",
            required=("severity", "dimension", "rule_id", "message", "actionable_fix"),
            allowed=allowed,
        )
        return cls(
            severity=ensure_str(data["severity"], "finding.severity"),
            dimension=ensure_str(data["dimension"], "finding.dimension"),
            rule_id=ensure_str(data["rule_id"], "finding.rule_id"),
            message=ensure_str(data["message"], "finding.message"),
            actionable_fix=ensure_str(data["actionable_fix"], "finding.actionable_fix"),
            page=(
                None
                if data.get("page") is None
                else ensure_int(data["page"], "finding.page", minimum=1)
            ),
            element=(
                None
                if data.get("element") is None
                else ensure_str(data["element"], "finding.element")
            ),
            evidence=ensure_str(data.get("evidence", ""), "finding.evidence", allow_empty=True),
        )


def finding_sort_key(finding: ReviewFinding) -> tuple[Any, ...]:
    """确定性排序：页内优先，再按级别/规则/元素/消息；deck 级 finding 置后。"""
    return (
        0 if finding.page is not None else 1,
        finding.page if finding.page is not None else 0,
        SEVERITY_ORDER[finding.severity],
        finding.rule_id,
        finding.element or "",
        finding.message,
        finding.evidence,
    )


@dataclass
class BackendInfo(DesignModel):
    name: str
    version: str
    kind: str
    metadata: dict[str, Any] = field(default_factory=dict)

    def __post_init__(self) -> None:
        from pptforge.design.validation import redact_paths

        for attr in ("name", "version", "kind"):
            value = getattr(self, attr)
            if isinstance(value, str):
                object.__setattr__(self, attr, redact_paths(value))
        metadata = ensure_mapping(self.metadata, "metadata")
        cleaned = sanitize_json_value(dict(metadata), "metadata")
        if not isinstance(cleaned, dict):
            raise DesignValidationError("必须是对象", field="metadata")
        object.__setattr__(self, "metadata", cleaned)
        super().__post_init__()

    def validate(self) -> None:
        ensure_str(self.name, "name")
        ensure_str(self.version, "version")
        ensure_str(self.kind, "kind")
        ensure_mapping(self.metadata, "metadata")

    def to_dict(self) -> dict[str, Any]:
        return {
            "name": self.name,
            "version": self.version,
            "kind": self.kind,
            "metadata": sanitize_json_value(self.metadata, "metadata"),
        }

    @classmethod
    def from_dict(cls, data: Mapping[str, Any]) -> Self:
        allowed = ("name", "version", "kind", "metadata")
        ensure_keys(data, "backend", required=("name", "version", "kind"), allowed=allowed)
        return cls(
            name=ensure_str(data["name"], "backend.name"),
            version=ensure_str(data["version"], "backend.version"),
            kind=ensure_str(data["kind"], "backend.kind"),
            metadata=(
                {}
                if data.get("metadata") is None
                else sanitize_json_value(
                    ensure_mapping(data["metadata"], "backend.metadata"), "backend.metadata"
                )
            ),
        )


@dataclass
class CriticResult(DesignModel):
    backend: BackendInfo
    findings: list[ReviewFinding] = field(default_factory=list)
    dimension_scores: dict[str, float] = field(default_factory=dict)
    confidence: float = 0.0
    coverage: list[str] = field(default_factory=list)
    capabilities: list[str] = field(default_factory=list)
    needs_human: bool = False
    needs_human_reasons: list[str] = field(default_factory=list)
    capability_notes: list[str] = field(default_factory=list)
    errors: list[str] = field(default_factory=list)
    truncated: bool = False
    disagreements: dict[str, float] = field(default_factory=dict)
    member_backends: list[BackendInfo] = field(default_factory=list)

    def validate(self) -> None:
        if not isinstance(self.backend, BackendInfo):
            raise DesignValidationError("必须是 BackendInfo", field="backend")
        findings = ensure_sequence(self.findings, "findings")
        for idx, finding in enumerate(findings):
            if not isinstance(finding, ReviewFinding):
                raise DesignValidationError(
                    "必须是 ReviewFinding", field=f"findings[{idx}]"
                )
        scores = ensure_mapping(self.dimension_scores, "dimension_scores")
        for key, value in scores.items():
            if key not in DIMENSIONS:
                raise DesignValidationError(
                    f"未知维度 {key!r}，可选 {DIMENSIONS}",
                    field=f"dimension_scores.{key}",
                )
            ensure_float(value, f"dimension_scores.{key}", minimum=0.0, maximum=100.0)
        ensure_float(self.confidence, "confidence", minimum=0.0, maximum=1.0)
        _validate_str_list(self.coverage, "coverage")
        _validate_str_list(self.capabilities, "capabilities")
        ensure_bool(self.needs_human, "needs_human")
        _validate_str_list(self.needs_human_reasons, "needs_human_reasons")
        _validate_str_list(self.capability_notes, "capability_notes")
        _validate_str_list(self.errors, "errors")
        ensure_bool(self.truncated, "truncated")
        disagreements = ensure_mapping(self.disagreements, "disagreements")
        for key, value in disagreements.items():
            if key not in DIMENSIONS:
                raise DesignValidationError(
                    f"未知维度 {key!r}，可选 {DIMENSIONS}",
                    field=f"disagreements.{key}",
                )
            ensure_float(value, f"disagreements.{key}", minimum=0.0, maximum=100.0)
        for idx, backend in enumerate(ensure_sequence(self.member_backends, "member_backends")):
            if not isinstance(backend, BackendInfo):
                raise DesignValidationError(
                    "必须是 BackendInfo", field=f"member_backends[{idx}]"
                )

    def to_dict(self) -> dict[str, Any]:
        return {
            "backend": self.backend.to_dict(),
            "findings": [finding.to_dict() for finding in self.findings],
            "dimension_scores": {
                dim: self.dimension_scores[dim]
                for dim in DIMENSIONS
                if dim in self.dimension_scores
            },
            "confidence": self.confidence,
            "coverage": list(self.coverage),
            "capabilities": list(self.capabilities),
            "needs_human": self.needs_human,
            "needs_human_reasons": list(self.needs_human_reasons),
            "capability_notes": list(self.capability_notes),
            "errors": list(self.errors),
            "truncated": self.truncated,
            "disagreements": {
                dim: self.disagreements[dim] for dim in DIMENSIONS if dim in self.disagreements
            },
            "member_backends": [backend.to_dict() for backend in self.member_backends],
        }

    @classmethod
    def from_dict(cls, data: Mapping[str, Any]) -> Self:
        allowed = (
            "backend",
            "findings",
            "dimension_scores",
            "confidence",
            "coverage",
            "capabilities",
            "needs_human",
            "needs_human_reasons",
            "capability_notes",
            "errors",
            "truncated",
            "disagreements",
            "member_backends",
        )
        ensure_keys(data, "critic_result", required=("backend",), allowed=allowed)
        return cls(
            backend=BackendInfo.from_dict(ensure_mapping(data["backend"], "backend")),
            findings=[
                ReviewFinding.from_dict(ensure_mapping(item, f"findings[{idx}]"))
                for idx, item in enumerate(
                    ensure_sequence(data.get("findings", []), "findings")
                )
            ],
            dimension_scores=_parse_dimension_scores(
                data.get("dimension_scores", {}), "dimension_scores"
            ),
            confidence=ensure_float(
                data.get("confidence", 0.0), "confidence", minimum=0.0, maximum=1.0
            ),
            coverage=_validate_str_list(data.get("coverage", []), "coverage"),
            capabilities=_validate_str_list(data.get("capabilities", []), "capabilities"),
            needs_human=ensure_bool(data.get("needs_human", False), "needs_human"),
            needs_human_reasons=_validate_str_list(
                data.get("needs_human_reasons", []), "needs_human_reasons"
            ),
            capability_notes=_validate_str_list(
                data.get("capability_notes", []), "capability_notes"
            ),
            errors=_validate_str_list(data.get("errors", []), "errors"),
            truncated=ensure_bool(data.get("truncated", False), "truncated"),
            disagreements=_parse_spreads(data.get("disagreements", {}), "disagreements"),
            member_backends=[
                BackendInfo.from_dict(ensure_mapping(item, f"member_backends[{idx}]"))
                for idx, item in enumerate(
                    ensure_sequence(data.get("member_backends", []), "member_backends")
                )
            ],
        )


def _parse_dimension_scores(raw: object, field_name: str) -> dict[str, float]:
    mapping = ensure_mapping(raw, field_name)
    out: dict[str, float] = {}
    for key, value in mapping.items():
        if key not in DIMENSIONS:
            raise DesignValidationError(
                f"未知维度 {key!r}，可选 {DIMENSIONS}", field=f"{field_name}.{key}"
            )
        out[key] = ensure_float(value, f"{field_name}.{key}", minimum=0.0, maximum=100.0)
    return out


def _parse_spreads(raw: object, field_name: str) -> dict[str, float]:
    mapping = ensure_mapping(raw, field_name)
    out: dict[str, float] = {}
    for key, value in mapping.items():
        if key not in DIMENSIONS:
            raise DesignValidationError(
                f"未知维度 {key!r}，可选 {DIMENSIONS}", field=f"{field_name}.{key}"
            )
        out[key] = ensure_float(value, f"{field_name}.{key}", minimum=0.0, maximum=100.0)
    return out


@dataclass
class PageReview(DesignModel):
    page: int
    role: str | None = None
    score: float = 100.0
    findings: list[ReviewFinding] = field(default_factory=list)

    def validate(self) -> None:
        ensure_int(self.page, "page", minimum=1)
        if self.role is not None:
            ensure_str(self.role, "role")
        ensure_float(self.score, "score", minimum=0.0, maximum=100.0)
        for idx, finding in enumerate(ensure_sequence(self.findings, "findings")):
            if not isinstance(finding, ReviewFinding):
                raise DesignValidationError(
                    "必须是 ReviewFinding", field=f"findings[{idx}]"
                )
            if finding.page != self.page:
                raise DesignValidationError(
                    f"finding.page={finding.page} 与本页 {self.page} 不一致",
                    field=f"findings[{idx}].page",
                )

    def to_dict(self) -> dict[str, Any]:
        return {
            "page": self.page,
            "role": self.role,
            "score": self.score,
            "findings": [finding.to_dict() for finding in self.findings],
        }

    @classmethod
    def from_dict(cls, data: Mapping[str, Any]) -> Self:
        allowed = ("page", "role", "score", "findings")
        ensure_keys(data, "page_review", required=("page",), allowed=allowed)
        return cls(
            page=ensure_int(data["page"], "page_review.page", minimum=1),
            role=(
                None
                if data.get("role") is None
                else ensure_str(data["role"], "page_review.role")
            ),
            score=ensure_float(
                data.get("score", 100.0), "page_review.score", minimum=0.0, maximum=100.0
            ),
            findings=[
                ReviewFinding.from_dict(ensure_mapping(item, f"page_review.findings[{idx}]"))
                for idx, item in enumerate(
                    ensure_sequence(data.get("findings", []), "page_review.findings")
                )
            ],
        )


@dataclass
class DeckDesignReview(DesignModel):
    profile_id: str
    profile_version: str
    input_sha256: str
    slide_count: int
    dimension_scores: dict[str, float]
    total_score: float
    redlines: list[str]
    verdict: str
    confidence: float
    backend: BackendInfo
    page_reviews: list[PageReview]
    findings: list[ReviewFinding]
    needs_human_reasons: list[str] = field(default_factory=list)
    capability_notes: list[str] = field(default_factory=list)
    unassessed_dimensions: list[str] = field(default_factory=list)
    errors: list[str] = field(default_factory=list)
    truncated: bool = False
    schema_version: int = DESIGN_SCHEMA_VERSION
    appendix: dict[str, Any] | None = None

    def validate(self) -> None:
        ensure_int(self.schema_version, "schema_version")
        if self.schema_version != DESIGN_SCHEMA_VERSION:
            raise DesignValidationError(
                f"不支持的 review schema_version={self.schema_version}，"
                f"仅支持 {DESIGN_SCHEMA_VERSION}",
                field="schema_version",
            )
        ensure_str(self.profile_id, "profile_id")
        ensure_str(self.profile_version, "profile_version")
        ensure_str(self.input_sha256, "input_sha256")
        if not _SHA256_RE.match(self.input_sha256):
            raise DesignValidationError(
                "input_sha256 必须为 64 位小写十六进制", field="input_sha256"
            )
        slide_count = ensure_int(self.slide_count, "slide_count", minimum=1)
        _parse_dimension_scores(self.dimension_scores, "dimension_scores")
        ensure_float(self.total_score, "total_score", minimum=0.0, maximum=100.0)
        redlines = _validate_str_list(self.redlines, "redlines")
        if len(set(redlines)) != len(redlines):
            raise DesignValidationError("redlines 不得重复", field="redlines")
        for idx, rule_id in enumerate(redlines):
            if rule_id not in KNOWN_RULE_IDS:
                raise DesignValidationError(
                    f"未知规则码 {rule_id!r}", field=f"redlines[{idx}]"
                )
        ensure_str(self.verdict, "verdict")
        if self.verdict not in VERDICTS:
            raise DesignValidationError(
                f"未知 verdict {self.verdict!r}，可选 {VERDICTS}", field="verdict"
            )
        ensure_float(self.confidence, "confidence", minimum=0.0, maximum=1.0)
        if not isinstance(self.backend, BackendInfo):
            raise DesignValidationError("必须是 BackendInfo", field="backend")
        pages = ensure_sequence(self.page_reviews, "page_reviews")
        if len(pages) != slide_count:
            raise DesignValidationError(
                f"page_reviews 数量 {len(pages)} 与 slide_count {slide_count} 不一致",
                field="page_reviews",
            )
        for idx, page_review in enumerate(pages):
            if not isinstance(page_review, PageReview):
                raise DesignValidationError(
                    "必须是 PageReview", field=f"page_reviews[{idx}]"
                )
            if page_review.page != idx + 1:
                raise DesignValidationError(
                    f"page_reviews 页码必须为 1..{slide_count} 连续", field="page_reviews"
                )
        findings = ensure_sequence(self.findings, "findings")
        for idx, finding in enumerate(findings):
            if not isinstance(finding, ReviewFinding):
                raise DesignValidationError(
                    "必须是 ReviewFinding", field=f"findings[{idx}]"
                )
            if finding.page is not None and finding.page > slide_count:
                raise DesignValidationError(
                    f"finding.page={finding.page} 超出 slide_count={slide_count}",
                    field=f"findings[{idx}].page",
                )
        _validate_str_list(self.needs_human_reasons, "needs_human_reasons")
        _validate_str_list(self.capability_notes, "capability_notes")
        unassessed = _validate_str_list(self.unassessed_dimensions, "unassessed_dimensions")
        for idx, dim in enumerate(unassessed):
            if dim not in DIMENSIONS:
                raise DesignValidationError(
                    f"未知维度 {dim!r}", field=f"unassessed_dimensions[{idx}]"
                )
        _validate_str_list(self.errors, "errors")
        ensure_bool(self.truncated, "truncated")
        if self.appendix is not None:
            appendix_map = ensure_mapping(self.appendix, "appendix")
            cleaned_appendix = sanitize_json_value(dict(appendix_map), "appendix")
            if not isinstance(cleaned_appendix, dict):
                raise DesignValidationError("必须是对象", field="appendix")
            object.__setattr__(self, "appendix", cleaned_appendix)

    @property
    def passed(self) -> bool:
        return self.verdict == "pass"

    def to_dict(self) -> dict[str, Any]:
        payload: dict[str, Any] = {
            "schema_version": self.schema_version,
            "profile_id": self.profile_id,
            "profile_version": self.profile_version,
            "input_sha256": self.input_sha256,
            "slide_count": self.slide_count,
            "verdict": self.verdict,
            "confidence": self.confidence,
            "total_score": self.total_score,
            "dimension_scores": {
                dim: self.dimension_scores[dim]
                for dim in DIMENSIONS
                if dim in self.dimension_scores
            },
            "redlines": list(self.redlines),
            "backend": self.backend.to_dict(),
            "findings": [finding.to_dict() for finding in self.findings],
            "page_reviews": [page.to_dict() for page in self.page_reviews],
            "needs_human_reasons": list(self.needs_human_reasons),
            "capability_notes": list(self.capability_notes),
            "unassessed_dimensions": list(self.unassessed_dimensions),
            "errors": list(self.errors),
            "truncated": self.truncated,
        }
        if self.appendix is not None:
            payload["appendix"] = sanitize_json_value(self.appendix, "appendix")
        return payload

    @classmethod
    def from_dict(cls, data: Mapping[str, Any]) -> Self:
        allowed = (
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
            "appendix",
        )
        required = (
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
        )
        ensure_keys(data, "review", required=required, allowed=allowed)
        schema_version = ensure_int(data["schema_version"], "schema_version")
        if schema_version != DESIGN_SCHEMA_VERSION:
            raise DesignValidationError(
                f"不支持的 review schema_version={schema_version}，"
                f"仅支持 {DESIGN_SCHEMA_VERSION}",
                field="schema_version",
            )
        return cls(
            schema_version=schema_version,
            profile_id=ensure_str(data["profile_id"], "profile_id"),
            profile_version=ensure_str(data["profile_version"], "profile_version"),
            input_sha256=ensure_str(data["input_sha256"], "input_sha256"),
            slide_count=ensure_int(data["slide_count"], "slide_count", minimum=1),
            verdict=ensure_str(data["verdict"], "verdict"),
            confidence=ensure_float(
                data["confidence"], "confidence", minimum=0.0, maximum=1.0
            ),
            total_score=ensure_float(
                data["total_score"], "total_score", minimum=0.0, maximum=100.0
            ),
            dimension_scores=_parse_dimension_scores(
                data["dimension_scores"], "dimension_scores"
            ),
            redlines=_validate_str_list(data["redlines"], "redlines"),
            backend=BackendInfo.from_dict(ensure_mapping(data["backend"], "backend")),
            findings=[
                ReviewFinding.from_dict(ensure_mapping(item, f"findings[{idx}]"))
                for idx, item in enumerate(
                    ensure_sequence(data["findings"], "findings")
                )
            ],
            page_reviews=[
                PageReview.from_dict(ensure_mapping(item, f"page_reviews[{idx}]"))
                for idx, item in enumerate(
                    ensure_sequence(data["page_reviews"], "page_reviews")
                )
            ],
            needs_human_reasons=_validate_str_list(
                data.get("needs_human_reasons", []), "needs_human_reasons"
            ),
            capability_notes=_validate_str_list(
                data.get("capability_notes", []), "capability_notes"
            ),
            unassessed_dimensions=_validate_str_list(
                data.get("unassessed_dimensions", []), "unassessed_dimensions"
            ),
            errors=_validate_str_list(data.get("errors", []), "errors"),
            truncated=ensure_bool(data.get("truncated", False), "truncated"),
            appendix=(
                None
                if data.get("appendix") is None
                else sanitize_json_value(
                    dict(ensure_mapping(data["appendix"], "appendix")), "appendix"
                )
            ),
        )


# ---------------------------------------------------------------------------
# 结构 / 渲染特征 / 内容契约（HeuristicCritic 可注入输入）
# ---------------------------------------------------------------------------


@dataclass
class ContentContract(DesignModel):
    protected_fields: list[str] = field(default_factory=list)
    expected_notes: dict[int, str] = field(default_factory=dict)
    require_notes: bool = False

    def validate(self) -> None:
        _validate_str_list(self.protected_fields, "protected_fields")
        if not isinstance(self.expected_notes, Mapping):
            raise DesignValidationError("必须是对象（page -> note）", field="expected_notes")
        for key, value in self.expected_notes.items():
            if isinstance(key, bool) or not isinstance(key, int) or key < 1:
                raise DesignValidationError("页码必须为正整数", field="expected_notes")
            ensure_str(value, f"expected_notes[{key}]")
        ensure_bool(self.require_notes, "require_notes")

    def to_dict(self) -> dict[str, Any]:
        return {
            "protected_fields": list(self.protected_fields),
            "expected_notes": {
                str(page): self.expected_notes[page] for page in sorted(self.expected_notes)
            },
            "require_notes": self.require_notes,
        }

    @classmethod
    def from_dict(cls, data: Mapping[str, Any]) -> Self:
        allowed = ("protected_fields", "expected_notes", "require_notes")
        ensure_keys(data, "content_contract", allowed=allowed)
        raw_notes = ensure_mapping(data.get("expected_notes", {}), "expected_notes")
        expected: dict[int, str] = {}
        for key, value in raw_notes.items():
            try:
                page_no = int(key)
            except (TypeError, ValueError) as exc:
                raise DesignValidationError("页码必须为正整数", field="expected_notes") from exc
            if isinstance(key, int) and key < 1:
                raise DesignValidationError("页码必须 ≥1", field="expected_notes")
            if page_no < 1:
                raise DesignValidationError("页码必须 ≥1", field="expected_notes")
            expected[page_no] = ensure_str(value, f"expected_notes[{page_no}]")
        return cls(
            protected_fields=_validate_str_list(
                data.get("protected_fields", []), "protected_fields"
            ),
            expected_notes=expected,
            require_notes=ensure_bool(data.get("require_notes", False), "require_notes"),
        )


@dataclass
class ElementStructure(DesignModel):
    element_id: str
    kind: str = "shape"
    left_in: float | None = None
    top_in: float | None = None
    width_in: float | None = None
    height_in: float | None = None
    text: str = ""
    font_families: list[str] = field(default_factory=list)
    font_sizes_pt: list[float] = field(default_factory=list)
    is_title: bool = False
    is_rounded: bool = False
    fill_color: str | None = None

    def validate(self) -> None:
        ensure_str(self.element_id, "element_id")
        ensure_str(self.kind, "kind")
        if self.kind not in ELEMENT_KINDS:
            raise DesignValidationError(
                f"未知元素类型 {self.kind!r}，可选 {ELEMENT_KINDS}", field="kind"
            )
        for attr in ("left_in", "top_in", "width_in", "height_in"):
            value = getattr(self, attr)
            if value is not None:
                ensure_float(value, attr)
        if self.width_in is not None and self.width_in < 0:
            raise DesignValidationError("不得为负", field="width_in")
        if self.height_in is not None and self.height_in < 0:
            raise DesignValidationError("不得为负", field="height_in")
        ensure_str(self.text, "text", allow_empty=True)
        _validate_str_list(self.font_families, "font_families")
        for idx, size in enumerate(ensure_sequence(self.font_sizes_pt, "font_sizes_pt")):
            ensure_float(size, f"font_sizes_pt[{idx}]", exclusive_minimum=0.0, maximum=400.0)
        ensure_bool(self.is_title, "is_title")
        ensure_bool(self.is_rounded, "is_rounded")
        if self.fill_color is not None:
            ensure_str(self.fill_color, "fill_color")
            if not _HEX_RE.match(self.fill_color):
                raise DesignValidationError("必须是 6 位十六进制颜色", field="fill_color")

    def to_dict(self) -> dict[str, Any]:
        return {
            "element_id": self.element_id,
            "kind": self.kind,
            "left_in": self.left_in,
            "top_in": self.top_in,
            "width_in": self.width_in,
            "height_in": self.height_in,
            "text": self.text,
            "font_families": list(self.font_families),
            "font_sizes_pt": list(self.font_sizes_pt),
            "is_title": self.is_title,
            "is_rounded": self.is_rounded,
            "fill_color": self.fill_color,
        }

    @classmethod
    def from_dict(cls, data: Mapping[str, Any]) -> Self:
        allowed = (
            "element_id",
            "kind",
            "left_in",
            "top_in",
            "width_in",
            "height_in",
            "text",
            "font_families",
            "font_sizes_pt",
            "is_title",
            "is_rounded",
            "fill_color",
        )
        ensure_keys(data, "element", required=("element_id",), allowed=allowed)
        sizes: list[float] = []
        for idx, item in enumerate(
            ensure_sequence(data.get("font_sizes_pt", []), "element.font_sizes_pt")
        ):
            sizes.append(
                ensure_float(
                    item, f"element.font_sizes_pt[{idx}]", exclusive_minimum=0.0, maximum=400.0
                )
            )
        fill = data.get("fill_color")
        if fill is not None:
            fill = ensure_str(fill, "element.fill_color")
            if not _HEX_RE.match(fill):
                raise DesignValidationError(
                    "必须是 6 位十六进制颜色", field="element.fill_color"
                )
        return cls(
            element_id=ensure_str(data["element_id"], "element.element_id"),
            kind=ensure_str(data.get("kind", "shape"), "element.kind"),
            left_in=(
                None
                if data.get("left_in") is None
                else ensure_float(data["left_in"], "element.left_in")
            ),
            top_in=(
                None
                if data.get("top_in") is None
                else ensure_float(data["top_in"], "element.top_in")
            ),
            width_in=(
                None
                if data.get("width_in") is None
                else ensure_float(data["width_in"], "element.width_in", minimum=0.0)
            ),
            height_in=(
                None
                if data.get("height_in") is None
                else ensure_float(data["height_in"], "element.height_in", minimum=0.0)
            ),
            text=ensure_str(data.get("text", ""), "element.text", allow_empty=True),
            font_families=_validate_str_list(
                data.get("font_families", []), "element.font_families"
            ),
            font_sizes_pt=sizes,
            is_title=ensure_bool(data.get("is_title", False), "element.is_title"),
            is_rounded=ensure_bool(data.get("is_rounded", False), "element.is_rounded"),
            fill_color=fill,
        )


@dataclass
class PageStructure(DesignModel):
    page: int
    role: str | None = None
    elements: list[ElementStructure] = field(default_factory=list)
    notes: str = ""

    def validate(self) -> None:
        ensure_int(self.page, "page", minimum=1)
        if self.role is not None:
            ensure_str(self.role, "role")
        for idx, element in enumerate(ensure_sequence(self.elements, "elements")):
            if not isinstance(element, ElementStructure):
                raise DesignValidationError(
                    "必须是 ElementStructure", field=f"elements[{idx}]"
                )
        ensure_str(self.notes, "notes", allow_empty=True)

    def to_dict(self) -> dict[str, Any]:
        return {
            "page": self.page,
            "role": self.role,
            "elements": [element.to_dict() for element in self.elements],
            "notes": self.notes,
        }

    @classmethod
    def from_dict(cls, data: Mapping[str, Any]) -> Self:
        allowed = ("page", "role", "elements", "notes")
        ensure_keys(data, "page_structure", required=("page",), allowed=allowed)
        return cls(
            page=ensure_int(data["page"], "page_structure.page", minimum=1),
            role=(
                None
                if data.get("role") is None
                else ensure_str(data["role"], "page_structure.role")
            ),
            elements=[
                ElementStructure.from_dict(
                    ensure_mapping(item, f"page_structure.elements[{idx}]")
                )
                for idx, item in enumerate(
                    ensure_sequence(data.get("elements", []), "page_structure.elements")
                )
            ],
            notes=ensure_str(
                data.get("notes", ""), "page_structure.notes", allow_empty=True
            ),
        )


@dataclass
class DeckStructure(DesignModel):
    pages: list[PageStructure] = field(default_factory=list)
    slide_width_in: float = 13.333
    slide_height_in: float = 7.5
    source_kind: str = "structure"

    def validate(self) -> None:
        ensure_float(
            self.slide_width_in, "slide_width_in", exclusive_minimum=0.0, maximum=200.0
        )
        ensure_float(
            self.slide_height_in, "slide_height_in", exclusive_minimum=0.0, maximum=200.0
        )
        ensure_str(self.source_kind, "source_kind")
        pages = ensure_sequence(self.pages, "pages")
        if not pages:
            raise DesignValidationError("pages 不得为空（空稿需显式报错）", field="pages")
        for idx, page in enumerate(pages):
            if not isinstance(page, PageStructure):
                raise DesignValidationError(
                    "必须是 PageStructure", field=f"pages[{idx}]"
                )
            if page.page != idx + 1:
                raise DesignValidationError(
                    f"pages 页码必须从 1 连续递增，期望 {idx + 1} 得到 {page.page}",
                    field=f"pages[{idx}].page",
                )

    def to_dict(self) -> dict[str, Any]:
        return {
            "slide_width_in": self.slide_width_in,
            "slide_height_in": self.slide_height_in,
            "source_kind": self.source_kind,
            "pages": [page.to_dict() for page in self.pages],
        }

    @classmethod
    def from_dict(cls, data: Mapping[str, Any]) -> Self:
        allowed = ("pages", "slide_width_in", "slide_height_in", "source_kind")
        ensure_keys(data, "structure", required=("pages",), allowed=allowed)
        return cls(
            pages=[
                PageStructure.from_dict(ensure_mapping(item, f"pages[{idx}]"))
                for idx, item in enumerate(ensure_sequence(data["pages"], "pages"))
            ],
            slide_width_in=ensure_float(
                data.get("slide_width_in", 13.333),
                "slide_width_in",
                exclusive_minimum=0.0,
                maximum=200.0,
            ),
            slide_height_in=ensure_float(
                data.get("slide_height_in", 7.5),
                "slide_height_in",
                exclusive_minimum=0.0,
                maximum=200.0,
            ),
            source_kind=ensure_str(data.get("source_kind", "structure"), "source_kind"),
        )


@dataclass
class PageRenderFeatures(DesignModel):
    page: int
    role: str | None = None
    ink_ratio: float | None = None
    max_empty_ratio: float | None = None
    dark_full_bleed: bool = False
    empty_page: bool | None = None
    excess_whitespace: bool | None = None

    def validate(self) -> None:
        ensure_int(self.page, "page", minimum=1)
        if self.role is not None:
            ensure_str(self.role, "role")
        for attr in ("ink_ratio", "max_empty_ratio"):
            value = getattr(self, attr)
            if value is not None:
                ensure_float(value, attr, minimum=0.0, maximum=1.0)
        ensure_bool(self.dark_full_bleed, "dark_full_bleed")
        for attr in ("empty_page", "excess_whitespace"):
            value = getattr(self, attr)
            if value is not None:
                ensure_bool(value, attr)

    def to_dict(self) -> dict[str, Any]:
        return {
            "page": self.page,
            "role": self.role,
            "ink_ratio": self.ink_ratio,
            "max_empty_ratio": self.max_empty_ratio,
            "dark_full_bleed": self.dark_full_bleed,
            "empty_page": self.empty_page,
            "excess_whitespace": self.excess_whitespace,
        }

    @classmethod
    def from_dict(cls, data: Mapping[str, Any]) -> Self:
        allowed = (
            "page",
            "role",
            "ink_ratio",
            "max_empty_ratio",
            "dark_full_bleed",
            "empty_page",
            "excess_whitespace",
        )
        ensure_keys(data, "render_page", required=("page",), allowed=allowed)
        return cls(
            page=ensure_int(data["page"], "render_page.page", minimum=1),
            role=(
                None
                if data.get("role") is None
                else ensure_str(data["role"], "render_page.role")
            ),
            ink_ratio=(
                None
                if data.get("ink_ratio") is None
                else ensure_float(
                    data["ink_ratio"], "render_page.ink_ratio", minimum=0.0, maximum=1.0
                )
            ),
            max_empty_ratio=(
                None
                if data.get("max_empty_ratio") is None
                else ensure_float(
                    data["max_empty_ratio"],
                    "render_page.max_empty_ratio",
                    minimum=0.0,
                    maximum=1.0,
                )
            ),
            dark_full_bleed=ensure_bool(
                data.get("dark_full_bleed", False), "render_page.dark_full_bleed"
            ),
            empty_page=(
                None
                if data.get("empty_page") is None
                else ensure_bool(data["empty_page"], "render_page.empty_page")
            ),
            excess_whitespace=(
                None
                if data.get("excess_whitespace") is None
                else ensure_bool(
                    data["excess_whitespace"], "render_page.excess_whitespace"
                )
            ),
        )


@dataclass
class RenderFeatures(DesignModel):
    pages: list[PageRenderFeatures] = field(default_factory=list)

    def validate(self) -> None:
        pages = ensure_sequence(self.pages, "pages")
        if not pages:
            raise DesignValidationError("pages 不得为空", field="pages")
        last_page = 0
        for idx, page in enumerate(pages):
            if not isinstance(page, PageRenderFeatures):
                raise DesignValidationError(
                    "必须是 PageRenderFeatures", field=f"pages[{idx}]"
                )
            if page.page <= last_page:
                raise DesignValidationError(
                    "pages 页码必须严格递增且不重复", field=f"pages[{idx}].page"
                )
            last_page = page.page

    def to_dict(self) -> dict[str, Any]:
        return {"pages": [page.to_dict() for page in self.pages]}

    @classmethod
    def from_dict(cls, data: Mapping[str, Any]) -> Self:
        ensure_keys(data, "render_features", required=("pages",), allowed=("pages",))
        return cls(
            pages=[
                PageRenderFeatures.from_dict(
                    ensure_mapping(item, f"render_features.pages[{idx}]")
                )
                for idx, item in enumerate(
                    ensure_sequence(data["pages"], "render_features.pages")
                )
            ]
        )


@dataclass
class ReviewRequest:
    """评审器统一输入（内部结构，不直接序列化；路径仅用于读取源文件）。"""

    profile: DesignProfile
    structure: DeckStructure | None = None
    render_features: RenderFeatures | None = None
    content_contract: ContentContract = field(default_factory=ContentContract)
    roles: list[str] | None = None
    pptx_path: str | Path | None = None
    input_sha256: str | None = None
    render_paths: tuple[str | Path, ...] | None = None

