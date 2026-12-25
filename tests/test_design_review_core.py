"""AESTH-001 design review core regression tests（无 skip，离线确定性）。"""

from __future__ import annotations

import hashlib
import json
from pathlib import Path
from typing import Any

import pytest
from PIL import Image, ImageDraw
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.util import Inches, Pt

import pptforge.design.review as review_module
from pptforge.design import (
    AESTHETIC_CAPABILITY,
    DESIGN_SCHEMA_VERSION,
    DIMENSIONS,
    PROFILE_SCHEMA_VERSION,
    RULE_CATALOG,
    BackendInfo,
    CompositeCritic,
    CriticResult,
    DeckDesignReview,
    DeckStructure,
    DesignInputError,
    DesignProfile,
    DesignValidationError,
    ElementStructure,
    HeuristicCritic,
    PageRenderFeatures,
    PageStructure,
    ProfileNotFoundError,
    ProfileValidationError,
    RenderFeatures,
    ReplayError,
    ReplayVisualCritic,
    ReviewFinding,
    ReviewRequest,
    default_profile,
    extract_structure,
    json_schema,
    list_profiles,
    load_profile,
    load_profile_from_file,
    load_review_json,
    profile_json_schema,
    review_deck,
    review_json_schema,
    schema_bundle,
    validate_profile_data,
    write_review_json,
)
from pptforge.design.models import ContentContract
from pptforge.engine.fonts import set_run_font
from pptforge.engine.renderer import render_deck
from pptforge.models import Deck, Item, Page

REQUIRED_PROFILES = ("editorial", "consulting", "swiss", "technical", "executive")
REQUIRED_SLOP = ("SLOP001", "SLOP002", "SLOP003", "SLOP004", "SLOP005")


# ---------------------------------------------------------------------------
# helpers
# ---------------------------------------------------------------------------


def _sha(path: Path) -> str:
    return hashlib.sha256(path.read_bytes()).hexdigest()


def _new_prs() -> Presentation:
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    return prs


def _blank_slide(prs: Presentation, *, bg: str | None = "F4F6FA"):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    if bg is not None:
        rect = slide.shapes.add_shape(
            MSO_SHAPE.RECTANGLE, Inches(0), Inches(0), prs.slide_width, prs.slide_height
        )
        rect.fill.solid()
        rect.fill.fore_color.rgb = RGBColor.from_string(bg)
        rect.line.fill.background()
    return slide


def _add_textbox(
    slide: Any,
    *,
    left: float,
    top: float,
    width: float,
    height: float,
    text: str,
    size: float = 18.0,
    color: str = "1F2937",
    font: str = "Microsoft YaHei",
    bold: bool = False,
):
    box = slide.shapes.add_textbox(Inches(left), Inches(top), Inches(width), Inches(height))
    para = box.text_frame.paragraphs[0]
    run = para.add_run()
    run.text = text
    run.font.size = Pt(size)
    run.font.bold = bold
    run.font.color.rgb = RGBColor.from_string(color)
    set_run_font(run, font)
    return box


def _single_slide_pptx(
    tmp_path: Path,
    *,
    name: str = "deck.pptx",
    title: str = "季度增长来自留存",
    title_size: float = 32.0,
    title_font: str = "Microsoft YaHei",
    body_text: str = "留存提升 12%",
    body_size: float = 18.0,
    add: Any = None,
    notes: str = "备注：证据与口径",
) -> Path:
    prs = _new_prs()
    slide = _blank_slide(prs)
    _add_textbox(
        slide,
        left=0.8,
        top=0.5,
        width=11.5,
        height=0.9,
        text=title,
        size=title_size,
        color="0B1F3A",
        font=title_font,
        bold=True,
    )
    _add_textbox(
        slide,
        left=0.8,
        top=2.0,
        width=10.5,
        height=0.9,
        text=body_text,
        size=body_size,
    )
    if add is not None:
        add(slide)
    if notes:
        slide.notes_slide.notes_text_frame.text = notes
    path = tmp_path / name
    prs.save(str(path))
    return path


def _clean_engine_deck(tmp_path: Path) -> Path:
    out = tmp_path / "clean_engine.pptx"
    deck = Deck(
        title="季度经营复盘",
        pages=[
            Page(
                role="cover",
                skeleton="cover",
                title="季度经营复盘",
                subtitle="Growth Review",
                note="cover note",
            ),
            Page(
                role="content",
                skeleton="track",
                title="增长来自留存而非投放",
                items=[
                    Item(name="留存", desc="次月留存提升 12%", value="12%"),
                    Item(name="成本", desc="获客成本下降 8%", value="8%"),
                    Item(name="复购", desc="复购率提升 5%", value="5%"),
                ],
                claim="把资源集中到留存闭环。",
                note="evidence note",
            ),
            Page(
                role="summary",
                skeleton="summary",
                title="结论：聚焦留存闭环",
                items=[
                    Item(name="组织", desc="周会盯留存"),
                    Item(name="产品", desc="上线引导优化"),
                    Item(name="数据", desc="建立留存看板"),
                ],
                claim="90 天内验证留存提升 12%。",
                note="summary note",
            ),
        ],
    )
    render_deck(deck, out)
    return out


def _good_png(path: Path) -> Path:
    img = Image.new("RGB", (640, 360), (255, 255, 255))
    draw = ImageDraw.Draw(img)
    for row in range(4):
        for col in range(2):
            x0 = 20 + col * 310
            y0 = 20 + row * 85
            draw.rectangle([x0, y0, x0 + 290, y0 + 65], fill=(20, 60, 100))
    img.save(path)
    return path


def _blank_png(path: Path) -> Path:
    Image.new("RGB", (640, 360), (255, 255, 255)).save(path)
    return path


def _el(
    element_id: str,
    *,
    kind: str = "text",
    left: float | None = 1.0,
    top: float | None = 0.5,
    width: float | None = 8.0,
    height: float | None = 0.8,
    text: str = "",
    size: float | None = 32.0,
    fonts: tuple[str, ...] = ("Microsoft YaHei",),
    is_title: bool = True,
    is_rounded: bool = False,
) -> ElementStructure:
    return ElementStructure(
        element_id=element_id,
        kind=kind,
        left_in=left,
        top_in=top,
        width_in=width,
        height_in=height,
        text=text,
        font_families=list(fonts),
        font_sizes_pt=[] if size is None else [size],
        is_title=is_title,
        is_rounded=is_rounded,
    )


def _clean_page(
    no: int = 1,
    *,
    role: str | None = "content",
    notes: str = "备注：证据与口径",
    title: str = "季度增长来自留存",
    body: str = "留存提升 12%",
    body_fonts: tuple[str, ...] = ("Microsoft YaHei",),
    title_fonts: tuple[str, ...] = ("Microsoft YaHei",),
    title_size: float = 32.0,
    body_size: float = 18.0,
    extra: list[ElementStructure] | None = None,
) -> PageStructure:
    elements = [
        _el(
            f"p{no}-e1",
            left=0.8,
            top=0.5,
            width=11.5,
            height=0.9,
            text=title,
            size=title_size,
            fonts=title_fonts,
            is_title=True,
        ),
        _el(
            f"p{no}-e2",
            left=0.8,
            top=2.0,
            width=10.5,
            height=0.9,
            text=body,
            size=body_size,
            fonts=body_fonts,
            is_title=False,
        ),
    ]
    if extra:
        elements.extend(extra)
    return PageStructure(page=no, role=role, elements=elements, notes=notes)


def _clean_structure(count: int = 1, *, roles: list[str] | None = None) -> DeckStructure:
    pages = [
        _clean_page(i, role=roles[i - 1] if roles is not None else "content")
        for i in range(1, count + 1)
    ]
    return DeckStructure(pages=pages, source_kind="injected")


def _review_finding(
    rule_id: str = "VIS001",
    *,
    severity: str | None = None,
    page: int | None = 1,
    element: str | None = "p1-e1",
    message: str | None = None,
    evidence: str = "evidence",
    actionable_fix: str | None = None,
) -> ReviewFinding:
    info = RULE_CATALOG[rule_id]
    return ReviewFinding(
        severity=severity or info.default_severity,
        dimension=info.dimension,
        rule_id=rule_id,
        message=message or f"{rule_id} finding",
        actionable_fix=actionable_fix or info.actionable_fix,
        page=page,
        element=element,
        evidence=evidence,
    )


def _replay_finding(rule_id: str = "VIS001", **overrides: Any) -> dict[str, Any]:
    info = RULE_CATALOG[rule_id]
    data: dict[str, Any] = {
        "severity": info.default_severity,
        "dimension": info.dimension,
        "rule_id": rule_id,
        "page": 1,
        "element": "p1-e1",
        "evidence": "evidence",
        "message": "message",
        "actionable_fix": "fix",
    }
    data.update(overrides)
    return data


def _replay_payload(**overrides: Any) -> dict[str, Any]:
    payload: dict[str, Any] = {
        "schema_version": 1,
        "status": "ok",
        "critic": {"name": "expert-replay", "version": "1.0.0", "kind": "expert"},
        "confidence": 0.9,
        "dimension_scores": {dim: 90.0 for dim in DIMENSIONS},
        "findings": [],
        "capabilities": ["visual_aesthetics", "visual_craft"],
    }
    payload.update(overrides)
    return payload


class _StaticCritic:
    def __init__(
        self,
        name: str,
        result: CriticResult | None = None,
        *,
        error: Exception | None = None,
    ) -> None:
        self._name = name
        self._result = result
        self._error = error

    @property
    def name(self) -> str:
        return self._name

    def critique(self, request: ReviewRequest) -> CriticResult:
        _ = request
        if self._error is not None:
            raise self._error
        assert self._result is not None
        return self._result


def _static_result(
    name: str = "fake-critic",
    *,
    scores: dict[str, float] | None = None,
    confidence: float = 0.9,
    findings: list[ReviewFinding] | None = None,
    capabilities: tuple[str, ...] = ("visual_aesthetics",),
    needs_human: bool = False,
    reasons: list[str] | None = None,
) -> CriticResult:
    return CriticResult(
        backend=BackendInfo(name=name, version="1.0.0", kind="fake", metadata={}),
        findings=list(findings or []),
        dimension_scores=dict(scores if scores is not None else {d: 90.0 for d in DIMENSIONS}),
        confidence=confidence,
        coverage=list(DIMENSIONS),
        capabilities=list(capabilities),
        needs_human=needs_human,
        needs_human_reasons=list(reasons or []),
    )


def _all_keys(value: Any) -> set[str]:
    keys: set[str] = set()
    if isinstance(value, dict):
        for key, item in value.items():
            keys.add(str(key))
            keys.update(_all_keys(item))
    elif isinstance(value, list):
        for item in value:
            keys.update(_all_keys(item))
    return keys


def _all_strings(value: Any) -> list[str]:
    if isinstance(value, str):
        return [value]
    if isinstance(value, dict):
        out: list[str] = []
        for key, item in value.items():
            out.append(str(key))
            out.extend(_all_strings(item))
        return out
    if isinstance(value, list):
        out = []
        for item in value:
            out.extend(_all_strings(item))
        return out
    return []


# ---------------------------------------------------------------------------
# models / serialization / schema
# ---------------------------------------------------------------------------


def test_review_finding_validation_and_serialization() -> None:
    finding = ReviewFinding(
        severity="warning",
        dimension="hierarchy",
        rule_id="VIS001",
        message="视觉层级偏弱",
        actionable_fix="明确唯一焦点",
        page=2,
        element="p2-e1",
        evidence="层级证据",
    )
    data = finding.to_dict()
    assert list(data) == [
        "severity",
        "dimension",
        "rule_id",
        "page",
        "element",
        "evidence",
        "message",
        "actionable_fix",
    ]
    assert ReviewFinding.model_validate_json(finding.model_dump_json()) == finding
    assert ReviewFinding.from_dict(data) == finding

    bad_kwargs: list[dict[str, Any]] = [
        {"severity": "fatal", "dimension": "hierarchy", "rule_id": "VIS001"},
        {"severity": "warning", "dimension": "vibe", "rule_id": "VIS001"},
        {"severity": "warning", "dimension": "hierarchy", "rule_id": "bad"},
        {"severity": "warning", "dimension": "hierarchy", "rule_id": "VIS001", "page": 0},
        {"severity": "warning", "dimension": "hierarchy", "rule_id": "VIS001", "message": ""},
        {
            "severity": "warning",
            "dimension": "hierarchy",
            "rule_id": "VIS001",
            "actionable_fix": "",
        },
    ]
    for extra in bad_kwargs:
        payload = {
            "severity": "warning",
            "dimension": "hierarchy",
            "rule_id": "VIS001",
            "message": "m",
            "actionable_fix": "fix",
            **extra,
        }
        with pytest.raises(DesignValidationError):
            ReviewFinding.from_dict(payload)

    missing_fix = data.copy()
    missing_fix.pop("actionable_fix")
    with pytest.raises(DesignValidationError):
        ReviewFinding.from_dict(missing_fix)
    extra_key = {**data, "unknown": 1}
    with pytest.raises(DesignValidationError):
        ReviewFinding.from_dict(extra_key)
    with pytest.raises(DesignValidationError):
        ReviewFinding.model_validate_json("{not json")


def test_profile_models_schema_and_roundtrip() -> None:
    profile = default_profile()
    assert profile.schema_version == PROFILE_SCHEMA_VERSION
    assert sum(profile.weights.values()) == pytest.approx(1.0)
    assert set(profile.weights) == set(DIMENSIONS)
    assert {dim.id for dim in profile.dimensions} == set(DIMENSIONS)
    assert {criterion.dimension for criterion in profile.criteria} == set(DIMENSIONS)
    assert all(len(criterion.scoring_anchors) >= 2 for criterion in profile.criteria)
    assert profile.evaluation.human_signoff_required is True
    assert profile.evaluation.calibration

    roundtrip = DesignProfile.model_validate_json(profile.model_dump_json())
    assert roundtrip == profile
    schema = profile.model_json_schema()
    assert schema["x-schema-version"] == PROFILE_SCHEMA_VERSION
    assert set(schema["required"]) <= set(profile.to_dict().keys())
    assert schema == profile_json_schema()

    with pytest.raises(DesignValidationError):
        DesignProfile.model_validate_json("{not json")


def test_builtin_profiles_assets_and_versioning() -> None:
    available = list_profiles()
    assert set(REQUIRED_PROFILES) <= set(available)
    assert len(available) >= 5
    assert available == tuple(sorted(available))
    for profile_id in REQUIRED_PROFILES:
        profile = load_profile(profile_id)
        assert profile.profile_id == profile_id
        assert profile.version == "1.0.0"
        assert sum(profile.weights.values()) == pytest.approx(1.0)
        slop_ids = {rule.rule_id for rule in profile.ai_slop_banned}
        assert set(REQUIRED_SLOP) <= slop_ids
        assert set(REQUIRED_SLOP) <= profile.redline_rule_ids
        assert profile.thresholds.max_critical == 0
        assert profile.layout_constraints.allow_emoji_icons is False
        assert profile.typography_constraints.min_font_pt >= 13
        assert profile.typography_constraints.min_body_pt >= 18
        assert profile.typography_constraints.allowed_fonts
        raw = json.loads(
            (Path("src/pptforge/design/profiles") / f"{profile_id}.json").read_text(
                encoding="utf-8"
            )
        )
        assert raw["schema_version"] == PROFILE_SCHEMA_VERSION
        assert not {"timestamp", "created_at", "generated_at"} & _all_keys(raw)
        assert all(len(c["scoring_anchors"]) >= 2 for c in raw["criteria"])
        assert any(rule["severity"] == "redline" for rule in raw["ai_slop_banned"])


def test_unknown_profile_and_invalid_profile_are_explicit_errors(tmp_path: Path) -> None:
    with pytest.raises(ProfileNotFoundError) as exc_info:
        load_profile("does-not-exist")
    assert isinstance(exc_info.value, ValueError)
    assert "consulting" in str(exc_info.value)
    with pytest.raises(ValueError):
        load_profile("")
    with pytest.raises(ValueError):
        load_profile("../etc/passwd")
    with pytest.raises(ProfileNotFoundError):
        load_profile_from_file(tmp_path / "missing.json")

    clean = _single_slide_pptx(tmp_path)
    with pytest.raises(ValueError):
        review_deck(clean, profile="does-not-exist")

    bad_json = tmp_path / "bad.json"
    bad_json.write_text("{broken", encoding="utf-8")
    with pytest.raises(ProfileValidationError):
        load_profile_from_file(bad_json)

    data = default_profile().to_dict()
    data["weights"]["hierarchy"] = data["weights"]["hierarchy"] + 0.1
    with pytest.raises(ProfileValidationError):
        validate_profile_data(data)

    data2 = default_profile().to_dict()
    data2["ai_slop_banned"] = data2["ai_slop_banned"][1:]
    with pytest.raises(ProfileValidationError):
        validate_profile_data(data2)

    data3 = default_profile().to_dict()
    data3["schema_version"] = 2
    with pytest.raises(ProfileValidationError):
        validate_profile_data(data3)

    data4 = default_profile().to_dict()
    data4["redlines"][0]["rule_id"] = "NOPE999"
    with pytest.raises(ProfileValidationError):
        validate_profile_data(data4)


def test_review_schema_exports_and_version_rejection() -> None:
    review = review_deck(_clean_structure())
    schema = review_json_schema()
    assert schema["$schema"].endswith("2020-12/schema")
    assert schema["x-schema-version"] == DESIGN_SCHEMA_VERSION
    assert set(schema["required"]) <= set(review.to_dict().keys())
    assert set(schema["properties"]["verdict"]["enum"]) == {"pass", "fail", "needs_human"}
    assert review.model_json_schema() == schema
    bundle = schema_bundle()
    assert bundle["schema_version"] == DESIGN_SCHEMA_VERSION
    assert set(bundle["schemas"]) == {"profile", "review", "finding", "page_review"}
    assert json_schema("finding")["title"] == "PPTForge ReviewFinding"
    assert json_schema("page_review")["x-schema-version"] == DESIGN_SCHEMA_VERSION
    with pytest.raises(ValueError):
        json_schema("nope")

    raw = review.to_dict()
    raw["schema_version"] = 2
    with pytest.raises(DesignValidationError):
        DeckDesignReview.model_validate(raw)

    raw2 = review.to_dict()
    raw2.pop("input_sha256")
    with pytest.raises(DesignValidationError):
        DeckDesignReview.model_validate(raw2)

    raw3 = review.to_dict()
    raw3["findings"] = [
        {
            "severity": "warning",
            "dimension": "bogus",
            "rule_id": "VIS001",
            "page": 1,
            "element": None,
            "evidence": "",
            "message": "m",
            "actionable_fix": "fix",
        }
    ]
    with pytest.raises(DesignValidationError):
        DeckDesignReview.model_validate(raw3)


# ---------------------------------------------------------------------------
# HeuristicCritic
# ---------------------------------------------------------------------------


def test_heuristic_clean_pptx_has_no_findings_and_respects_boundary(tmp_path: Path) -> None:
    deck = _single_slide_pptx(tmp_path)
    review = review_deck(deck, profile="consulting")
    assert review.findings == []
    assert review.redlines == []
    assert review.total_score == 100.0
    assert all(value == 100.0 for value in review.dimension_scores.values())
    assert review.verdict == "needs_human"
    assert review.confidence == 0.6
    assert review.confidence < default_profile().thresholds.min_confidence
    assert any("纯视觉审美" in reason for reason in review.needs_human_reasons)
    assert any("置信度" in reason for reason in review.needs_human_reasons)
    assert review.backend.kind == "heuristic"
    assert review.backend.metadata["gate_checks"] is True
    assert review.backend.metadata["render_metrics"] is False

    result = HeuristicCritic().critique(
        ReviewRequest(profile=default_profile(), structure=_clean_structure())
    )
    assert result.findings == []
    assert all(value == 100.0 for value in result.dimension_scores.values())
    assert AESTHETIC_CAPABILITY not in result.capabilities
    assert result.confidence < default_profile().thresholds.min_confidence
    assert any("不判断纯视觉审美" in note for note in result.capability_notes)
    assert result.backend.metadata["gate_checks"] is False


def test_heuristic_gate_redlines_fail_review(tmp_path: Path) -> None:
    cases: list[tuple[str, Path, str]] = []
    font_deck = _single_slide_pptx(tmp_path, name="font.pptx", title_font="Arial")
    cases.append(("font", font_deck, "TYPO001"))
    cases.append(
        (
            "size",
            _single_slide_pptx(tmp_path, name="size.pptx", body_size=10.0),
            "TYPO002",
        )
    )

    def add_bounds(slide: Any) -> None:
        slide.shapes.add_shape(
            MSO_SHAPE.RECTANGLE,
            Inches(-1.0),
            Inches(1.0),
            Inches(2.0),
            Inches(1.0),
        )

    cases.append(
        ("bounds", _single_slide_pptx(tmp_path, name="bounds.pptx", add=add_bounds), "LAYOUT001")
    )

    def add_overflow(slide: Any) -> None:
        _add_textbox(
            slide,
            left=0.8,
            top=3.8,
            width=2.0,
            height=0.4,
            text="溢出文本" * 10,
            size=24.0,
        )

    cases.append(
        (
            "overflow",
            _single_slide_pptx(tmp_path, name="overflow.pptx", add=add_overflow),
            "LAYOUT002",
        )
    )

    def add_overlap(slide: Any) -> None:
        _add_textbox(
            slide, left=2.0, top=3.2, width=4.0, height=1.0, text="重叠甲", size=18.0
        )
        _add_textbox(
            slide, left=2.2, top=3.3, width=4.0, height=1.0, text="重叠乙", size=18.0
        )

    cases.append(
        ("overlap", _single_slide_pptx(tmp_path, name="overlap.pptx", add=add_overlap), "LAYOUT003")
    )

    def add_contrast(slide: Any) -> None:
        _add_textbox(
            slide,
            left=0.8,
            top=3.8,
            width=5.0,
            height=0.6,
            text="浅色文字对比不足",
            size=18.0,
            color="F8FAFC",
        )

    contrast_deck = _single_slide_pptx(
        tmp_path, name="contrast.pptx", add=add_contrast
    )
    cases.append(("contrast", contrast_deck, "COLOR001"))

    cases.append(
        (
            "empty",
            _single_slide_pptx(tmp_path, name="empty.pptx", body_text="", title="", add=None),
            "LAYOUT005",
        )
    )

    for case_name, deck_path, expected_rule in cases:
        # empty case: remove text by building a slide with only a shape
        if case_name == "empty":
            prs = _new_prs()
            slide = _blank_slide(prs)
            slide.shapes.add_shape(
                MSO_SHAPE.RECTANGLE, Inches(1), Inches(1), Inches(2), Inches(1)
            )
            prs.save(str(deck_path))
        findings = HeuristicCritic().critique(
            ReviewRequest(
                profile=default_profile(),
                structure=extract_structure(deck_path),
                pptx_path=deck_path,
            )
        ).findings
        rule_ids = {finding.rule_id for finding in findings}
        assert expected_rule in rule_ids, f"{case_name}: {rule_ids}"
        review = review_deck(deck_path, profile="consulting")
        assert expected_rule in review.redlines, case_name
        assert review.verdict == "fail", case_name

    font_review = review_deck(tmp_path / "font.pptx", profile="consulting")
    assert "SLOP003" in font_review.redlines


def test_heuristic_slop_redlines_veto_review() -> None:
    title = _el("p1-e1", text="季度增长来自留存", is_title=True)
    body = _el(
        "p1-e2", left=0.8, top=2.0, width=10.5, height=0.9, text="留存提升 12%",
        size=18.0, is_title=False,
    )
    underline = _el(
        "p1-x1", kind="shape", left=1.0, top=1.4, width=4.0, height=0.06,
        text="", size=None, fonts=(), is_title=False,
    )
    isolated_bar = _el(
        "p1-x1", kind="shape", left=5.0, top=4.5, width=3.0, height=0.12,
        text="", size=None, fonts=(), is_title=False,
    )
    bar_card_a = _el(
        "p1-x1", kind="shape", left=1.0, top=4.2, width=3.0, height=1.4,
        text="", size=None, fonts=(), is_title=False, is_rounded=True,
    )
    bar_card_b = _el(
        "p1-x2", kind="shape", left=5.0, top=4.2, width=3.0, height=1.4,
        text="", size=None, fonts=(), is_title=False, is_rounded=True,
    )
    cases: list[tuple[str, list[ElementStructure]]] = [
        ("SLOP001", [title, body, underline]),
        ("SLOP002", [title, body, isolated_bar]),
        (
            "SLOP003",
            [
                _el("p1-e1", text="季度增长来自留存", fonts=("Arial",), is_title=True),
                body,
            ],
        ),
        ("SLOP004", [title, body, bar_card_a, bar_card_b]),
        (
            "SLOP005",
            [
                _el("p1-e1", text="🚀 季度增长来自留存", is_title=True),
                body,
            ],
        ),
    ]
    for rule_id, elements in cases:
        structure = DeckStructure(
            pages=[PageStructure(page=1, elements=elements, notes="备注")]
        )
        result = HeuristicCritic().critique(
            ReviewRequest(profile=default_profile(), structure=structure)
        )
        matching = [finding for finding in result.findings if finding.rule_id == rule_id]
        assert matching, f"{rule_id} not found in {[f.rule_id for f in result.findings]}"
        assert matching[0].severity == "redline"
        assert matching[0].dimension == "craft"
        assert result.dimension_scores["craft"] == 60.0
        review = review_deck(structure, profile="consulting")
        assert review.verdict == "fail"
        assert rule_id in review.redlines
        assert review.page_reviews[0].score < 100.0

    # 有内容文本的圆角卡片不应被误判为空卡片
    card_text = _el(
        "p1-t1", kind="text", left=1.2, top=4.4, width=2.6, height=0.5,
        text="卡片承载内容", size=18.0, is_title=False,
    )
    card_text2 = _el(
        "p1-t2", kind="text", left=5.2, top=4.4, width=2.6, height=0.5,
        text="卡片承载内容", size=18.0, is_title=False,
    )
    good_cards = DeckStructure(
        pages=[
            PageStructure(
                page=1,
                elements=[title, body, bar_card_a, bar_card_b, card_text, card_text2],
                notes="备注",
            )
        ]
    )
    result = HeuristicCritic().critique(
        ReviewRequest(profile=default_profile(), structure=good_cards)
    )
    assert not any(finding.rule_id == "SLOP004" for finding in result.findings)


def test_heuristic_profile_layout_checks() -> None:
    # HIER002：标题字号不足（editorial 中为红线）
    short_title = DeckStructure(
        pages=[
            PageStructure(
                page=1,
                elements=[
                    _el("p1-e1", text="标题", size=22.0, is_title=True),
                    _el(
                        "p1-e2", left=0.8, top=2.0, width=10.5, height=0.9,
                        text="正文内容", size=18.0, is_title=False,
                    ),
                ],
                notes="备注",
            )
        ]
    )
    consulting_result = HeuristicCritic().critique(
        ReviewRequest(profile=default_profile(), structure=short_title)
    )
    assert "HIER002" in {finding.rule_id for finding in consulting_result.findings}
    editorial_review = review_deck(short_title, profile="editorial")
    assert "HIER002" in editorial_review.redlines
    assert editorial_review.verdict == "fail"

    # HIER003：标题/正文层级比不足
    weak_hierarchy = DeckStructure(
        pages=[
            PageStructure(
                page=1,
                elements=[
                    _el("p1-e1", text="标题句子", size=26.0, is_title=True),
                    _el(
                        "p1-e2", left=0.8, top=2.0, width=10.5, height=0.9,
                        text="正文内容", size=24.0, is_title=False,
                    ),
                ],
                notes="备注",
            )
        ]
    )
    findings = HeuristicCritic().critique(
        ReviewRequest(profile=default_profile(), structure=weak_hierarchy)
    ).findings
    assert "HIER003" in {finding.rule_id for finding in findings}
    executive_review = review_deck(weak_hierarchy, profile="executive")
    assert "HIER003" in executive_review.redlines
    assert executive_review.verdict == "fail"

    # HIER004：标题过长
    long_title = DeckStructure(
        pages=[
            PageStructure(
                page=1,
                elements=[
                    _el("p1-e1", text="长" * 40, size=32.0, is_title=True),
                    _el(
                        "p1-e2", left=0.8, top=2.0, width=10.5, height=0.9,
                        text="正文内容", size=18.0, is_title=False,
                    ),
                ],
                notes="备注",
            )
        ]
    )
    findings = HeuristicCritic().critique(
        ReviewRequest(profile=default_profile(), structure=long_title)
    ).findings
    assert "HIER004" in {finding.rule_id for finding in findings}

    # LAYOUT004：内容元素过多（consulting 红线）
    many_elements = [
        _el(
            f"p1-x{i}", left=0.8, top=2.0 + i * 0.15, width=5.0, height=0.12,
            text=f"要点内容{i}", size=18.0, is_title=False,
        )
        for i in range(20)
    ]
    crowded = DeckStructure(
        pages=[
            PageStructure(
                page=1,
                elements=[
                    _el("p1-e1", text="标题句子", size=32.0, is_title=True),
                    *many_elements,
                ],
                notes="备注",
            )
        ]
    )
    crowded_review = review_deck(crowded, profile="consulting")
    assert "LAYOUT004" in crowded_review.redlines
    assert crowded_review.verdict == "fail"

    # DENSITY001：文本过载（technical 红线）
    dense = DeckStructure(
        pages=[
            PageStructure(
                page=1,
                elements=[
                    _el("p1-e1", text="标题句子", size=32.0, is_title=True),
                    _el(
                        "p1-e2", left=0.8, top=2.0, width=10.5, height=4.0,
                        text="字" * 500, size=18.0, is_title=False,
                    ),
                ],
                notes="备注",
            )
        ]
    )
    dense_result = HeuristicCritic().critique(
        ReviewRequest(profile=load_profile("technical"), structure=dense)
    )
    assert "DENSITY001" in {finding.rule_id for finding in dense_result.findings}
    dense_review = review_deck(dense, profile="technical")
    assert "DENSITY001" in dense_review.redlines
    assert dense_review.verdict == "fail"

    # CONSIST001：4 页同构版式（swiss 红线）
    identical = DeckStructure(
        pages=[
            _clean_page(i, role="content", title=f"第{i}页判断句")
            for i in range(1, 5)
        ]
    )
    consist_result = HeuristicCritic().critique(
        ReviewRequest(profile=default_profile(), structure=identical)
    )
    assert "CONSIST001" in {finding.rule_id for finding in consist_result.findings}
    swiss_review = review_deck(identical, profile="swiss")
    assert "CONSIST001" in swiss_review.redlines
    assert swiss_review.verdict == "fail"

    # CONSIST002：字体家族不统一
    mixed_fonts = DeckStructure(
        pages=[
            PageStructure(
                page=1,
                elements=[
                    _el("p1-e1", text="标题句子", size=32.0, is_title=True),
                    _el(
                        "p1-e2", left=0.8, top=2.0, width=10.5, height=0.9,
                        text="正文内容", size=18.0, fonts=("Verdana",), is_title=False,
                    ),
                ],
                notes="备注",
            )
        ]
    )
    mixed_result = HeuristicCritic().critique(
        ReviewRequest(profile=default_profile(), structure=mixed_fonts)
    )
    assert "CONSIST002" in {finding.rule_id for finding in mixed_result.findings}

    # TYPO003 / TYPO004
    unset_fonts = DeckStructure(
        pages=[
            PageStructure(
                page=1,
                elements=[
                    _el("p1-e1", text="标题句子", size=32.0, fonts=(), is_title=True),
                    _el(
                        "p1-e2", left=0.8, top=2.0, width=10.5, height=0.9,
                        text="正文内容", size=14.0, fonts=(), is_title=False,
                    ),
                ],
                notes="备注",
            )
        ]
    )
    unset_result = HeuristicCritic().critique(
        ReviewRequest(profile=default_profile(), structure=unset_fonts)
    ).findings
    unset_ids = {finding.rule_id for finding in unset_result}
    assert "TYPO003" in unset_ids
    assert "TYPO004" in unset_ids

    # 空页：HIER001 + LAYOUT005
    empty = DeckStructure(
        pages=[PageStructure(page=1, elements=[], notes="")]
    )
    empty_review = review_deck(empty, profile="consulting")
    empty_ids = {finding.rule_id for finding in empty_review.findings}
    assert {"HIER001", "LAYOUT005"} <= empty_ids
    assert {"HIER001", "LAYOUT005"} <= set(empty_review.redlines)
    assert empty_review.verdict == "fail"


def test_heuristic_content_contract_and_findings() -> None:
    structure = DeckStructure(
        pages=[
            _clean_page(1, body="留存提升 12%", notes="备注：口径说明"),
            _clean_page(2, body="成本下降 8%", notes=""),
        ]
    )
    contract = ContentContract(
        protected_fields=["12%", "专有名词"],
        expected_notes={1: "口径", 2: "证据"},
        require_notes=True,
    )
    result = HeuristicCritic().critique(
        ReviewRequest(
            profile=default_profile(), structure=structure, content_contract=contract
        )
    )
    by_rule: dict[str, list[ReviewFinding]] = {}
    for finding in result.findings:
        by_rule.setdefault(finding.rule_id, []).append(finding)
    assert "CONTENT001" in by_rule
    assert by_rule["CONTENT001"][0].page is None
    assert "专有名词" in by_rule["CONTENT001"][0].message
    assert "CONTENT002" in by_rule
    assert {finding.page for finding in by_rule["CONTENT002"]} == {2}
    assert "CONTENT003" in by_rule
    assert {finding.page for finding in by_rule["CONTENT003"]} == {2}

    with pytest.raises(DesignInputError) as exc_info:
        HeuristicCritic().critique(
            ReviewRequest(
                profile=default_profile(),
                structure=structure,
                content_contract=ContentContract(expected_notes={5: "超页"}),
            )
        )
    assert exc_info.value.code == "invalid_contract"

    with pytest.raises(DesignInputError) as exc_info2:
        review_deck(structure, expected_notes={5: "超页"})
    assert exc_info2.value.code == "invalid_contract"

    missing = review_deck(structure, protected_fields=["不存在的专有名词"])
    assert "CONTENT001" in missing.redlines
    assert missing.verdict == "fail"

    with pytest.raises(DesignValidationError):
        ContentContract(expected_notes={0: "x"})


def test_heuristic_injected_render_features_and_boundaries() -> None:
    structure = _clean_structure()
    bad_render = RenderFeatures(
        pages=[
            PageRenderFeatures(
                page=1, role="content", ink_ratio=0.02, max_empty_ratio=0.85
            )
        ]
    )
    result = HeuristicCritic().critique(
        ReviewRequest(
            profile=default_profile(), structure=structure, render_features=bad_render
        )
    )
    rule_ids = {finding.rule_id for finding in result.findings}
    assert {"VISUAL001", "VISUAL002"} <= rule_ids
    assert AESTHETIC_CAPABILITY not in result.capabilities
    assert "render_metrics" in result.capabilities

    dark_render = RenderFeatures(
        pages=[
            PageRenderFeatures(
                page=1,
                role="cover",
                ink_ratio=0.02,
                max_empty_ratio=0.85,
                dark_full_bleed=True,
            )
        ]
    )
    dark_result = HeuristicCritic().critique(
        ReviewRequest(
            profile=default_profile(), structure=structure, render_features=dark_render
        )
    )
    assert not {"VISUAL001", "VISUAL002"} & {
        finding.rule_id for finding in dark_result.findings
    }
    assert dark_result.confidence <= 0.65

    precomputed = RenderFeatures(
        pages=[
            PageRenderFeatures(
                page=1,
                role="content",
                ink_ratio=0.02,
                max_empty_ratio=0.85,
                empty_page=False,
                excess_whitespace=False,
            )
        ]
    )
    pre_result = HeuristicCritic().critique(
        ReviewRequest(
            profile=default_profile(), structure=structure, render_features=precomputed
        )
    )
    assert not {"VISUAL001", "VISUAL002"} & {
        finding.rule_id for finding in pre_result.findings
    }


def test_review_deck_with_png_renders(tmp_path: Path) -> None:
    deck = _single_slide_pptx(tmp_path)
    good = _good_png(tmp_path / "good.png")
    blank = _blank_png(tmp_path / "blank.png")

    good_review = review_deck(deck, renders=[good], profile="consulting")
    assert not {"VISUAL001", "VISUAL002"} & {
        finding.rule_id for finding in good_review.findings
    }
    assert good_review.verdict == "needs_human"
    assert good_review.confidence == 0.65
    assert good_review.backend.metadata["render_metrics"] is True

    bad_review = review_deck(deck, renders=[blank], profile="consulting")
    bad_ids = {finding.rule_id for finding in bad_review.findings}
    assert {"VISUAL001", "VISUAL002"} <= bad_ids
    assert {"VISUAL001", "VISUAL002"} <= set(bad_review.redlines)
    assert bad_review.verdict == "fail"
    assert bad_review.input_sha256 != good_review.input_sha256

    with pytest.raises(DesignInputError) as exc_info:
        review_deck(deck, renders=[])
    assert exc_info.value.code == "render_mismatch"
    with pytest.raises(DesignInputError) as exc_info_len:
        review_deck(deck, renders=[good, good])
    assert exc_info_len.value.code == "render_mismatch"
    with pytest.raises(DesignInputError) as exc_info2:
        review_deck(deck, renders=[tmp_path / "missing.png"])
    assert exc_info2.value.code == "render_missing"
    corrupt = tmp_path / "corrupt.png"
    corrupt.write_bytes(b"not a png")
    with pytest.raises(DesignInputError) as exc_info3:
        review_deck(deck, renders=[corrupt])
    assert exc_info3.value.code == "render_invalid"


def test_review_deck_render_page_contract_and_blank_page(tmp_path: Path) -> None:
    deck = _clean_engine_deck(tmp_path)
    good1 = _good_png(tmp_path / "p1.png")
    good2 = _good_png(tmp_path / "p2.png")
    good3 = _good_png(tmp_path / "p3.png")
    blank = _blank_png(tmp_path / "p2_blank.png")
    roles = ["cover", "content", "summary"]
    for renders in ([], [good1, good2], [good1, good2, good3, good1]):
        with pytest.raises(DesignInputError) as exc_info:
            review_deck(deck, renders=renders, roles=roles)
        assert exc_info.value.code == "render_mismatch"

    review = review_deck(
        deck, renders=[good1, blank, good3], roles=roles, profile="consulting"
    )
    visual_by_page: dict[int, set[str]] = {}
    for page in review.page_reviews:
        visual_by_page[page.page] = {
            finding.rule_id
            for finding in page.findings
            if finding.rule_id in ("VISUAL001", "VISUAL002")
        }
    assert visual_by_page[1] == set()
    assert {"VISUAL001", "VISUAL002"} <= visual_by_page[2]
    assert visual_by_page[3] == set()
    assert {"VISUAL001", "VISUAL002"} <= set(review.redlines)
    assert review.verdict == "fail"


# ---------------------------------------------------------------------------
# ReplayVisualCritic
# ---------------------------------------------------------------------------


def test_replay_success_sanitizes_paths_and_returns_findings(tmp_path: Path) -> None:
    payload = _replay_payload(
        confidence=0.88,
        dimension_scores={dim: 92.0 for dim in DIMENSIONS},
        findings=[
            _replay_finding(
                "VIS001",
                element="/home/alice/p1-e1",
                evidence="see /tmp/secret.png",
                message="构图偏弱 /home/alice/x.png",
                actionable_fix="按网格重排 /home/alice/y.png",
            )
        ],
        metadata={"note": "/home/alice/meta", "nested": [1, "C:\\Users\\bob\\x"]},
    )
    replay_file = tmp_path / "replay.json"
    replay_file.write_text(json.dumps(payload, ensure_ascii=False), encoding="utf-8")
    critic = ReplayVisualCritic.from_file(replay_file)
    review = review_deck(_clean_structure(), profile="consulting", critic=critic)
    assert review.verdict == "pass"
    assert review.total_score == 92.0
    assert review.confidence == 0.88
    assert review.needs_human_reasons == []
    assert [finding.rule_id for finding in review.findings] == ["VIS001"]
    assert review.findings[0].element == "<redacted-path>"
    assert review.findings[0].evidence == "see <redacted-path>"
    assert review.page_reviews[0].score == 90.0
    text = review.to_json()
    assert "/tmp/secret.png" not in text
    assert "/home/alice" not in text
    assert "C:\\Users\\bob" not in text
    assert "<redacted-path>" in text
    assert review.backend.name == "expert-replay"
    assert review.backend.kind == "replay"
    assert len(review.backend.metadata["replay_sha256"]) == 64
    assert review.backend.metadata["replay_metadata"]["note"] == "<redacted-path>"
    assert "timestamp" not in _all_keys(review.to_dict())


def test_replay_errors_are_explicit(tmp_path: Path) -> None:
    bad_json = tmp_path / "bad.json"
    bad_json.write_text("{not json", encoding="utf-8")
    with pytest.raises(ReplayError) as exc_info:
        ReplayVisualCritic.from_file(bad_json)
    assert exc_info.value.code == "replay_invalid_json"

    with pytest.raises(ReplayError) as exc_info2:
        ReplayVisualCritic.from_file(tmp_path / "missing.json")
    assert exc_info2.value.code == "replay_missing_file"

    missing_conf = _replay_payload()
    missing_conf.pop("confidence")
    missing_finding_field = _replay_finding()
    missing_finding_field.pop("evidence")
    cases: list[tuple[dict[str, Any], str]] = [
        (missing_conf, "replay_missing_field"),
        (
            _replay_payload(findings=[{"rule_id": "XYZ999", "dimension": "hierarchy"}]),
            "replay_missing_field",
        ),
        (_replay_payload(findings=[missing_finding_field]), "replay_missing_field"),
        (
            _replay_payload(
                findings=[
                    {
                        **_replay_finding(),
                        "rule_id": "XYZ999",
                        "dimension": "hierarchy",
                    }
                ]
            ),
            "replay_unknown_finding",
        ),
        (
            _replay_payload(findings=[_replay_finding("VIS001", dimension="color")]),
            "replay_invalid_field",
        ),
        (_replay_payload(status="timeout"), "replay_timeout"),
        (_replay_payload(timed_out=True), "replay_timeout"),
        (_replay_payload(status="truncated"), "replay_truncated"),
        (_replay_payload(status="error"), "replay_error"),
        (_replay_payload(schema_version=2), "replay_unsupported_schema"),
        (_replay_payload(confidence=1.5), "replay_invalid_field"),
        (
            _replay_payload(dimension_scores={"hierarchy": 90.0}),
            "replay_missing_field",
        ),
    ]
    for payload, expected_code in cases:
        with pytest.raises(ReplayError) as exc_info3:
            ReplayVisualCritic.from_dict(payload)
        assert exc_info3.value.code == expected_code


def test_replay_input_binding_and_page_range(tmp_path: Path) -> None:
    deck = _single_slide_pptx(tmp_path)
    baseline = review_deck(deck, profile="consulting")
    bound = _replay_payload(input_sha256=baseline.input_sha256)
    review = review_deck(deck, profile="consulting", critic=ReplayVisualCritic.from_dict(bound))
    assert review.verdict == "pass"

    wrong = _replay_payload(input_sha256="0" * 64)
    with pytest.raises(ReplayError) as exc_info:
        review_deck(deck, profile="consulting", critic=ReplayVisualCritic.from_dict(wrong))
    assert exc_info.value.code == "replay_input_mismatch"

    out_of_range = _replay_payload(
        findings=[_replay_finding("VIS001", page=5)]
    )
    with pytest.raises(ReplayError) as exc_info2:
        review_deck(
            _clean_structure(),
            profile="consulting",
            critic=ReplayVisualCritic.from_dict(out_of_range),
        )
    assert exc_info2.value.code == "replay_unknown_finding"


# ---------------------------------------------------------------------------
# CompositeCritic
# ---------------------------------------------------------------------------


def test_composite_redline_veto_and_dedup() -> None:
    slop = _review_finding("SLOP001", message="标题下装饰线")
    warning = _review_finding("VIS002", message="构图弱")
    first = _static_result(
        "critic-a",
        scores={dim: 90.0 for dim in DIMENSIONS},
        confidence=0.9,
        findings=[slop],
        capabilities=("visual_aesthetics",),
    )
    second = _static_result(
        "critic-b",
        scores={dim: 80.0 for dim in DIMENSIONS},
        confidence=0.8,
        findings=[slop, warning],
        capabilities=("visual_aesthetics",),
    )
    composite = CompositeCritic([_StaticCritic("a", first), _StaticCritic("b", second)])
    review = review_deck(_clean_structure(), profile="consulting", critic=composite)
    assert review.verdict == "fail"
    assert review.redlines == ["SLOP001"]
    assert [finding.rule_id for finding in review.findings] == ["SLOP001", "VIS002"]
    assert all(value == 85.0 for value in review.dimension_scores.values())
    assert review.page_reviews[0].score == 50.0
    assert review.backend.kind == "composite"
    assert review.backend.metadata["successful"] == 2
    assert review.backend.metadata["failed"] == 0
    assert review.confidence == 0.85


def test_composite_disagreement_and_low_confidence_need_human() -> None:
    scores_a = {dim: 90.0 for dim in DIMENSIONS}
    scores_a["hierarchy"] = 95.0
    scores_b = {dim: 90.0 for dim in DIMENSIONS}
    scores_b["hierarchy"] = 55.0
    first = _static_result("critic-a", scores=scores_a, confidence=0.9)
    second = _static_result("critic-b", scores=scores_b, confidence=0.9)
    composite = CompositeCritic([_StaticCritic("a", first), _StaticCritic("b", second)])
    request = ReviewRequest(profile=default_profile(), structure=_clean_structure())
    result = composite.critique(request)
    assert result.disagreements["hierarchy"] == 40.0
    assert result.needs_human is True
    assert any("评审器分歧" in reason for reason in result.needs_human_reasons)
    assert any("评审器分歧" in reason for reason in review_deck(
        _clean_structure(), profile="consulting", critic=composite
    ).needs_human_reasons)
    review = review_deck(_clean_structure(), profile="consulting", critic=composite)
    assert review.verdict == "needs_human"
    assert review.dimension_scores["hierarchy"] == 75.0

    low = _static_result(
        "low-conf", confidence=0.4, capabilities=("visual_aesthetics",)
    )
    low_composite = CompositeCritic([_StaticCritic("low", low)])
    low_result = low_composite.critique(
        ReviewRequest(profile=default_profile(), structure=_clean_structure())
    )
    assert low_result.needs_human is True
    assert any("置信度" in reason for reason in low_result.needs_human_reasons)
    low_review = review_deck(
        _clean_structure(), profile="consulting", critic=low_composite
    )
    assert low_review.verdict == "needs_human"
    assert any("置信度" in reason for reason in low_review.needs_human_reasons)

    with pytest.raises(ValueError):
        CompositeCritic([])
    with pytest.raises(ValueError):
        CompositeCritic([_StaticCritic("a", first)], weights=[1.0, 2.0])


def test_composite_heuristic_plus_replay_can_pass() -> None:
    replay = ReplayVisualCritic.from_dict(_replay_payload(confidence=0.9))
    composite = CompositeCritic([HeuristicCritic(), replay])
    review = review_deck(_clean_structure(), profile="consulting", critic=composite)
    assert review.verdict == "pass"
    assert review.confidence == 0.725
    assert review.total_score == 95.0
    assert review.needs_human_reasons == []
    assert review.backend.kind == "composite"
    assert len(review.backend.metadata["members"]) == 2
    assert review.findings == []


def test_composite_handles_failed_critics_without_fake_pass() -> None:
    good = _static_result("good", capabilities=("visual_aesthetics",), confidence=0.9)
    failing = _StaticCritic(
        "bad", error=ReplayError("replay_timeout", "模拟超时")
    )
    composite = CompositeCritic([_StaticCritic("good", good), failing])
    review = review_deck(_clean_structure(), profile="consulting", critic=composite)
    assert review.verdict == "needs_human"
    assert review.truncated is True
    assert any("replay_timeout" in error for error in review.errors)
    assert any("部分评审器失败" in reason for reason in review.needs_human_reasons)
    assert review.confidence <= 0.5
    assert review.backend.metadata["failed"] == 1
    assert len(review.backend.metadata["members"]) == 2

    all_failed = CompositeCritic([failing])
    failed_review = review_deck(
        _clean_structure(), profile="consulting", critic=all_failed
    )
    assert failed_review.verdict == "needs_human"
    assert failed_review.truncated is True
    assert failed_review.errors
    assert failed_review.total_score == 0.0
    assert failed_review.dimension_scores == {}
    assert failed_review.unassessed_dimensions == list(DIMENSIONS)


# ---------------------------------------------------------------------------
# review_deck end-to-end / file safety / determinism
# ---------------------------------------------------------------------------


def test_review_deck_end_to_end_source_readonly_and_no_path_leak(tmp_path: Path) -> None:
    deck = _clean_engine_deck(tmp_path)
    before_bytes = deck.read_bytes()
    before_sha = _sha(deck)
    renders = [
        _good_png(tmp_path / f"slide{i}.png") for i in range(1, 4)
    ]
    output = tmp_path / "report.json"
    roles = ["cover", "content", "summary"]
    review = review_deck(
        deck,
        renders=renders,
        profile="consulting",
        critic=HeuristicCritic(),
        protected_fields=["增长", "12%"],
        expected_notes={2: "evidence"},
        require_notes=True,
        roles=roles,
        output=output,
    )
    assert review.findings == []
    assert review.verdict == "needs_human"
    assert review.slide_count == 3
    assert [page.role for page in review.page_reviews] == roles
    assert [page.page for page in review.page_reviews] == [1, 2, 3]
    assert len(review.input_sha256) == 64
    assert review.input_sha256 != before_sha
    assert review.confidence == 0.65
    assert review.backend.kind == "heuristic"
    assert review.backend.metadata["slide_count"] == 3
    assert output.is_file()
    loaded = load_review_json(output)
    assert loaded == review
    assert output.read_text(encoding="utf-8") == review.to_json() + "\n"

    text = review.to_json()
    assert str(tmp_path) not in text
    assert "/home/" not in text
    assert Path.home().name not in text
    assert not {
        "timestamp",
        "created_at",
        "generated_at",
        "updated_at",
        "nonce",
        "uuid",
    } & _all_keys(review.to_dict())
    for value in _all_strings(review.to_dict()):
        assert not value.startswith("/")
        assert str(tmp_path) not in value
        assert "\\Users\\" not in value

    assert deck.read_bytes() == before_bytes
    assert _sha(deck) == before_sha

    again = review_deck(
        deck,
        renders=renders,
        profile="consulting",
        critic=HeuristicCritic(),
        protected_fields=["增长", "12%"],
        expected_notes={2: "evidence"},
        require_notes=True,
        roles=roles,
    )
    assert again.to_json() == review.to_json()
    assert again.input_sha256 == review.input_sha256


def test_review_deck_structure_only_is_deterministic() -> None:
    structure = _clean_structure(2, roles=["content", "content"])
    first = review_deck(structure, profile="consulting")
    second = review_deck(structure, profile="consulting")
    assert first.to_json() == second.to_json()
    assert first.input_sha256 == second.input_sha256
    assert first.profile_id == "consulting"
    assert first.profile_version == "1.0.0"
    assert first.schema_version == DESIGN_SCHEMA_VERSION
    assert DeckDesignReview.model_validate_json(first.to_json()) == first


def test_review_deck_input_errors_are_explicit(tmp_path: Path) -> None:
    with pytest.raises(DesignInputError) as exc_info:
        review_deck(tmp_path / "missing.pptx")
    assert exc_info.value.code == "pptx_missing"

    bad = tmp_path / "bad.pptx"
    bad.write_bytes(b"not a pptx")
    with pytest.raises(DesignInputError) as exc_info2:
        review_deck(bad)
    assert exc_info2.value.code == "pptx_invalid"

    empty = tmp_path / "empty.pptx"
    Presentation().save(str(empty))
    with pytest.raises(DesignInputError) as exc_info3:
        review_deck(empty)
    assert exc_info3.value.code == "pptx_empty"

    with pytest.raises(DesignInputError) as exc_info4:
        review_deck()
    assert exc_info4.value.code == "missing_input"

    clean = _single_slide_pptx(tmp_path, name="clean2.pptx")
    with pytest.raises(DesignInputError) as exc_info5:
        review_deck(clean, structure=_clean_structure())
    assert exc_info5.value.code == "duplicate_input"

    with pytest.raises(DesignInputError) as exc_info6:
        review_deck(clean, roles=["content", "content"])
    assert exc_info6.value.code == "roles_mismatch"

    with pytest.raises(ProfileNotFoundError) as exc_info7:
        review_deck(clean, profile="mystery-profile")
    assert isinstance(exc_info7.value, ValueError)


def test_write_review_json_is_atomic_and_preserves_target_on_failure(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    review = review_deck(_clean_structure())
    target = tmp_path / "result.json"
    target.write_text("OLD", encoding="utf-8")

    original_replace = review_module.os.replace

    def boom(src: str, dst: str) -> None:
        raise OSError("disk full")

    monkeypatch.setattr(review_module.os, "replace", boom)
    with pytest.raises(OSError):
        write_review_json(review, target)
    assert target.read_text(encoding="utf-8") == "OLD"
    assert sorted(path.name for path in tmp_path.iterdir()) == ["result.json"]

    monkeypatch.setattr(review_module.os, "replace", original_replace)
    write_review_json(review, target)
    assert load_review_json(target) == review

    nested = tmp_path / "nested" / "deep" / "report.json"
    returned = write_review_json(review, nested)
    assert returned == nested
    assert load_review_json(nested) == review
    assert nested.read_text(encoding="utf-8") == review.to_json() + "\n"

    with pytest.raises(DesignInputError) as exc_info:
        write_review_json(review, tmp_path)
    assert exc_info.value.code == "output_error"


def test_review_deck_sanitizes_free_text_paths_and_secrets() -> None:
    finding = _review_finding(
        "VIS001",
        page=1,
        element="/home/alice/element.txt",
        message="构图 /home/alice/msg.png token=supersecret123",
        evidence="C:\\Users\\bob\\ev.png Bearer abcdefghijklmnop",
        actionable_fix="api_key=sk-1234567890abcdef",
    )
    result = CriticResult(
        backend=BackendInfo(
            name="/home/alice/critic",
            version="1.0.0 /home/alice/v",
            kind="fake",
            metadata={
                "origin": "/tmp/meta.txt",
                "secret": "ghp_abcdefghijklmnopqrstuvwxyz",
            },
        ),
        findings=[finding],
        dimension_scores={dim: 90.0 for dim in DIMENSIONS},
        confidence=0.9,
        coverage=list(DIMENSIONS),
        capabilities=["visual_aesthetics"],
        needs_human=True,
        needs_human_reasons=[
            "人工复核 /home/alice/reason.txt",
            "token=anothersecret123",
        ],
        capability_notes=["能力说明 ~/notes.txt"],
        errors=["错误 C:\\Users\\bob\\err.log"],
    )
    review = review_deck(
        _clean_structure(), profile="consulting", critic=_StaticCritic("custom", result)
    )
    text = review.to_json()
    for forbidden in (
        "/home/alice",
        "\\Users\\bob",
        "/tmp/meta.txt",
        "~/notes.txt",
        "supersecret123",
        "sk-1234567890abcdef",
        "ghp_abcdefghijklmnopqrstuvwxyz",
        "anothersecret123",
        "abcdefghijklmnop",
    ):
        assert forbidden not in text, forbidden
    assert review.findings[0].element == "<redacted-path>"
    assert review.page_reviews[0].findings[0].element == "<redacted-path>"
    assert "<redacted-path>" in text
    assert "<redacted-secret>" in text
    assert review.backend.name == "<redacted-path>"
    assert review.backend.version == "1.0.0 <redacted-path>"
    assert review.backend.metadata["origin"] == "<redacted-path>"
    assert review.capability_notes == ["能力说明 <redacted-path>"]
    assert any(
        "人工复核 <redacted-path>" == reason
        for reason in review.needs_human_reasons
    )
    assert all("C:\\Users" not in error for error in review.errors)


def test_structure_injected_input_sha_matches_doc_and_replay_binding() -> None:
    structure = _clean_structure()
    canonical = json.dumps(
        structure.to_dict(),
        ensure_ascii=False,
        sort_keys=True,
        separators=(",", ":"),
    ).encode("utf-8")
    expected = hashlib.sha256(canonical).hexdigest()
    first = review_deck(structure, profile="consulting")
    second = review_deck(structure, profile="consulting")
    assert first.input_sha256 == expected
    assert second.input_sha256 == expected
    with_roles = review_deck(structure, profile="consulting", roles=["content"])
    assert with_roles.input_sha256 != expected
    bound = _replay_payload(input_sha256=expected)
    review = review_deck(
        structure, profile="consulting", critic=ReplayVisualCritic.from_dict(bound)
    )
    assert review.verdict == "pass"
    assert review.input_sha256 == expected
    wrong = _replay_payload(input_sha256="0" * 64)
    with pytest.raises(ReplayError) as exc_info:
        review_deck(
            structure, profile="consulting", critic=ReplayVisualCritic.from_dict(wrong)
        )
    assert exc_info.value.code == "replay_input_mismatch"


def test_report_contains_no_paths_from_replay_input(tmp_path: Path) -> None:
    payload = _replay_payload(
        findings=[_replay_finding("VIS001", evidence=f"file {tmp_path}/x.png")],
        request_id="/home/alice/req-1",
        summary="summary /home/alice/s.png",
    )
    review = review_deck(
        _clean_structure(), profile="consulting", critic=ReplayVisualCritic.from_dict(payload)
    )
    text = review.to_json()
    assert str(tmp_path) not in text
    assert "/home/alice" not in text
    assert "<redacted-path>" in text
    assert not {"timestamp", "created_at", "generated_at"} & _all_keys(review.to_dict())

    # 未声明 visual_aesthetics 能力的 replay 不得形成 pass
    no_aesthetic = _replay_payload(capabilities=["structure"])
    no_aesthetic_review = review_deck(
        _clean_structure(),
        profile="consulting",
        critic=ReplayVisualCritic.from_dict(no_aesthetic),
    )
    assert no_aesthetic_review.verdict == "needs_human"
    assert any(
        "纯视觉审美" in reason for reason in no_aesthetic_review.needs_human_reasons
    )

    # replay 明确要求人工确认时也不得 pass
    human = _replay_payload(
        needs_human=True,
        needs_human_reasons=["专家要求人工复核 /home/alice/case.txt"],
    )
    human_review = review_deck(
        _clean_structure(),
        profile="consulting",
        critic=ReplayVisualCritic.from_dict(human),
    )
    assert human_review.verdict == "needs_human"
    assert "专家要求人工复核 <redacted-path>" in human_review.needs_human_reasons
    assert "/home/alice" not in human_review.to_json()
