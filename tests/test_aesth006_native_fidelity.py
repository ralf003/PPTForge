"""AESTH-006b design font policy, reading tiers and heuristic calibration."""

from __future__ import annotations

import json
from pathlib import Path
from types import SimpleNamespace
from typing import Any

import pytest
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.util import Inches, Pt

from pptforge.adapters import (
    NativeDeckBlueprint,
    NativePageBlueprint,
    NativeRect,
    NativeShape,
    NativeTextBlock,
    NativeTextRun,
    build_from_blueprint,
)
from pptforge.adapters.contract import GatePolicy as AdapterGatePolicy
from pptforge.design import (
    DeckStructure,
    DesignProfile,
    DesignValidationError,
    ElementStructure,
    GatePolicy,
    HeuristicCritic,
    LayoutConstraints,
    PageRenderFeatures,
    PageStructure,
    RenderFeatures,
    ReviewRequest,
    TypographyConstraints,
    default_profile,
    design_source_allowed_font_families,
    design_source_to_gate_policy,
    editability_from_adapter_report,
    evaluate_editability,
    extract_structure,
    get_stylepack,
    resolve_design_source,
    validate_profile_data,
)
from pptforge.design.critics import _filter_gate_findings_for_profile
from pptforge.design.models import ReviewFinding
from pptforge.design.structure import analyze_render_images
from pptforge.engine.fonts import set_run_font

EXPLICIT_FAMILIES = ["Archivo", "IBM Plex Mono", "IBM Plex Sans", "Newsreader"]


# ---------------------------------------------------------------------------
# helpers
# ---------------------------------------------------------------------------


def _explicit_deck() -> NativeDeckBlueprint:
    page = NativePageBlueprint(
        role="content",
        background="#F7F6F1",
        title="Explicit Font Deck",
        title_color="#0A0A0B",
        title_font_family="IBM Plex Sans",
        title_italic=True,
        text_blocks=[
            NativeTextBlock(
                text="Archivo Newsreader Mono",
                rect=NativeRect(0.05, 0.30, 0.90, 0.16),
                font_size_pt=24.0,
                color="#0A0A0B",
                font_family="Archivo",
                runs=[
                    NativeTextRun(text="Archivo ", bold=True),
                    NativeTextRun(
                        text="Newsreader ", font_family="Newsreader", italic=True
                    ),
                    NativeTextRun(
                        text="Mono",
                        font_family="IBM Plex Mono",
                        color="#1E2BFF",
                        font_size_pt=20.0,
                    ),
                ],
                source_ref="runs-block",
            )
        ],
        notes="explicit font notes",
    )
    return NativeDeckBlueprint(
        title="Explicit Deck", pages=[page], font_family="Archivo"
    )


def _explicit_policy() -> AdapterGatePolicy:
    return AdapterGatePolicy(allowed_font_families=list(EXPLICIT_FAMILIES))


def _simple_reading_deck() -> NativeDeckBlueprint:
    page = NativePageBlueprint(
        background="#F7F6F1",
        title="Reading Canvas",
        text_blocks=[
            NativeTextBlock(
                text="13.5pt 阅读型正文内容",
                rect=NativeRect(0.05, 0.30, 0.90, 0.12),
                font_size_pt=13.5,
                color="#0A0A0B",
            )
        ],
        notes="reading notes",
    )
    return NativeDeckBlueprint(
        title="Reading Deck", pages=[page], width_in=20.0, height_in=11.25
    )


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
    fill_color: str | None = None,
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
        fill_color=fill_color,
    )


def _reading_profile_data(**typography_overrides: Any) -> dict[str, Any]:
    data = default_profile().to_dict()
    data["profile_id"] = "reading_arch"
    data["display_name"] = "Reading Architecture"
    data["description"] = "Reading-type high density architecture review profile"
    typo = data["typography_constraints"]
    typo.update(
        {
            "allowed_fonts": ["Microsoft YaHei", *EXPLICIT_FAMILIES],
            "min_font_pt": 9,
            "min_body_pt": 12,
            "min_title_pt": 20,
            "max_font_families": 4,
            "font_size_mode": "reading",
            "reading_min_font_pt": 9.0,
        }
    )
    typo.update(typography_overrides)
    return data


def _archivo_pptx(tmp_path: Path) -> Path:
    path = tmp_path / "archivo.pptx"
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    bg = slide.shapes.add_shape(
        MSO_SHAPE.RECTANGLE, Inches(0), Inches(0), prs.slide_width, prs.slide_height
    )
    bg.fill.solid()
    bg.fill.fore_color.rgb = RGBColor(247, 246, 241)
    bg.line.fill.background()
    for left, top, width, height, text, size, bold in (
        (0.8, 0.5, 11.5, 0.9, "Archivo 标题", 32.0, True),
        (0.8, 2.0, 10.5, 0.9, "正文内容 12%", 18.0, False),
    ):
        box = slide.shapes.add_textbox(
            Inches(left), Inches(top), Inches(width), Inches(height)
        )
        para = box.text_frame.paragraphs[0]
        run = para.add_run()
        run.text = text
        run.font.size = Pt(size)
        run.font.bold = bold
        run.font.color.rgb = RGBColor(10, 10, 11)
        set_run_font(run, "Archivo")
    slide.notes_slide.notes_text_frame.text = "Archivo notes"
    prs.save(str(path))
    return path


def _sized_pptx(tmp_path: Path, sizes: tuple[float, ...]) -> Path:
    path = tmp_path / "sized.pptx"
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    bg = slide.shapes.add_shape(
        MSO_SHAPE.RECTANGLE, Inches(0), Inches(0), prs.slide_width, prs.slide_height
    )
    bg.fill.solid()
    bg.fill.fore_color.rgb = RGBColor(247, 246, 241)
    bg.line.fill.background()
    for index, size in enumerate(sizes):
        box = slide.shapes.add_textbox(
            Inches(0.8), Inches(0.8 + index * 1.5), Inches(6.0), Inches(0.8)
        )
        run = box.text_frame.paragraphs[0].add_run()
        run.text = f"字号 {size}pt 样本"
        run.font.size = Pt(size)
        run.font.color.rgb = RGBColor(10, 10, 11)
        set_run_font(run, "Archivo")
    slide.notes_slide.notes_text_frame.text = "sized notes"
    prs.save(str(path))
    return path


def _two_font_pptx(tmp_path: Path) -> Path:
    path = tmp_path / "two-fonts.pptx"
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    for family, text in (("Archivo", "允许字体页"), ("Arial", "不允许字体页")):
        slide = prs.slides.add_slide(prs.slide_layouts[6])
        bg = slide.shapes.add_shape(
            MSO_SHAPE.RECTANGLE, Inches(0), Inches(0), prs.slide_width, prs.slide_height
        )
        bg.fill.solid()
        bg.fill.fore_color.rgb = RGBColor(247, 246, 241)
        bg.line.fill.background()
        box = slide.shapes.add_textbox(
            Inches(0.8), Inches(1.0), Inches(8.0), Inches(0.9)
        )
        run = box.text_frame.paragraphs[0].add_run()
        run.text = text
        run.font.size = Pt(18.0)
        run.font.color.rgb = RGBColor(10, 10, 11)
        set_run_font(run, family)
        slide.notes_slide.notes_text_frame.text = f"{family} notes"
    prs.save(str(path))
    return path


# ---------------------------------------------------------------------------
# 1) Design editability font policy / hook / redaction
# ---------------------------------------------------------------------------


def test_design_editability_font_policy_hook_and_redaction(tmp_path: Path) -> None:
    out = build_from_blueprint(
        _explicit_deck(), tmp_path / "explicit", policy=_explicit_policy()
    )
    assert out.success is True and out.pptx_path is not None and out.report is not None

    design_ok = evaluate_editability(
        out.pptx_path,
        GatePolicy(require_notes=True, allowed_font_families=tuple(EXPLICIT_FAMILIES)),
    )
    assert design_ok.checks["require_font_family"]["ok"] is True
    assert design_ok.checks["require_font_family"]["actual_families"] == sorted(
        EXPLICIT_FAMILIES
    )
    assert design_ok.fonts == sorted(EXPLICIT_FAMILIES)
    assert design_ok.fonts_compliant is True

    design_bad = evaluate_editability(out.pptx_path, GatePolicy(require_notes=True))
    assert design_bad.checks["require_font_family"]["ok"] is False
    assert design_bad.font_family_violations > 0
    assert design_bad.fonts_compliant is False

    hook_report = out.report.to_dict()
    hook_ok = editability_from_adapter_report(
        hook_report,
        GatePolicy(allowed_font_families=tuple(EXPLICIT_FAMILIES)),
    )
    assert hook_ok.checks["require_font_family"]["ok"] is True
    assert hook_ok.checks["require_font_family"]["actual_families"] == sorted(
        EXPLICIT_FAMILIES
    )
    hook_bad = editability_from_adapter_report(hook_report)
    assert hook_bad.checks["require_font_family"]["ok"] is False
    assert hook_bad.font_family_violations > 0

    redacted = evaluate_editability(
        out.pptx_path,
        GatePolicy(
            require_notes=True,
            allowed_font_families=tuple(EXPLICIT_FAMILIES)
            + ("/home/alice/private/secret.ttf",),
        ),
    )
    payload_text = json.dumps(redacted.to_dict(), ensure_ascii=False)
    assert "/home/alice" not in payload_text
    assert "<redacted-path>" in payload_text


def test_editability_hook_empty_font_lists_fall_back_to_legacy_font_family() -> None:
    report = {
        "slide_count": 1,
        "native_object_ratio": 1.0,
        "editable_text_chars": 10,
        "notes_page_count": 1,
        "font_runs": 5,
        "fonts_missing_ea_cs": 0,
        "min_font_pt": 18.0,
        "external_relationships": 0,
        "fonts": [],
        "font_families": [],
        "font_family": "Archivo,Newsreader",
    }
    ok = editability_from_adapter_report(
        report,
        GatePolicy(allowed_font_families=("Archivo", "Newsreader")),
    )
    assert ok.fonts == ["Archivo", "Newsreader"]
    assert ok.checks["require_font_family"]["ok"] is True
    assert ok.checks["require_font_family"]["actual_families"] == [
        "Archivo",
        "Newsreader",
    ]
    bad = editability_from_adapter_report(report)
    assert bad.checks["require_font_family"]["ok"] is False
    assert bad.font_family_violations > 0

    legacy_string = dict(report)
    legacy_string["fonts"] = "Microsoft YaHei"
    legacy_string["font_family"] = ""
    legacy_ok = editability_from_adapter_report(legacy_string)
    assert legacy_ok.fonts == ["Microsoft YaHei"]
    assert legacy_ok.checks["require_font_family"]["ok"] is True

    string_families = dict(report)
    string_families["font_families"] = "Archivo,Newsreader"
    string_families["font_family"] = ""
    string_ok = editability_from_adapter_report(
        string_families,
        GatePolicy(allowed_font_families=("Archivo", "Newsreader")),
    )
    assert string_ok.fonts == ["Archivo", "Newsreader"]
    assert string_ok.checks["require_font_family"]["ok"] is True


def test_editability_missing_font_family_and_ea_cs_still_violation(
    tmp_path: Path,
) -> None:
    path = tmp_path / "missing-font.pptx"
    prs = Presentation()
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    box = slide.shapes.add_textbox(Inches(1), Inches(1), Inches(5), Inches(1))
    run = box.text_frame.paragraphs[0].add_run()
    run.text = "无字体声明"
    run.font.size = Pt(18)
    slide.notes_slide.notes_text_frame.text = "note"
    prs.save(str(path))
    report = evaluate_editability(path, GatePolicy(require_font_family="Archivo"))
    assert report.checks["require_font_family"]["ok"] is False
    assert report.checks["require_font_family"]["actual_families"] == []
    assert report.checks["require_ea_font"]["ok"] is False
    assert report.fonts_missing_ea_cs > 0


# ---------------------------------------------------------------------------
# 2) Design GatePolicy reading/projection tiers
# ---------------------------------------------------------------------------


def test_design_gate_policy_reading_projection_and_hook_tiers(
    tmp_path: Path,
) -> None:
    deck = _simple_reading_deck()
    built = build_from_blueprint(deck, tmp_path / "reading-ok")
    assert built.success is True and built.pptx_path is not None and built.report is not None

    projection_equiv = evaluate_editability(
        built.pptx_path, GatePolicy(min_font_pt=19.5)
    )
    assert projection_equiv.checks["min_font_pt"]["ok"] is False
    assert projection_equiv.policy["font_size_mode"] == "projection"

    default_report = evaluate_editability(built.pptx_path)
    assert default_report.checks["min_font_pt"]["ok"] is True
    assert default_report.checks["min_font_pt"]["limit"] == 13.0
    assert default_report.policy["min_font_pt"] == 13.0
    assert default_report.policy["font_size_mode"] == "projection"

    reading = evaluate_editability(
        built.pptx_path, GatePolicy(font_size_mode="reading")
    )
    assert reading.checks["min_font_pt"]["ok"] is True
    assert reading.checks["min_font_pt"]["limit"] == 9.0
    assert reading.checks["min_font_pt"]["mode"] == "reading"
    assert reading.policy["reading_min_font_pt"] == 9.0

    strict_reading = evaluate_editability(
        built.pptx_path,
        GatePolicy(font_size_mode="reading", reading_min_font_pt=14.0),
    )
    assert strict_reading.checks["min_font_pt"]["ok"] is False
    assert strict_reading.checks["min_font_pt"]["limit"] == 14.0

    policy = GatePolicy(
        allowed_font_families=("Archivo",),
        font_size_mode="reading",
        reading_min_font_pt=10.0,
    )
    assert GatePolicy.from_dict(policy.to_dict()) == policy
    with pytest.raises(DesignValidationError):
        GatePolicy(font_size_mode="other")
    with pytest.raises(DesignValidationError):
        GatePolicy(reading_min_font_pt=0.0)
    with pytest.raises(DesignValidationError):
        GatePolicy.from_dict({"font_size_mode": "other"})
    with pytest.raises(DesignValidationError) as err:
        GatePolicy(allowed_font_families="Archivo")  # type: ignore[arg-type]
    assert "可为空" in str(err.value)
    assert GatePolicy(allowed_font_families=()).allowed_families() == (
        "Microsoft YaHei",
    )
    assert GatePolicy(allowed_font_families=[]).allowed_families() == (
        "Microsoft YaHei",
    )

    hook = editability_from_adapter_report(
        built.report.to_dict(), GatePolicy(font_size_mode="reading")
    )
    assert hook.checks["min_font_pt"]["ok"] is True
    hook_projection = editability_from_adapter_report(
        built.report.to_dict(), GatePolicy(min_font_pt=19.5)
    )
    assert hook_projection.checks["min_font_pt"]["ok"] is False


# ---------------------------------------------------------------------------
# 3) DesignProfile reading mode / constraints / heuristic typography
# ---------------------------------------------------------------------------


def test_design_profile_reading_mode_allowed_fonts_and_diagnostics() -> None:
    layout = LayoutConstraints(
        diagram_min_primitives=5, diagram_density_multiplier=2.5
    )
    assert LayoutConstraints.from_dict(layout.to_dict()) == layout
    with pytest.raises(DesignValidationError):
        LayoutConstraints(diagram_density_multiplier=0.5).validate()
    typo = TypographyConstraints(
        allowed_fonts=["Microsoft YaHei"],
        font_size_mode="reading",
        reading_min_font_pt=9.5,
    )
    assert TypographyConstraints.from_dict(typo.to_dict()) == typo
    with pytest.raises(DesignValidationError):
        TypographyConstraints(
            allowed_fonts=["Microsoft YaHei"], font_size_mode="weird"
        ).validate()

    data = _reading_profile_data()
    profile = validate_profile_data(data)
    assert isinstance(profile, DesignProfile)
    assert profile.typography_constraints.font_size_mode == "reading"
    assert profile.typography_constraints.effective_min_font_pt() == 9.0
    roundtrip = DesignProfile.model_validate_json(profile.model_dump_json())
    assert roundtrip.to_dict() == profile.to_dict()

    small_body = DeckStructure(
        pages=[
            PageStructure(
                page=1,
                elements=[
                    _el("p1-e1", text="标题句子", size=32.0, is_title=True),
                    _el(
                        "p1-e2",
                        left=0.8,
                        top=2.0,
                        width=10.5,
                        height=0.9,
                        text="阅读型正文 12pt",
                        size=12.0,
                        fonts=("Microsoft YaHei",),
                        is_title=False,
                    ),
                ],
                notes="备注",
            )
        ]
    )
    projection_findings = HeuristicCritic().critique(
        ReviewRequest(profile=default_profile(), structure=small_body)
    ).findings
    assert "TYPO002" in {finding.rule_id for finding in projection_findings}
    reading_findings = HeuristicCritic().critique(
        ReviewRequest(profile=profile, structure=small_body)
    ).findings
    reading_ids = {finding.rule_id for finding in reading_findings}
    # 12pt is below the global MIN_RUN_SIZE=13pt hard floor, so reading mode
    # still flags it on the structure path; TYPO004 uses the profile min_body.
    assert "TYPO002" in reading_ids
    assert "TYPO004" not in reading_ids

    too_small = DeckStructure(
        pages=[
            PageStructure(
                page=1,
                elements=[
                    _el("p1-e1", text="标题句子", size=32.0, is_title=True),
                    _el(
                        "p1-e2",
                        left=0.8,
                        top=2.0,
                        width=10.5,
                        height=0.9,
                        text="过小正文",
                        size=8.0,
                        fonts=("Microsoft YaHei",),
                        is_title=False,
                    ),
                ],
                notes="备注",
            )
        ]
    )
    too_small_ids = {
        finding.rule_id
        for finding in HeuristicCritic()
        .critique(ReviewRequest(profile=profile, structure=too_small))
        .findings
    }
    assert "TYPO002" in too_small_ids

    bad = _reading_profile_data(font_size_mode="invalid")
    with pytest.raises(DesignValidationError):
        validate_profile_data(bad)


def test_heuristic_profile_allowed_fonts_on_pptx_path(tmp_path: Path) -> None:
    path = _archivo_pptx(tmp_path)
    structure = extract_structure(path)
    profile = validate_profile_data(_reading_profile_data())
    custom_result = HeuristicCritic().critique(
        ReviewRequest(profile=profile, structure=structure, pptx_path=path)
    )
    custom_ids = {finding.rule_id for finding in custom_result.findings}
    assert "TYPO001" not in custom_ids

    default_result = HeuristicCritic().critique(
        ReviewRequest(
            profile=default_profile(), structure=structure, pptx_path=path
        )
    )
    assert "TYPO001" in {finding.rule_id for finding in default_result.findings}


def test_pptx_reading_profile_typo002_filter_message_and_floor(
    tmp_path: Path,
) -> None:
    path = _sized_pptx(tmp_path, (10.0, 12.0, 13.0))
    structure = extract_structure(path)
    profile = validate_profile_data(_reading_profile_data())
    result = HeuristicCritic().critique(
        ReviewRequest(profile=profile, structure=structure, pptx_path=path)
    )
    typo002_messages = sorted(
        f.message for f in result.findings if f.rule_id == "TYPO002"
    )
    assert len(typo002_messages) == 2
    assert any("10.0pt" in message for message in typo002_messages)
    assert any("12.0pt" in message for message in typo002_messages)
    assert not any("13.0pt" in message for message in typo002_messages)
    typo001 = [f for f in result.findings if f.rule_id == "TYPO001"]
    assert not typo001

    # Explicit reading_min_font_pt below the 13pt global hard floor is clamped
    # identically to the structure path: 10-12.9pt still fails TYPO002.
    clamped = HeuristicCritic().critique(
        ReviewRequest(
            profile=validate_profile_data(_reading_profile_data(reading_min_font_pt=5.0)),
            structure=structure,
            pptx_path=path,
        )
    )
    clamped_messages = sorted(
        f.message for f in clamped.findings if f.rule_id == "TYPO002"
    )
    assert clamped_messages == typo002_messages

    projection = HeuristicCritic().critique(
        ReviewRequest(
            profile=default_profile(), structure=structure, pptx_path=path
        )
    )
    projection_messages = sorted(
        f.message for f in projection.findings if f.rule_id == "TYPO002"
    )
    assert projection_messages == typo002_messages

    # Above-floor reading relaxation still filters matching TYPO002 findings.
    relaxed_profile = validate_profile_data(
        _reading_profile_data(
            min_font_pt=18,
            min_body_pt=18,
            min_title_pt=24,
            reading_min_font_pt=14.0,
        )
    )
    synthetic = ReviewFinding(
        severity="critical",
        dimension="typography",
        rule_id="TYPO002",
        message="字号 15.0pt 低于下限 18：'x'",
        actionable_fix="fix",
        page=1,
        evidence="P1 字号 15.0pt 低于下限 18：'x'",
    )
    assert _filter_gate_findings_for_profile(
        [synthetic], structure, relaxed_profile
    ) == []


def test_typo001_suppression_requires_observed_fonts_and_page_scope(
    tmp_path: Path,
) -> None:
    path = _archivo_pptx(tmp_path)
    profile = validate_profile_data(_reading_profile_data())

    # Gate has a TYPO001 for Archivo, but observed structure fonts are empty:
    # vacuous subset must NOT suppress the violation.
    no_font_structure = DeckStructure(
        pages=[
            PageStructure(
                page=1,
                elements=[
                    _el(
                        "p1-e1",
                        text="Unknown font",
                        size=32.0,
                        fonts=(),
                        is_title=True,
                    )
                ],
                notes="notes",
            )
        ]
    )
    empty_obs = HeuristicCritic().critique(
        ReviewRequest(
            profile=profile,
            structure=no_font_structure,
            pptx_path=path,
        )
    )
    assert "TYPO001" in {f.rule_id for f in empty_obs.findings}

    mixed_path = _two_font_pptx(tmp_path)
    mixed_structure = extract_structure(mixed_path)
    mixed = HeuristicCritic().critique(
        ReviewRequest(
            profile=profile,
            structure=mixed_structure,
            pptx_path=mixed_path,
        )
    )
    typo001_pages = {
        f.page for f in mixed.findings if f.rule_id == "TYPO001"
    }
    assert typo001_pages == {2}

    # Allowed page + a gate finding for an unobserved risky font (e.g. chart /
    # graphic-frame / master/layout run) must keep TYPO001; only findings whose
    # offending fonts are observed and whitelisted are suppressed.
    observed_structure = DeckStructure(
        pages=[
            PageStructure(
                page=1,
                elements=[
                    _el(
                        "p1-e1",
                        text="Allowed page",
                        size=32.0,
                        fonts=("Archivo",),
                        is_title=True,
                    )
                ],
                notes="notes",
            )
        ]
    )
    allowed_finding = ReviewFinding(
        severity="critical",
        dimension="typography",
        rule_id="TYPO001",
        message="字体非Microsoft YaHei：'Allowed page' -> {'Archivo'}",
        actionable_fix="fix",
        page=1,
        evidence="P1 字体非Microsoft YaHei：'Allowed page' -> {'Archivo'}",
    )
    unobserved_finding = ReviewFinding(
        severity="critical",
        dimension="typography",
        rule_id="TYPO001",
        message="字体非Microsoft YaHei：'chart label' -> {'Arial'}",
        actionable_fix="fix",
        page=1,
        evidence="P1 字体非Microsoft YaHei：'chart label' -> {'Arial'}",
    )
    filtered = _filter_gate_findings_for_profile(
        [allowed_finding, unobserved_finding], observed_structure, profile
    )
    assert filtered == [unobserved_finding]


def test_reading_mode_hard_floor_and_relaxation_above_floor() -> None:
    data = _reading_profile_data(reading_min_font_pt=5.0)
    below_floor_profile = validate_profile_data(data)
    structure = DeckStructure(
        pages=[
            PageStructure(
                page=1,
                elements=[
                    _el("p1-e1", text="标题句子", size=32.0, is_title=True),
                    _el(
                        "p1-e2",
                        left=0.8,
                        top=2.0,
                        width=10.5,
                        height=0.9,
                        text="低于硬下限",
                        size=12.0,
                        fonts=("Microsoft YaHei",),
                        is_title=False,
                    ),
                ],
                notes="备注",
            )
        ]
    )
    below_ids = {
        f.rule_id
        for f in HeuristicCritic()
        .critique(ReviewRequest(profile=below_floor_profile, structure=structure))
        .findings
    }
    assert "TYPO002" in below_ids

    relaxed_data = _reading_profile_data(
        min_font_pt=18,
        min_body_pt=18,
        min_title_pt=24,
        reading_min_font_pt=14.0,
    )
    reading_profile = validate_profile_data(relaxed_data)
    projection_data = dict(relaxed_data)
    projection_data["typography_constraints"] = dict(
        relaxed_data["typography_constraints"], font_size_mode="projection"
    )
    projection_profile = validate_profile_data(projection_data)
    mid_structure = DeckStructure(
        pages=[
            PageStructure(
                page=1,
                elements=[
                    _el("p1-e1", text="标题句子", size=32.0, is_title=True),
                    _el(
                        "p1-e2",
                        left=0.8,
                        top=2.0,
                        width=10.5,
                        height=0.9,
                        text="投影 18pt 到阅读 14pt",
                        size=16.0,
                        fonts=("Microsoft YaHei",),
                        is_title=False,
                    ),
                ],
                notes="备注",
            )
        ]
    )
    projection_ids = {
        f.rule_id
        for f in HeuristicCritic()
        .critique(
            ReviewRequest(profile=projection_profile, structure=mid_structure)
        )
        .findings
    }
    reading_ids = {
        f.rule_id
        for f in HeuristicCritic()
        .critique(ReviewRequest(profile=reading_profile, structure=mid_structure))
        .findings
    }
    assert "TYPO002" in projection_ids
    assert "TYPO002" not in reading_ids
    with pytest.raises(DesignValidationError):
        TypographyConstraints(
            allowed_fonts=["Microsoft YaHei"],
            font_size_mode="reading",
            reading_min_font_pt=0.0,
        ).validate()


# ---------------------------------------------------------------------------
# 4) AESTH-004 design source compatibility hook
# ---------------------------------------------------------------------------


def test_design_source_font_hook_stylepack_and_dict(tmp_path: Path) -> None:
    pack = get_stylepack("swiss")
    families = design_source_allowed_font_families(pack)
    assert "Microsoft YaHei" in families
    policy = design_source_to_gate_policy(pack, require_notes=True)
    assert "Microsoft YaHei" in policy.allowed_families()
    assert policy.require_notes is True

    source = resolve_design_source(style_id="swiss")
    source_policy = design_source_to_gate_policy(
        source, font_size_mode="reading", reading_min_font_pt=10.0
    )
    assert source_policy.font_size_mode == "reading"
    assert source_policy.reading_min_font_pt == 10.0
    assert "Microsoft YaHei" in source_policy.allowed_families()

    custom_source = {"tokens": {"fonts": {"allowed": ["Archivo", "Newsreader"]}}}
    custom = design_source_to_gate_policy(custom_source)
    assert custom.allowed_families() == ("Archivo", "Newsreader")
    base_policy = GatePolicy(allowed_font_families=("BaseFont",))
    source_wins = design_source_to_gate_policy(
        custom_source, base_policy=base_policy
    )
    assert source_wins.allowed_families() == ("Archivo", "Newsreader")
    override_wins = design_source_to_gate_policy(
        custom_source,
        allowed_font_families=("OverrideFont", "OverrideMono"),
    )
    assert override_wins.allowed_families() == ("OverrideFont", "OverrideMono")
    assert design_source_allowed_font_families(source)

    object_source = SimpleNamespace(
        tokens=SimpleNamespace(
            fonts=SimpleNamespace(
                allowed=["Archivo", "Newsreader"],
                body="Archivo",
                display="Newsreader",
                mono="IBM Plex Mono",
            )
        )
    )
    assert design_source_allowed_font_families(object_source) == [
        "Archivo",
        "Newsreader",
    ]
    attrs_only = SimpleNamespace(
        tokens=SimpleNamespace(
            fonts=SimpleNamespace(
                body="Archivo", display="Newsreader", mono="IBM Plex Mono"
            )
        )
    )
    assert design_source_allowed_font_families(attrs_only) == [
        "Archivo",
        "Newsreader",
        "IBM Plex Mono",
    ]

    desk = _simple_reading_deck()
    built = build_from_blueprint(desk, tmp_path / "style-hook")
    assert built.success is True and built.pptx_path is not None
    report = evaluate_editability(built.pptx_path, source_policy)
    assert report.checks["require_font_family"]["ok"] is True
    assert report.checks["min_font_pt"]["mode"] == "reading"


# ---------------------------------------------------------------------------
# 5) Heuristic calibration (slop / dark / density)
# ---------------------------------------------------------------------------


def _c_like_pages() -> list[PageStructure]:
    elements: list[ElementStructure] = [
        _el(
            "p1-bg",
            kind="shape",
            left=0.0,
            top=0.0,
            width=20.0,
            height=11.25,
            text="",
            size=None,
            fonts=(),
            is_title=False,
            fill_color="0B1116",
        ),
        _el(
            "p1-rail",
            left=0.98,
            top=0.49,
            width=5.68,
            height=0.31,
            text="AIOS / BASE ARCHITECTURE // SHEET 01 / 14",
            size=13.5,
            is_title=False,
        ),
        _el(
            "p1-kicker",
            left=2.37,
            top=0.93,
            width=3.02,
            height=0.33,
            text="接入配置 / CONFIG ONLY",
            size=15.0,
            is_title=False,
        ),
        _el(
            "p1-title",
            left=0.98,
            top=1.29,
            width=14.44,
            height=1.03,
            text="Gateway 怎么接：改两段配置，不动源码",
            size=51.0,
            is_title=False,
        ),
        _el(
            "p1-grid",
            kind="line",
            left=0.0,
            top=1.0,
            width=20.0,
            height=0.0104,
            text="",
            size=None,
            fonts=(),
            is_title=False,
            fill_color="121C22",
        ),
        _el(
            "p1-kicker-bar",
            kind="shape",
            left=1.0,
            top=1.0938,
            width=0.2708,
            height=0.0208,
            text="",
            size=None,
            fonts=(),
            is_title=False,
            fill_color="FFB000",
        ),
        _el(
            "p1-header-bar",
            kind="shape",
            left=1.0,
            top=0.30,
            width=3.0,
            height=0.12,
            text="",
            size=None,
            fonts=(),
            is_title=False,
            fill_color="FFB000",
        ),
    ]
    for index in range(4):
        elements.append(
            _el(
                f"p1-track-{index}",
                kind="shape",
                left=4.0,
                top=8.0 + index * 0.4,
                width=6.0,
                height=0.15,
                text="",
                size=None,
                fonts=(),
                is_title=False,
                fill_color="191E23",
            )
        )
    elements.append(
        _el(
            "p1-fill",
            kind="shape",
            left=4.0,
            top=8.4,
            width=2.0,
            height=0.15,
            text="",
            size=None,
            fonts=(),
            is_title=False,
            fill_color="7CC8D8",
        )
    )
    for index in range(24):
        elements.append(
            _el(
                f"p1-label-{index}",
                left=1.0 + (index % 2) * 9.0,
                top=2.6 + (index // 2) * 0.36,
                width=3.5,
                height=0.30,
                text=f"配置项 {index} 说明文本用于填充信息密度",
                size=14.25,
                is_title=False,
            )
        )
    return [PageStructure(page=1, elements=elements, notes="备注")]


def test_heuristic_calibrated_no_false_slop_empty_or_density() -> None:
    structure = DeckStructure(
        pages=_c_like_pages(), slide_width_in=20.0, slide_height_in=11.25
    )
    renders = RenderFeatures(
        pages=[
            PageRenderFeatures(
                page=1,
                role="content",
                ink_ratio=0.1481,
                max_empty_ratio=0.52,
                empty_page=True,
                excess_whitespace=True,
                dark_full_bleed=False,
            )
        ]
    )
    findings = HeuristicCritic().critique(
        ReviewRequest(
            profile=default_profile(),
            structure=structure,
            render_features=renders,
        )
    ).findings
    ids = {finding.rule_id for finding in findings}
    forbidden = {
        "SLOP001",
        "SLOP002",
        "VISUAL001",
        "VISUAL002",
        "HIER002",
        "HIER003",
        "HIER004",
        "LAYOUT004",
        "DENSITY001",
    }
    assert not forbidden & ids, sorted(ids)


def test_heuristic_real_slop_and_empty_page_still_fail() -> None:
    title = _el("p1-e1", text="季度增长来自留存", size=32.0, is_title=True)
    body = _el(
        "p1-e2",
        left=0.8,
        top=2.0,
        width=10.5,
        height=0.9,
        text="留存提升 12%",
        size=18.0,
        is_title=False,
    )
    underline = _el(
        "p1-x1",
        kind="shape",
        left=1.0,
        top=1.4,
        width=4.0,
        height=0.06,
        text="",
        size=None,
        fonts=(),
        is_title=False,
    )
    underline_page = DeckStructure(
        pages=[PageStructure(page=1, elements=[title, body, underline], notes="备注")]
    )
    underline_ids = {
        f.rule_id
        for f in HeuristicCritic()
        .critique(ReviewRequest(profile=default_profile(), structure=underline_page))
        .findings
    }
    assert "SLOP001" in underline_ids

    isolated = _el(
        "p1-x1",
        kind="shape",
        left=5.0,
        top=4.5,
        width=3.0,
        height=0.12,
        text="",
        size=None,
        fonts=(),
        is_title=False,
    )
    isolated_page = DeckStructure(
        pages=[PageStructure(page=1, elements=[title, body, isolated], notes="备注")]
    )
    isolated_ids = {
        f.rule_id
        for f in HeuristicCritic()
        .critique(ReviewRequest(profile=default_profile(), structure=isolated_page))
        .findings
    }
    assert "SLOP002" in isolated_ids

    light_structure = DeckStructure(
        pages=[PageStructure(page=1, elements=[title, body], notes="备注")]
    )
    empty_light = RenderFeatures(
        pages=[
            PageRenderFeatures(
                page=1,
                role="content",
                ink_ratio=0.10,
                max_empty_ratio=0.80,
                empty_page=True,
                excess_whitespace=True,
            )
        ]
    )
    light_ids = {
        f.rule_id
        for f in HeuristicCritic()
        .critique(
            ReviewRequest(
                profile=default_profile(),
                structure=light_structure,
                render_features=empty_light,
            )
        )
        .findings
    }
    assert "VISUAL001" in light_ids
    assert "VISUAL002" in light_ids

    dark_page = PageStructure(
        page=1,
        elements=[
            _el(
                "p1-bg",
                kind="shape",
                left=0.0,
                top=0.0,
                width=13.333,
                height=7.5,
                text="",
                size=None,
                fonts=(),
                is_title=False,
                fill_color="0B1116",
            ),
            title,
            body,
        ],
        notes="备注",
    )
    dark_structure = DeckStructure(pages=[dark_page])
    empty_dark = RenderFeatures(
        pages=[
            PageRenderFeatures(
                page=1,
                role="content",
                ink_ratio=0.0,
                max_empty_ratio=0.95,
                empty_page=True,
                excess_whitespace=True,
            )
        ]
    )
    dark_ids = {
        f.rule_id
        for f in HeuristicCritic()
        .critique(
            ReviewRequest(
                profile=default_profile(),
                structure=dark_structure,
                render_features=empty_dark,
            )
        )
        .findings
    }
    assert "VISUAL001" in dark_ids


def test_dark_full_bleed_existing_path_not_relaxed() -> None:
    title = _el("p1-e1", text="季度增长来自留存", size=32.0, is_title=True)
    body = _el(
        "p1-e2",
        left=0.8,
        top=2.0,
        width=10.5,
        height=0.9,
        text="留存提升 12%",
        size=18.0,
        is_title=False,
    )
    light_structure = DeckStructure(
        pages=[PageStructure(page=1, elements=[title, body], notes="备注")]
    )
    flag_render = RenderFeatures(
        pages=[
            PageRenderFeatures(
                page=1,
                role="content",
                ink_ratio=0.03,
                max_empty_ratio=0.85,
                empty_page=True,
                excess_whitespace=True,
                dark_full_bleed=True,
            )
        ]
    )
    flag_ids = {
        f.rule_id
        for f in HeuristicCritic()
        .critique(
            ReviewRequest(
                profile=default_profile(),
                structure=light_structure,
                render_features=flag_render,
            )
        )
        .findings
    }
    assert "VISUAL001" in flag_ids
    assert "VISUAL002" in flag_ids

    dark_page = PageStructure(
        page=1,
        elements=[
            _el(
                "p1-bg",
                kind="shape",
                left=0.0,
                top=0.0,
                width=13.333,
                height=7.5,
                text="",
                size=None,
                fonts=(),
                is_title=False,
                fill_color="0B1116",
            ),
            title,
            body,
        ],
        notes="备注",
    )
    dark_structure = DeckStructure(pages=[dark_page])
    low_structural = RenderFeatures(
        pages=[
            PageRenderFeatures(
                page=1,
                role="content",
                ink_ratio=0.03,
                max_empty_ratio=0.85,
                empty_page=True,
                excess_whitespace=True,
                dark_full_bleed=False,
            )
        ]
    )
    low_ids = {
        f.rule_id
        for f in HeuristicCritic()
        .critique(
            ReviewRequest(
                profile=default_profile(),
                structure=dark_structure,
                render_features=low_structural,
            )
        )
        .findings
    }
    assert "VISUAL001" in low_ids

    good_structural = RenderFeatures(
        pages=[
            PageRenderFeatures(
                page=1,
                role="content",
                ink_ratio=0.148,
                max_empty_ratio=0.52,
                empty_page=True,
                excess_whitespace=True,
                dark_full_bleed=False,
            )
        ]
    )
    good_ids = {
        f.rule_id
        for f in HeuristicCritic()
        .critique(
            ReviewRequest(
                profile=default_profile(),
                structure=dark_structure,
                render_features=good_structural,
            )
        )
        .findings
    }
    assert "VISUAL001" not in good_ids
    assert "VISUAL002" not in good_ids

    both_render = RenderFeatures(
        pages=[
            PageRenderFeatures(
                page=1,
                role="content",
                ink_ratio=0.03,
                max_empty_ratio=0.85,
                empty_page=True,
                excess_whitespace=True,
                dark_full_bleed=True,
            )
        ]
    )
    both_ids = {
        f.rule_id
        for f in HeuristicCritic()
        .critique(
            ReviewRequest(
                profile=default_profile(),
                structure=dark_structure,
                render_features=both_render,
            )
        )
        .findings
    }
    assert "VISUAL001" in both_ids
    assert "VISUAL002" in both_ids


def test_profile_density_overrides_keep_text_only_checks_strict() -> None:
    architecture_elements: list[ElementStructure] = [
        _el("p1-e1", text="标题句子", size=32.0, is_title=True)
    ]
    for index in range(5):
        architecture_elements.append(
            _el(
                f"p1-p{index}",
                kind="shape",
                left=0.5 + index * 2.2,
                top=1.2,
                width=1.8,
                height=1.0,
                text="",
                size=None,
                fonts=(),
                is_title=False,
            )
        )
    for index in range(32):
        architecture_elements.append(
            _el(
                f"p1-t{index}",
                left=0.8 + (index % 3) * 4.2,
                top=2.5 + (index // 3) * 0.35,
                width=3.5,
                height=0.30,
                text=f"架构说明文本条目 {index} 保持信息密集",
                size=18.0,
                is_title=False,
            )
        )
    architecture = DeckStructure(
        pages=[PageStructure(page=1, elements=architecture_elements, notes="备注")]
    )
    default_ids = {
        f.rule_id
        for f in HeuristicCritic()
        .critique(ReviewRequest(profile=default_profile(), structure=architecture))
        .findings
    }
    assert "LAYOUT004" not in default_ids
    assert "DENSITY001" not in default_ids

    strict_data = default_profile().to_dict()
    strict_data["profile_id"] = "consulting-strict-density"
    strict_data["layout_constraints"]["diagram_density_multiplier"] = 1.0
    strict_profile = validate_profile_data(strict_data)
    strict_ids = {
        f.rule_id
        for f in HeuristicCritic()
        .critique(ReviewRequest(profile=strict_profile, structure=architecture))
        .findings
    }
    assert "LAYOUT004" in strict_ids
    assert "DENSITY001" in strict_ids

    text_only_elements: list[ElementStructure] = [
        _el("p1-e1", text="标题句子", size=32.0, is_title=True)
    ]
    for index in range(20):
        text_only_elements.append(
            _el(
                f"p1-x{index}",
                left=0.8,
                top=1.5 + index * 0.22,
                width=5.0,
                height=0.18,
                text="纯文本要点内容" * 4,
                size=18.0,
                is_title=False,
            )
        )
    text_only = DeckStructure(
        pages=[PageStructure(page=1, elements=text_only_elements, notes="备注")]
    )
    text_only_ids = {
        f.rule_id
        for f in HeuristicCritic()
        .critique(ReviewRequest(profile=default_profile(), structure=text_only))
        .findings
    }
    assert "LAYOUT004" in text_only_ids
    assert "DENSITY001" in text_only_ids


def test_analyze_render_images_dark_page_calibration(tmp_path: Path) -> None:
    from PIL import Image, ImageDraw

    structure = DeckStructure(
        pages=_c_like_pages(), slide_width_in=20.0, slide_height_in=11.25
    )
    img = Image.new("RGB", (640, 360), (11, 17, 22))
    draw = ImageDraw.Draw(img)
    draw.rectangle([40, 60, 600, 100], fill=(238, 241, 236))
    draw.rectangle([40, 140, 320, 180], fill=(124, 200, 216))
    draw.rectangle([40, 220, 500, 260], fill=(255, 176, 0))
    png = tmp_path / "dark.png"
    img.save(png)
    features, _ = analyze_render_images([png], 1, roles=["content"])
    page_f = features.pages[0]
    assert page_f.ink_ratio is not None and page_f.ink_ratio > 0.05
    findings = HeuristicCritic().critique(
        ReviewRequest(
            profile=default_profile(),
            structure=structure,
            render_features=RenderFeatures(pages=[page_f]),
        )
    ).findings
    assert "VISUAL001" not in {finding.rule_id for finding in findings}

    blank_png = tmp_path / "blank-dark.png"
    Image.new("RGB", (640, 360), (11, 17, 22)).save(blank_png)
    blank_features, _ = analyze_render_images([blank_png], 1, roles=["content"])
    blank_findings = HeuristicCritic().critique(
        ReviewRequest(
            profile=default_profile(),
            structure=structure,
            render_features=RenderFeatures(pages=blank_features.pages),
        )
    ).findings
    assert "VISUAL001" in {finding.rule_id for finding in blank_findings}


def test_radius_zero_rebuild_not_empty_rounded_card_false_positive(
    tmp_path: Path,
) -> None:
    page = NativePageBlueprint(
        background="#F4F6FA",
        title="直角卡片",
        shapes=[
            NativeShape(
                rect=NativeRect(0.06, 0.30, 0.30, 0.20),
                kind="rect",
                radius=0.0,
                fill="#E5E7EB",
            ),
            NativeShape(
                rect=NativeRect(0.40, 0.30, 0.30, 0.20),
                kind="rounded_rect",
                radius=0.08,
                fill="#E5E7EB",
            ),
        ],
        notes="radius notes",
    )
    built = build_from_blueprint(
        NativeDeckBlueprint(title="Radius", pages=[page]), tmp_path / "radius-deck"
    )
    assert built.success is True and built.pptx_path is not None
    structure = extract_structure(built.pptx_path)
    shapes = [
        e for e in structure.pages[0].elements if e.kind == "shape" and e.fill_color
    ]
    rounded_flags = [e.is_rounded for e in shapes]
    assert rounded_flags.count(False) >= 2
    assert rounded_flags.count(True) == 1
    findings = HeuristicCritic().critique(
        ReviewRequest(profile=default_profile(), structure=structure)
    ).findings
    assert "SLOP004" not in {finding.rule_id for finding in findings}
