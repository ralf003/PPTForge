"""AESTH-006 native fidelity, font policy, radius, reading tier and heuristic calibration."""

from __future__ import annotations

import json
import zipfile
from pathlib import Path
from typing import Any
from xml.etree import ElementTree as ET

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
    NativeTable,
    NativeTextBlock,
    NativeTextRun,
    build_from_blueprint,
    slideforge_native,
)
from pptforge.adapters._vendor.slideforge import SOURCE_COMMIT
from pptforge.adapters._vendor.slideforge import pptx_kit as K
from pptforge.adapters.contract import GatePolicy as AdapterGatePolicy
from pptforge.adapters.errors import BlueprintValidationError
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
from pptforge.design.structure import analyze_render_images
from pptforge.engine.fonts import set_run_font
from pptforge.gates.ooxml import validate_pptx_package

A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"
P_NS = "http://schemas.openxmlformats.org/presentationml/2006/main"
EXPLICIT_FAMILIES = ["Archivo", "IBM Plex Mono", "IBM Plex Sans", "Newsreader"]


# ---------------------------------------------------------------------------
# helpers
# ---------------------------------------------------------------------------


def _slide_runs(pptx_path: Path) -> list[tuple[str, str]]:
    """Return ``(part_name, text)`` for every a:r run in slides and notes."""
    out: list[tuple[str, str]] = []
    with zipfile.ZipFile(pptx_path) as archive:
        for name in sorted(archive.namelist()):
            if not (
                name.startswith("ppt/slides/slide") and name.endswith(".xml")
            ) and not (
                name.startswith("ppt/notesSlides/notesSlide") and name.endswith(".xml")
            ):
                continue
            root = ET.fromstring(archive.read(name))
            for run in root.iter(f"{{{A_NS}}}r"):
                text_el = run.find(f"{{{A_NS}}}t")
                if text_el is not None and text_el.text:
                    out.append((name, text_el.text))
    return out


def _runs_detail(pptx_path: Path) -> list[dict[str, Any]]:
    details: list[dict[str, Any]] = []
    with zipfile.ZipFile(pptx_path) as archive:
        for name in sorted(archive.namelist()):
            if not (
                name.startswith("ppt/slides/slide") and name.endswith(".xml")
            ) and not (
                name.startswith("ppt/notesSlides/notesSlide") and name.endswith(".xml")
            ):
                continue
            root = ET.fromstring(archive.read(name))
            for run in root.iter(f"{{{A_NS}}}r"):
                text_el = run.find(f"{{{A_NS}}}t")
                rpr = run.find(f"{{{A_NS}}}rPr")
                faces: dict[str, str | None] = {}
                if rpr is not None:
                    for tag in ("latin", "ea", "cs"):
                        face_el = rpr.find(f"{{{A_NS}}}{tag}")
                        faces[tag] = face_el.get("typeface") if face_el is not None else None
                color_el = None
                if rpr is not None:
                    solid = rpr.find(f"{{{A_NS}}}solidFill")
                    if solid is not None:
                        color_el = solid.find(f"{{{A_NS}}}srgbClr")
                details.append(
                    {
                        "part": name,
                        "text": text_el.text if text_el is not None else "",
                        "faces": faces,
                        "bold": rpr.get("b") if rpr is not None else None,
                        "italic": rpr.get("i") if rpr is not None else None,
                        "spc": rpr.get("spc") if rpr is not None else None,
                        "sz": rpr.get("sz") if rpr is not None else None,
                        "color": color_el.get("val") if color_el is not None else None,
                    }
                )
    return details


def _shape_presets(pptx_path: Path) -> dict[str, dict[str, str | None]]:
    presets: dict[str, dict[str, str | None]] = {}
    with zipfile.ZipFile(pptx_path) as archive:
        root = ET.fromstring(archive.read("ppt/slides/slide1.xml"))
    for shape in root.iter(f"{{{P_NS}}}sp"):
        nv = shape.find(f"{{{P_NS}}}nvSpPr")
        cnv = nv.find(f"{{{P_NS}}}cNvPr") if nv is not None else None
        name = cnv.get("name") if cnv is not None else ""
        geom = shape.find(
            f"{{{P_NS}}}spPr/{{{A_NS}}}prstGeom"
        )
        adj_el = None
        if geom is not None:
            adj_el = geom.find(f"{{{A_NS}}}avLst/{{{A_NS}}}gd")
        presets[name or ""] = {
            "prst": geom.get("prst") if geom is not None else None,
            "adj": adj_el.get("fmla") if adj_el is not None else None,
        }
    return presets


def _explicit_deck() -> NativeDeckBlueprint:
    page = NativePageBlueprint(
        role="content",
        background="#F7F6F1",
        title="Explicit Font Deck",
        title_color="#0A0A0B",
        title_font_family="IBM Plex Sans",
        title_italic=True,
        shapes=[
            NativeShape(
                rect=NativeRect(0.05, 0.25, 0.40, 0.10),
                kind="rect",
                radius=0.0,
                fill="#EEF0F2",
                text="Square",
                text_color="#0A0A0B",
                font_size_pt=14.0,
                source_ref="rect-zero",
            ),
            NativeShape(
                rect=NativeRect(0.50, 0.25, 0.40, 0.10),
                kind="rounded_rect",
                radius=0.08,
                fill="#EEF0F2",
                text="Slanted",
                text_color="#0A0A0B",
                font_size_pt=14.0,
                font_family="Newsreader",
                italic=True,
                source_ref="round-eight",
            ),
        ],
        text_blocks=[
            NativeTextBlock(
                text="Archivo Newsreader Mono",
                rect=NativeRect(0.05, 0.42, 0.90, 0.16),
                font_size_pt=24.0,
                color="#0A0A0B",
                font_family="Archivo",
                char_spacing_pt=0.5,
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
                        char_spacing_pt=1.5,
                    ),
                ],
                source_ref="runs-block",
            ),
            NativeTextBlock(
                text="Fallback Archivo paragraph",
                rect=NativeRect(0.05, 0.63, 0.90, 0.10),
                font_size_pt=18.0,
                color="#0A0A0B",
                source_ref="fallback-block",
            ),
        ],
        tables=[
            NativeTable(
                rect=NativeRect(0.05, 0.78, 0.90, 0.16),
                headers=["Metric", "Value"],
                rows=[["Latency", "12ms"]],
                font_family="IBM Plex Mono",
                header_fill="#0A0A0B",
                stripe_fill="#EEF0F2",
                font_size_pt=14.0,
                header_size_pt=14.0,
                source_ref="font-table",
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
        box = slide.shapes.add_textbox(Inches(left), Inches(top), Inches(width), Inches(height))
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


# ---------------------------------------------------------------------------
# 1) Native blueprint fonts / rich runs / roundtrip
# ---------------------------------------------------------------------------


def test_blueprint_font_runs_roundtrip_and_defaults() -> None:
    run = NativeTextRun(
        text="Rich",
        bold=True,
        italic=True,
        color="#1E2BFF",
        font_family="Archivo",
        font_size_pt=20.0,
        char_spacing_pt=1.25,
    )
    assert NativeTextRun.from_dict(run.to_dict()) == run
    assert NativeTextRun.from_dict({"text": "Plain"}) == NativeTextRun(text="Plain")
    minimal_block = NativeTextBlock(
        text="旧文本", rect=NativeRect(0.1, 0.2, 0.5, 0.1)
    )
    block = NativeTextBlock(
        text="Archivo Mono",
        rect=NativeRect(0.1, 0.2, 0.6, 0.1),
        font_family="Archivo",
        italic=True,
        char_spacing_pt=0.5,
        runs=[
            NativeTextRun(text="Archivo ", bold=True),
            NativeTextRun(text="Mono", font_family="IBM Plex Mono", italic=True),
        ],
    )
    shape = NativeShape(
        rect=NativeRect(0.1, 0.4, 0.4, 0.2),
        text="Shape",
        font_family="Newsreader",
        italic=True,
        char_spacing_pt=1.0,
        runs=[NativeTextRun(text="Shape", bold=False)],
    )
    deck = NativeDeckBlueprint(
        title="Fonts",
        font_family="Archivo",
        pages=[
            NativePageBlueprint(
                title="T",
                title_font_family="IBM Plex Sans",
                subtitle="S",
                subtitle_font_family="Newsreader",
                title_italic=True,
                subtitle_italic=True,
                text_blocks=[block],
                shapes=[shape],
                tables=[
                    NativeTable(
                        rect=NativeRect(0.1, 0.7, 0.5, 0.2),
                        headers=["A"],
                        rows=[["B"]],
                        font_family="IBM Plex Mono",
                    )
                ],
                notes="n",
            )
        ],
    )
    assert NativeDeckBlueprint.from_dict(deck.to_dict()) == deck
    assert NativeDeckBlueprint.from_json(deck.to_json()) == deck
    assert json.loads(json.dumps(deck.to_dict())) == deck.to_dict()
    old_minimal = {
        "title": "Legacy",
        "pages": [
            {
                "background": "#F4F6FA",
                "text_blocks": [
                    {
                        "text": "旧文本",
                        "rect": {"x": 0.1, "y": 0.2, "w": 0.5, "h": 0.1},
                    }
                ],
                "notes": "n",
            }
        ],
    }
    parsed = NativeDeckBlueprint.from_dict(old_minimal)
    parsed_block = parsed.pages[0].text_blocks[0]
    assert parsed_block == minimal_block
    assert parsed.font_family is None
    assert parsed.pages[0].title_font_family is None
    assert parsed.pages[0].shapes == []

    bad_runs = NativeDeckBlueprint(
        title="Bad",
        pages=[
            NativePageBlueprint(
                text_blocks=[
                    NativeTextBlock(
                        text="ABCD",
                        rect=NativeRect(0.1, 0.2, 0.5, 0.1),
                        runs=[NativeTextRun(text="AB")],
                    )
                ],
                notes="n",
            )
        ],
    )
    assert any("runs" in problem for problem in bad_runs.validate())
    with pytest.raises(BlueprintValidationError):
        NativeDeckBlueprint.from_dict(
            {
                "title": "Bad",
                "pages": [
                    {
                        "text_blocks": [
                            {
                                "text": "x",
                                "rect": {"x": 0.1, "y": 0.2, "w": 0.5, "h": 0.1},
                                "font_family": "",
                            }
                        ],
                        "notes": "n",
                    }
                ],
            }
        )
    with pytest.raises(BlueprintValidationError):
        NativeTextRun.from_dict({"text": "x", "unknown": 1})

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


# ---------------------------------------------------------------------------
# 2) Adapter font/run/italic/radius fidelity
# ---------------------------------------------------------------------------


def test_explicit_font_runs_italic_radius_and_notes_xml(tmp_path: Path) -> None:
    output = build_from_blueprint(
        _explicit_deck(), tmp_path / "explicit", policy=_explicit_policy()
    )
    assert output.success is True and output.report is not None
    assert output.pptx_path is not None and output.report_path is not None
    assert validate_pptx_package(output.pptx_path).ok
    report = output.report
    assert report.font_families == sorted(EXPLICIT_FAMILIES)
    assert report.fonts_missing_ea_cs == 0
    assert report.fonts_compliant is True
    check = report.gate_results["policy"]["checks"]["require_font_family"]
    assert check["ok"] is True
    assert check["actual_families"] == sorted(EXPLICIT_FAMILIES)
    assert check["allowed_families"] == EXPLICIT_FAMILIES

    details = _runs_detail(output.pptx_path)
    by_text = {item["text"]: item for item in details}
    assert all(
        item["faces"]["latin"]
        and item["faces"]["latin"] == item["faces"]["ea"] == item["faces"]["cs"]
        for item in details
    )
    assert by_text["Archivo "]["faces"] == {
        "latin": "Archivo",
        "ea": "Archivo",
        "cs": "Archivo",
    }
    assert by_text["Archivo "]["bold"] == "1"
    assert by_text["Archivo "]["spc"] == "50"
    assert by_text["Newsreader "]["faces"]["latin"] == "Newsreader"
    assert by_text["Newsreader "]["italic"] == "1"
    assert by_text["Newsreader "]["spc"] == "50"
    assert by_text["Mono"]["faces"]["latin"] == "IBM Plex Mono"
    assert by_text["Mono"]["color"] == "1E2BFF"
    assert by_text["Mono"]["sz"] == "2000"
    assert by_text["Mono"]["spc"] == "150"
    assert by_text["Explicit Font Deck"]["faces"]["latin"] == "IBM Plex Sans"
    assert by_text["Explicit Font Deck"]["italic"] == "1"
    assert by_text["Square"]["faces"]["latin"] == "Archivo"
    assert by_text["Slanted"]["faces"]["latin"] == "Newsreader"
    assert by_text["Slanted"]["italic"] == "1"
    assert by_text["Fallback Archivo paragraph"]["faces"]["latin"] == "Archivo"
    notes_runs = [item for item in details if item["part"].startswith("ppt/notesSlides/")]
    assert notes_runs and all(
        item["faces"]["latin"] == "Archivo" for item in notes_runs
    )
    assert any(
        item["faces"]["latin"] == "IBM Plex Mono" and item["part"].startswith("ppt/slides/")
        for item in details
    )

    presets = _shape_presets(output.pptx_path)
    assert presets["p1.background"]["prst"] == "rect"
    assert presets["rect-zero"]["prst"] == "rect"
    assert presets["rect-zero"]["adj"] is None
    assert presets["round-eight"]["prst"] == "roundRect"
    assert presets["round-eight"]["adj"] is not None


def test_default_blueprint_still_uses_microsoft_yahei(tmp_path: Path) -> None:
    page = NativePageBlueprint(
        background="#F4F6FA",
        title="默认字体",
        text_blocks=[
            NativeTextBlock(
                text="默认正文",
                rect=NativeRect(0.10, 0.32, 0.80, 0.12),
                font_size_pt=18.0,
                color="#1F2937",
            )
        ],
        notes="默认备注",
    )
    deck = NativeDeckBlueprint(title="Default", pages=[page])
    output = build_from_blueprint(deck, tmp_path / "default")
    assert output.success is True and output.report is not None
    assert output.pptx_path is not None
    assert output.report.font_family == "Microsoft YaHei"
    assert output.report.font_families == ["Microsoft YaHei"]
    details = _runs_detail(output.pptx_path)
    assert details
    for item in details:
        assert item["faces"] == {
            "latin": "Microsoft YaHei",
            "ea": "Microsoft YaHei",
            "cs": "Microsoft YaHei",
        }
    presets = _shape_presets(output.pptx_path)
    assert presets["p1.background"]["prst"] == "rect"


def test_adapter_font_policy_whitelist_and_disallowed_violation(tmp_path: Path) -> None:
    deck = _explicit_deck()
    allowed = build_from_blueprint(deck, tmp_path / "allowed", policy=_explicit_policy())
    assert allowed.success is True and allowed.pptx_path is not None

    denied = build_from_blueprint(deck, tmp_path / "denied")
    assert denied.success is False
    assert denied.pptx_path is None and denied.report is not None
    assert not (tmp_path / "denied").exists()
    assert "policy_failed" in (denied.report.error or "")
    check = denied.report.gate_results["policy"]["checks"]["require_font_family"]
    assert check["ok"] is False
    assert check["allowed_families"] == ["Microsoft YaHei"]
    assert check["actual_families"] == sorted(EXPLICIT_FAMILIES)
    assert denied.report.gate_results["semantic"]["fonts_missing_ea_cs"] == 0
    static_result = denied.report.gate_results["static"]
    assert static_result["ok"] is True
    assert static_result["policy_handled_issues"]

    design_ok = evaluate_editability(
        allowed.pptx_path,
        GatePolicy(require_notes=True, allowed_font_families=tuple(EXPLICIT_FAMILIES)),
    )
    assert design_ok.checks["require_font_family"]["ok"] is True
    assert design_ok.checks["require_font_family"]["actual_families"] == sorted(
        EXPLICIT_FAMILIES
    )
    assert design_ok.fonts == sorted(EXPLICIT_FAMILIES)
    assert design_ok.fonts_compliant is True

    design_bad = evaluate_editability(
        allowed.pptx_path, GatePolicy(require_notes=True)
    )
    assert design_bad.checks["require_font_family"]["ok"] is False
    assert design_bad.font_family_violations > 0
    assert design_bad.fonts_compliant is False

    hook_report = allowed.report.to_dict()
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
        allowed.pptx_path,
        GatePolicy(
            require_notes=True,
            allowed_font_families=tuple(EXPLICIT_FAMILIES)
            + ("/home/alice/private/secret.ttf",),
        ),
    )
    payload_text = json.dumps(redacted.to_dict(), ensure_ascii=False)
    assert "/home/alice" not in payload_text
    assert "<redacted-path>" in payload_text


def test_editability_missing_font_family_and_ea_cs_still_violation(tmp_path: Path) -> None:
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


def test_radius_zero_uses_plain_rectangle_not_empty_rounded_card(tmp_path: Path) -> None:
    prs = K.create_deck(13.333, 7.5)
    slide = K.add_blank_slide(prs)
    rect = K.add_box(slide, 1.0, 1.0, 2.0, 1.0, fill=K.rgb("#112233"), radius=0.0)
    rounded = K.add_box(
        slide, 4.0, 1.0, 2.0, 1.0, fill=K.rgb("#223344"), radius=0.2
    )
    path = tmp_path / "radius.pptx"
    prs.save(str(path))
    assert rect.auto_shape_type == MSO_SHAPE.RECTANGLE
    assert rounded.auto_shape_type == MSO_SHAPE.ROUNDED_RECTANGLE
    assert rounded.adjustments[0] == pytest.approx(0.2, abs=1e-4)
    with zipfile.ZipFile(path) as archive:
        root = ET.fromstring(archive.read("ppt/slides/slide1.xml"))
    geoms = [
        geom.get("prst")
        for geom in root.iter(f"{{{A_NS}}}prstGeom")
    ]
    assert geoms == ["rect", "roundRect"]
    rect_geom = next(root.iter(f"{{{A_NS}}}prstGeom"))
    assert rect_geom.find(f"{{{A_NS}}}avLst/{{{A_NS}}}gd") is None
    round_geom = list(root.iter(f"{{{A_NS}}}prstGeom"))[1]
    adj = round_geom.find(f"{{{A_NS}}}avLst/{{{A_NS}}}gd")
    assert adj is not None and adj.get("fmla", "").startswith("val ")

    source = (
        Path(slideforge_native._VENDOR_DIR) / "pptx_kit.py"
    ).read_text(encoding="utf-8")
    header = "\n".join(source.splitlines()[:24])
    assert SOURCE_COMMIT in header
    assert "add_box" in header and "AESTH-006" in header
    notice_text = Path(slideforge_native._NOTICE_FILE).read_text(encoding="utf-8")
    assert "add_box" in notice_text and "AESTH-006" in notice_text

    # End-to-end: radius=0 shapes are extracted as square, so no empty rounded
    # card false positive (SLOP004 requires >=2 rounded cards).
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
    shapes = [e for e in structure.pages[0].elements if e.kind == "shape" and e.fill_color]
    rounded_flags = [e.is_rounded for e in shapes]
    assert rounded_flags.count(False) >= 2  # background + radius=0 rect
    assert rounded_flags.count(True) == 1
    findings = HeuristicCritic().critique(
        ReviewRequest(profile=default_profile(), structure=structure)
    ).findings
    assert "SLOP004" not in {finding.rule_id for finding in findings}


# ---------------------------------------------------------------------------
# 3) Reading vs projection policy tiers
# ---------------------------------------------------------------------------


def test_reading_projection_policy_and_adapter_tiers(tmp_path: Path) -> None:
    deck = _simple_reading_deck()
    built = build_from_blueprint(deck, tmp_path / "reading-ok")
    assert built.success is True and built.pptx_path is not None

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

    adapter_policy = AdapterGatePolicy(
        allowed_font_families=["Archivo"],
        font_size_mode="reading",
        reading_min_font_pt=10.0,
    )
    assert AdapterGatePolicy.from_dict(adapter_policy.to_dict()) == adapter_policy
    with pytest.raises(ValueError):
        AdapterGatePolicy(font_size_mode="other")
    with pytest.raises(ValueError):
        AdapterGatePolicy.from_dict({"reading_min_font_pt": 0})
    with pytest.raises(ValueError):
        AdapterGatePolicy.from_dict({"allowed_font_families": "Archivo"})

    adapter_projection = build_from_blueprint(
        deck, tmp_path / "projection-fail", policy=AdapterGatePolicy(min_font_pt=19.5)
    )
    assert adapter_projection.success is False
    assert adapter_projection.report is not None
    proj_check = adapter_projection.report.gate_results["policy"]["checks"]["min_font_pt"]
    assert proj_check["ok"] is False
    assert proj_check["mode"] == "projection"
    assert proj_check["limit"] == 19.5

    adapter_reading = build_from_blueprint(
        deck,
        tmp_path / "reading-pass",
        policy=AdapterGatePolicy(font_size_mode="reading"),
    )
    assert adapter_reading.success is True and adapter_reading.report is not None
    read_check = adapter_reading.report.gate_results["policy"]["checks"]["min_font_pt"]
    assert read_check["ok"] is True
    assert read_check["mode"] == "reading"
    assert read_check["limit"] == 9.0

    hook = editability_from_adapter_report(
        adapter_reading.report.to_dict(), GatePolicy(font_size_mode="reading")
    )
    assert hook.checks["min_font_pt"]["ok"] is True
    hook_projection = editability_from_adapter_report(
        adapter_reading.report.to_dict(), GatePolicy(min_font_pt=19.5)
    )
    assert hook_projection.checks["min_font_pt"]["ok"] is False


def test_design_profile_reading_mode_allowed_fonts_and_diagnostics() -> None:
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
    assert "TYPO002" not in reading_ids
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

    custom = design_source_to_gate_policy(
        {"tokens": {"fonts": {"allowed": ["Archivo", "Newsreader"]}}}
    )
    assert custom.allowed_families() == ("Archivo", "Newsreader")

    deck = _simple_reading_deck()
    built = build_from_blueprint(deck, tmp_path / "style-hook")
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
        # toprail and kicker text above the real title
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
        # full-canvas grid rule near the top (not a title underline)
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
        # kicker amber short bar and header band bar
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
    # ledger/data bars: aligned track bars and stacked fills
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
            top=6.8,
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


# ---------------------------------------------------------------------------
# 6) Native dark-page render calibration (real NATIVE render features path)
# ---------------------------------------------------------------------------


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
