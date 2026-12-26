"""AESTH-006a adapter native font fidelity, rich runs, policy fields and radius fix."""

from __future__ import annotations

import json
import zipfile
from pathlib import Path
from typing import Any
from xml.etree import ElementTree as ET

import pytest
from pptx.enum.shapes import MSO_SHAPE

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
from pptforge.adapters.errors import AdapterQualityError, BlueprintValidationError
from pptforge.gates.ooxml import validate_pptx_package

A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"
P_NS = "http://schemas.openxmlformats.org/presentationml/2006/main"
EXPLICIT_FAMILIES = ["Archivo", "IBM Plex Mono", "IBM Plex Sans", "Newsreader"]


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
                color_el = None
                if rpr is not None:
                    for tag in ("latin", "ea", "cs"):
                        face_el = rpr.find(f"{{{A_NS}}}{tag}")
                        faces[tag] = face_el.get("typeface") if face_el is not None else None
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
        geom = shape.find(f"{{{P_NS}}}spPr/{{{A_NS}}}prstGeom")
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
    assert by_text["Archivo "]["italic"] is None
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
    assert by_text["Square"]["italic"] is None
    assert by_text["Slanted"]["faces"]["latin"] == "Newsreader"
    assert by_text["Slanted"]["italic"] == "1"
    assert by_text["Fallback Archivo paragraph"]["faces"]["latin"] == "Archivo"
    assert by_text["Fallback Archivo paragraph"]["italic"] is None
    assert all(item["italic"] != "0" for item in details)
    notes_runs = [item for item in details if item["part"].startswith("ppt/notesSlides/")]
    assert notes_runs and all(
        item["faces"]["latin"] == "Archivo" for item in notes_runs
    )
    assert any(
        item["faces"]["latin"] == "IBM Plex Mono"
        and item["part"].startswith("ppt/slides/")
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
        assert item["italic"] is None
    with zipfile.ZipFile(output.pptx_path) as archive:
        slide_xml = archive.read("ppt/slides/slide1.xml").decode("utf-8")
    assert 'i="0"' not in slide_xml
    presets = _shape_presets(output.pptx_path)
    assert presets["p1.background"]["prst"] == "rect"


def test_adapter_font_policy_whitelist_and_disallowed_violation(
    tmp_path: Path,
) -> None:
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
    assert check["actual_families_by_source"]["slides"] == sorted(EXPLICIT_FAMILIES)
    static_result = denied.report.gate_results["static"]
    assert static_result["ok"] is True
    assert static_result["font_family_check"] == "delegated_to_require_font_family"
    assert static_result["font_probe_normalized_runs"] > 0
    assert "policy_handled_issues" not in static_result

    options_allowed = build_from_blueprint(
        deck,
        tmp_path / "options-allowed",
        options={"policy": {"allowed_font_families": list(EXPLICIT_FAMILIES)}},
    )
    assert options_allowed.success is True


def test_radius_zero_uses_plain_rectangle_and_notice_provenance(
    tmp_path: Path,
) -> None:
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
    geoms = [geom.get("prst") for geom in root.iter(f"{{{A_NS}}}prstGeom")]
    assert geoms == ["rect", "roundRect"]
    rect_geom = next(root.iter(f"{{{A_NS}}}prstGeom"))
    assert rect_geom.find(f"{{{A_NS}}}avLst/{{{A_NS}}}gd") is None
    round_geom = list(root.iter(f"{{{A_NS}}}prstGeom"))[1]
    adj = round_geom.find(f"{{{A_NS}}}avLst/{{{A_NS}}}gd")
    assert adj is not None and adj.get("fmla", "").startswith("val ")

    source = (Path(slideforge_native._VENDOR_DIR) / "pptx_kit.py").read_text(
        encoding="utf-8"
    )
    header = "\n".join(source.splitlines()[:24])
    assert SOURCE_COMMIT in header
    assert "add_box" in header and "AESTH-006" in header
    notice_text = Path(slideforge_native._NOTICE_FILE).read_text(encoding="utf-8")
    assert "add_box" in notice_text and "AESTH-006" in notice_text


def test_adapter_reading_projection_policy_tiers(tmp_path: Path) -> None:
    deck = _simple_reading_deck()
    built = build_from_blueprint(deck, tmp_path / "reading-ok")
    assert built.success is True and built.pptx_path is not None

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

    strict_reading = build_from_blueprint(
        deck,
        tmp_path / "reading-strict",
        policy=AdapterGatePolicy(font_size_mode="reading", reading_min_font_pt=14.0),
    )
    assert strict_reading.success is False and strict_reading.report is not None
    strict_check = strict_reading.report.gate_results["policy"]["checks"]["min_font_pt"]
    assert strict_check["ok"] is False
    assert strict_check["limit"] == 14.0


def test_global_default_font_restored_on_render_exception(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    blueprint = _simple_reading_deck()
    original = K.DEFAULT_FONT
    try:
        K.set_default_font("SentinelFont")
        calls = {"count": 0}

        def boom(*_args: Any, **_kwargs: Any) -> Any:
            calls["count"] += 1
            raise RuntimeError("render boom")

        with monkeypatch.context() as patched:
            patched.setattr(K, "create_deck", boom)
            with pytest.raises(RuntimeError, match="render boom"):
                build_from_blueprint(blueprint, tmp_path / "boom-sentinel")
            assert calls["count"] == 1
            assert K.DEFAULT_FONT == "SentinelFont"

            K.DEFAULT_FONT = None  # type: ignore[assignment]
            with pytest.raises(RuntimeError, match="render boom"):
                build_from_blueprint(blueprint, tmp_path / "boom-none")
            assert K.DEFAULT_FONT == "Microsoft YaHei"
    finally:
        K.set_default_font(original)

    # Success path also restores the previous process-global font (not the
    # blueprint font that was temporarily installed for rendering).
    K.set_default_font("PriorFont")
    try:
        out = build_from_blueprint(
            _explicit_deck(),
            tmp_path / "restore-ok",
            policy=_explicit_policy(),
        )
        assert out.success is True
        assert K.DEFAULT_FONT == "PriorFont"
    finally:
        K.set_default_font(original)


def _table_font_deck(table_family: str, *, notes: str = "表格备注") -> NativeDeckBlueprint:
    page = NativePageBlueprint(
        role="content",
        background="#F4F6FA",
        title="表格字体覆盖",
        text_blocks=[
            NativeTextBlock(
                text="正文保持默认字体",
                rect=NativeRect(0.08, 0.32, 0.84, 0.12),
                font_size_pt=18.0,
                color="#1F2937",
                font_family="Microsoft YaHei",
            )
        ],
        tables=[
            NativeTable(
                rect=NativeRect(0.08, 0.52, 0.84, 0.28),
                headers=["Metric", "Value"],
                rows=[["Latency", "12ms"]],
                font_family=table_family,
                header_fill="#0A0A0B",
                stripe_fill="#EEF0F2",
                font_size_pt=14.0,
                header_size_pt=14.0,
                source_ref="table-font",
            )
        ],
        notes=notes,
    )
    return NativeDeckBlueprint(title="Table Font", pages=[page])


def test_static_font_handoff_lossless_table_and_notes_coverage(
    tmp_path: Path,
) -> None:
    table_bad_deck = _table_font_deck("Arial")
    table_bad = build_from_blueprint(
        table_bad_deck, tmp_path / "table-bad", policy=AdapterGatePolicy()
    )
    assert table_bad.success is False and table_bad.report is not None
    assert "policy_failed" in (table_bad.report.error or "")
    assert not (tmp_path / "table-bad").exists()
    check = table_bad.report.gate_results["policy"]["checks"]["require_font_family"]
    assert check["ok"] is False
    assert "Arial" in check["actual_families"]
    assert check["actual_families_by_source"]["tables"] == ["Arial"]
    assert check["actual_families_by_source"]["slides"] == ["Microsoft YaHei"]
    assert table_bad.report.gate_results["static"]["ok"] is True
    assert (
        table_bad.report.gate_results["static"]["font_probe_normalized_runs"] > 0
    )
    assert table_bad.report.gate_results["semantic"]["fonts_missing_ea_cs"] == 0

    table_ok = build_from_blueprint(
        table_bad_deck,
        tmp_path / "table-ok",
        policy=AdapterGatePolicy(
            allowed_font_families=["Microsoft YaHei", "Arial"]
        ),
    )
    assert table_ok.success is True and table_ok.report is not None
    assert "Arial" in table_ok.report.font_families
    ok_check = table_ok.report.gate_results["policy"]["checks"]["require_font_family"]
    assert ok_check["ok"] is True
    assert ok_check["actual_families_by_source"]["tables"] == ["Arial"]

    notes_deck = NativePageBlueprint(
        role="content",
        background="#F4F6FA",
        title="备注字体覆盖",
        title_color="#1F2937",
        title_font_family="Microsoft YaHei",
        text_blocks=[
            NativeTextBlock(
                text="正文保持默认字体",
                rect=NativeRect(0.08, 0.32, 0.84, 0.12),
                font_size_pt=18.0,
                color="#1F2937",
                font_family="Microsoft YaHei",
            )
        ],
        notes="只有备注使用 Arial",
    )
    notes_blueprint = NativeDeckBlueprint(
        title="Notes Font", pages=[notes_deck], font_family="Arial"
    )
    notes_bad = build_from_blueprint(
        notes_blueprint, tmp_path / "notes-bad", policy=AdapterGatePolicy()
    )
    assert notes_bad.success is False and notes_bad.report is not None
    notes_check = notes_bad.report.gate_results["policy"]["checks"]["require_font_family"]
    assert notes_check["ok"] is False
    assert notes_check["actual_families_by_source"]["notes"] == ["Arial"]
    assert notes_check["actual_families_by_source"]["slides"] == ["Microsoft YaHei"]
    notes_ok = build_from_blueprint(
        notes_blueprint,
        tmp_path / "notes-ok",
        policy=AdapterGatePolicy(
            allowed_font_families=["Microsoft YaHei", "Arial"]
        ),
    )
    assert notes_ok.success is True

    contrast_bad = NativeDeckBlueprint(
        title="Contrast",
        pages=[
            NativePageBlueprint(
                background="#F4F6FA",
                title="低对比标题",
                title_color="#F4F6FA",
                notes="备注",
            )
        ],
    )
    with pytest.raises(AdapterQualityError) as exc_info:
        build_from_blueprint(contrast_bad, tmp_path / "contrast-bad")
    assert "对比度" in str(exc_info.value)
    assert not (tmp_path / "contrast-bad").exists()


@pytest.mark.parametrize(
    "bad_family",
    [
        "\x00Archivo",
        "Archivo\x0b",
        "Archivo\x1f",
        "Archivo\x7f",
        " Archivo",
        "Archivo ",
        " Archivo ",
    ],
)
def test_blueprint_font_family_control_chars_and_whitespace_rejected(
    bad_family: str,
) -> None:
    block = NativeTextBlock(
        text="字体校验",
        rect=NativeRect(0.1, 0.2, 0.5, 0.1),
        font_family=bad_family,
    )
    problems = block.validate()
    assert any("font_family" in problem for problem in problems)
    with pytest.raises(BlueprintValidationError):
        NativeDeckBlueprint.from_dict(
            {
                "title": "BadFont",
                "pages": [
                    {
                        "text_blocks": [
                            {
                                "text": "字体校验",
                                "rect": {"x": 0.1, "y": 0.2, "w": 0.5, "h": 0.1},
                                "font_family": bad_family,
                            }
                        ],
                        "notes": "n",
                    }
                ],
            }
        )
    valid = NativeTextBlock(
        text="字体校验",
        rect=NativeRect(0.1, 0.2, 0.5, 0.1),
        font_family="IBM Plex Sans",
    )
    assert not any("font_family" in problem for problem in valid.validate())


def test_vendor_add_text_legacy_omits_italic_and_explicit_italic_writes(
    tmp_path: Path,
) -> None:
    prs = K.create_deck(13.333, 7.5)
    slide = K.add_blank_slide(prs)
    K.add_text(slide, 1.0, 1.0, 4.0, 1.0, "legacy")
    K.add_text(slide, 1.0, 2.2, 4.0, 1.0, "explicit italic", italic=True)
    K.add_text(slide, 1.0, 3.4, 4.0, 1.0, "explicit upright", italic=False)
    path = tmp_path / "italic-legacy.pptx"
    prs.save(str(path))
    with zipfile.ZipFile(path) as archive:
        root = ET.fromstring(archive.read("ppt/slides/slide1.xml"))
    italic_by_text: dict[str, str | None] = {}
    for run in root.iter(f"{{{A_NS}}}r"):
        text_el = run.find(f"{{{A_NS}}}t")
        rpr = run.find(f"{{{A_NS}}}rPr")
        italic_by_text[text_el.text if text_el is not None else ""] = (
            rpr.get("i") if rpr is not None else None
        )
    assert italic_by_text["legacy"] is None
    assert italic_by_text["explicit italic"] == "1"
    assert italic_by_text["explicit upright"] == "0"
