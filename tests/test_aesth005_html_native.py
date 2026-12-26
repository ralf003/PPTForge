"""AESTH-005 HTML deck → NativeDeckBlueprint → native PPTX bridge regression tests."""

from __future__ import annotations

import copy
import hashlib
import json
import re
import zipfile
from pathlib import Path
from typing import Any

import pytest
from PIL import Image
from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE
from pptx.oxml.ns import qn

from pptforge import cli
from pptforge.adapters import (
    NativeDeckBlueprint,
    NativePageBlueprint,
    NativeRect,
    NativeShape,
    NativeTextBlock,
)
from pptforge.adapters.contract import (
    AdapterOutput,
    AdapterReport,
)
from pptforge.adapters.contract import GatePolicy as AdapterGatePolicy
from pptforge.adapters.errors import BlueprintValidationError
from pptforge.adapters.slideforge_native import SlideForgeNativeAdapter
from pptforge.design import (
    GatePolicy,
    HtmlNativeResult,
    HtmlToNativeError,
    convert_html_to_native,
    evaluate_editability,
    html_native,
    review_deck,
    snapshot_to_blueprint,
)
from pptforge.design.html_native import (
    _RICH_TEXT_SUPPORTED,
    DEFAULT_MAX_FONT_PT,
    DEFAULT_MIN_FONT_PT,
    _contrast_ratio,
    _editability_policy_can_represent,
    _editability_policy_from_adapter,
    _fix_contrast,
    _policy_font_settings,
)
from pptforge.design.validation import redact_report_text
from pptforge.gates.checks import run_gates

EMU_PER_INCH = 914400.0


def _make_png(path: Path, size: tuple[int, int] = (320, 200)) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    image = Image.new("RGBA", size, (30, 43, 255, 200))
    for x in range(0, size[0], 20):
        for y in range(0, size[1], 20):
            image.putpixel((x, y), (255, 176, 0, 255))
    image.save(path, format="PNG")


def _base_snapshot(tmp_path: Path) -> dict[str, Any]:
    _make_png(tmp_path / "assets" / "placeholder.png")
    return {
        "schema_version": 1,
        "kind": "dom_snapshot",
        "title": "合成测试 deck",
        "author": "PPTForge AESTH-005",
        "width_px": 1920,
        "height_px": 1080,
        "pages": [
            {
                "role": "cover",
                "background": "#F7F6F1",
                "notes": "备注：证据 <&> 口径 / 缺口。",
                "shapes": [
                    {
                        "rect": {"x": 1180, "y": 140, "w": 640, "h": 820},
                        "fill": "#1E2BFF",
                        "line_color": "#0A0A0B",
                        "line_width_px": 2,
                        "radius_px": 24,
                        "shadow": True,
                    },
                    {
                        "rect": {"x": 88, "y": 98, "w": 1744, "h": 4},
                        "fill": "#0A0A0B",
                    },
                    {
                        "rect": {"x": 1600, "y": 40, "w": 80, "h": 80},
                        "fill": "#FFFFFF",
                        "radius_px": 40,
                    },
                    {
                        "rect": {"x": 88, "y": 1020, "w": 260, "h": 44},
                        "fill": "#0A0A0B",
                        "radius_px": 22,
                    },
                    {
                        "rect": {"x": 90, "y": 250, "w": 500, "h": 120},
                        "fill": None,
                        "line_color": "#0A0A0B",
                        "line_width_px": 3,
                        "dashed": True,
                    },
                    {
                        "rect": {"x": 2100, "y": 100, "w": 100, "h": 100},
                        "fill": "#0A0A0B",
                    },
                    {
                        "rect": {"x": 100, "y": 100, "w": 100, "h": 100},
                        "fill": None,
                        "line_color": None,
                    },
                ],
                "lines": [
                    {
                        "x1": 88,
                        "y1": 950,
                        "x2": 1100,
                        "y2": 950,
                        "color": "#0A0A0B",
                        "width_px": 2,
                    },
                    {
                        "x1": 10,
                        "y1": 10,
                        "x2": 10,
                        "y2": 10,
                        "color": "#000000",
                    },
                    {
                        "x1": 1200,
                        "y1": 60,
                        "x2": 1800,
                        "y2": 60,
                        "color": "#1E2BFF",
                        "width_px": 1,
                        "dashed": True,
                    },
                ],
                "text_blocks": [
                    {
                        "text": "AIOS 底座方案 / Architecture Review",
                        "rect": {"x": 88, "y": 54, "w": 600, "h": 34},
                        "font_size_px": 20,
                        "color": "#0A0A0B",
                        "font_weight": 700,
                        "font_family": "Archivo",
                        "align": "left",
                        "line_height": 1.2,
                    },
                    {
                        "text": "底座方案",
                        "rect": {"x": 88, "y": 400, "w": 900, "h": 260},
                        "font_size_px": 200,
                        "color": "#0A0A0B",
                        "bold": True,
                    },
                    {
                        "text": "解耦 Gateway·可组装底座·插件兼容层",
                        "rect": {"x": 88, "y": 700, "w": 1000, "h": 70},
                        "font_size_px": 46,
                        "color": "#0A0A0B",
                        "bold": True,
                    },
                    {
                        "text": "白色文字在蓝块上",
                        "rect": {"x": 1240, "y": 220, "w": 500, "h": 40},
                        "font_size_px": 24,
                        "color": "#2430F0",
                        "bold": True,
                    },
                    {
                        "text": "特殊字符 <&>\"' 与中文、换行\n第二行",
                        "rect": {"x": 88, "y": 960, "w": 900, "h": 80},
                        "font_size_px": 20,
                        "color": "#0A0A0B",
                    },
                    {
                        "text": "   ",
                        "rect": {"x": 700, "y": 300, "w": 100, "h": 30},
                        "font_size_px": 18,
                        "color": "#0A0A0B",
                    },
                    {
                        "text": (
                            "这是一段需要自动换行的长正文文本，用于验证不会丢失正文内容。"
                            "拆分之后正文仍然完整保留并自动换行。"
                        ),
                        "rect": {"x": 1240, "y": 620, "w": 460, "h": 40},
                        "font_size_px": 18,
                        "color": "#FFFFFF",
                        "align": "left",
                        "line_height": 1.3,
                    },
                    {
                        "text": "右对齐居中",
                        "rect": {"x": 1300, "y": 40, "w": 260, "h": 46},
                        "font_size_px": 28,
                        "color": "#0A0A0B",
                        "font_weight": 400,
                        "bold": False,
                        "align": "right",
                        "valign": "middle",
                        "line_height": 1.6,
                    },
                ],
                "images": [
                    {
                        "path": "assets/placeholder.png",
                        "rect": {"x": 1420, "y": 820, "w": 220, "h": 130},
                        "fit": "contain",
                        "alt": "局部插图 /private/secret.png",
                        "raster_scale": 2.0,
                    }
                ],
            },
            {
                "role": "content",
                "background": "#FFFFFF",
                "shapes": [
                    {
                        "rect": {"x": 88, "y": 98, "w": 1744, "h": 3},
                        "fill": "#0A0A0B",
                    },
                    {
                        "rect": {"x": 88, "y": 240, "w": 1744, "h": 440},
                        "fill": "#F4F6FA",
                        "line_color": "#D6D4CB",
                        "line_width_px": 1,
                        "radius_px": 16,
                    },
                ],
                "lines": [],
                "text_blocks": [
                    {
                        "text": "为什么非拆不可：差两个数量级",
                        "rect": {"x": 88, "y": 70, "w": 1400, "h": 80},
                        "font_size_px": 70,
                        "color": "#0A0A0B",
                        "bold": True,
                    },
                    {
                        "text": (
                            "拆分之后：内核只负责 turn 生命周期，Gateway 只负责渠道与鉴权；"
                            "可复用部分标准化。"
                        ),
                        "rect": {"x": 120, "y": 300, "w": 700, "h": 40},
                        "font_size_px": 24,
                        "color": "#333333",
                    },
                    {
                        "text": "可复用部分标准化，不可复用部分挪出去。",
                        "rect": {"x": 880, "y": 300, "w": 500, "h": 100},
                        "font_size_px": 24,
                        "color": "#333333",
                    },
                    {
                        "text": "424 MB → 3.5 MB",
                        "rect": {"x": 1400, "y": 300, "w": 400, "h": 80},
                        "font_size_px": 48,
                        "color": "#1E2BFF",
                        "bold": True,
                    },
                    {
                        "text": "来源：合成测试样例；口径见备注。",
                        "rect": {"x": 120, "y": 600, "w": 600, "h": 30},
                        "font_size_px": 18,
                        "color": "#6B6B64",
                    },
                ],
                "images": [],
            },
        ],
    }


def _write_json(path: Path, payload: Any) -> Path:
    path.write_text(json.dumps(payload, ensure_ascii=False, indent=2), encoding="utf-8")
    return path


def _all_shape_text(prs: Presentation) -> str:
    texts: list[str] = []

    def walk(shapes: Any) -> None:
        for shape in shapes:
            if shape.shape_type == MSO_SHAPE_TYPE.GROUP:
                walk(shape.shapes)
            elif shape.has_text_frame and shape.text_frame.text:
                texts.append(shape.text_frame.text)

    for slide in prs.slides:
        walk(slide.shapes)
    return "\n".join(texts)


def _notes_texts(prs: Presentation) -> list[str]:
    out: list[str] = []
    for slide in prs.slides:
        text = ""
        if slide.has_notes_slide:
            text = slide.notes_slide.notes_text_frame.text
        out.append(text)
    return out


def _strip_ws(text: str) -> str:
    return re.sub(r"\s+", "", text)


def _assert_slide_xml_clean(pptx_path: Path) -> None:
    with zipfile.ZipFile(pptx_path) as archive:
        slides = sorted(
            name
            for name in archive.namelist()
            if re.fullmatch(r"ppt/slides/slide\d+\.xml", name)
        )
        assert slides
        for name in slides:
            xml = archive.read(name).decode("utf-8")
            assert "<p:style" not in xml
            assert "<a:outerShdw" not in xml


def _check_fonts_all_yahei(prs: Presentation) -> int:
    runs = 0
    for slide in prs.slides:
        for shape in slide.shapes:
            if not shape.has_text_frame:
                continue
            for paragraph in shape.text_frame.paragraphs:
                for run in paragraph.runs:
                    if not run.text:
                        continue
                    runs += 1
                    assert run.font.name == "Microsoft YaHei"
                    rpr = run._r.find(qn("a:rPr"))
                    assert rpr is not None
                    ea = rpr.find(qn("a:ea"))
                    cs = rpr.find(qn("a:cs"))
                    latin = rpr.find(qn("a:latin"))
                    assert ea is not None and ea.get("typeface") == "Microsoft YaHei"
                    assert cs is not None and cs.get("typeface") == "Microsoft YaHei"
                    assert latin is not None and latin.get("typeface") == "Microsoft YaHei"
                    assert run.font.size is not None
                    assert run.font.size.pt >= 13.0
    return runs


def _run_cli(capsys: pytest.CaptureFixture[str], argv: list[str]) -> tuple[int, str, str]:
    rc = cli.main(argv)
    captured = capsys.readouterr()
    return rc, captured.out, captured.err


def test_design_exports_and_error_type() -> None:
    assert issubclass(HtmlToNativeError, ValueError)
    assert DEFAULT_MIN_FONT_PT == 13.0
    assert DEFAULT_MAX_FONT_PT == 200.0
    err = HtmlToNativeError("坏输入", code="bad", issues=["a", "b"])
    assert err.code == "bad"
    assert err.issues == ["a", "b"]
    assert "bad: 坏输入" in str(err)


def test_snapshot_to_blueprint_standard_mapping_and_policy(tmp_path: Path) -> None:
    snapshot = _base_snapshot(tmp_path)
    blueprint = snapshot_to_blueprint(snapshot)
    assert isinstance(blueprint, NativeDeckBlueprint)
    assert blueprint.width_in == pytest.approx(13.333, abs=1e-6)
    assert blueprint.height_in == pytest.approx(7.5, abs=1e-6)
    assert blueprint.units == "inches"
    assert blueprint.title == "合成测试 deck"
    assert blueprint.author == "PPTForge AESTH-005"
    assert len(blueprint.pages) == 2
    page = blueprint.pages[0]
    assert page.role == "cover"
    assert page.background == "#F7F6F1"
    assert len(page.shapes) == 5
    panel, rule, circle, pill, outline = page.shapes
    assert panel.kind == "rounded_rect"
    assert panel.shadow is False
    assert panel.fill == "#1E2BFF"
    assert panel.line_color == "#0A0A0B"
    assert panel.line_width_pt == 1.0
    assert 0.02 < panel.radius < 0.04
    assert panel.rect.x == pytest.approx(1180 / 1920 * 13.333, abs=0.01)
    assert panel.rect.y == pytest.approx(140 / 1920 * 13.333, abs=0.01)
    assert panel.rect.w == pytest.approx(640 / 1920 * 13.333, abs=0.01)
    assert panel.rect.h == pytest.approx(820 / 1920 * 13.333, abs=0.01)
    assert rule.kind == "rect" and rule.radius == 0.0
    assert circle.kind == "circle"
    assert pill.kind == "pill" and pill.radius == 0.5
    assert outline.fill is None and outline.line_color == "#0A0A0B"
    assert outline.dashed is True
    assert len(page.lines) == 2
    assert page.lines[0].width_pt == 1.0
    assert page.lines[0].dashed is False
    assert page.lines[1].dashed is True
    assert page.notes == "备注：证据 <&> 口径 / 缺口。"
    assert len(page.images) == 1
    image = page.images[0]
    assert image.path == "assets/placeholder.png"
    assert image.fit == "contain"
    assert image.rect.x == pytest.approx(1420 / 1920 * 13.333, abs=0.01)
    blocks = {block.source_ref: block for block in page.text_blocks}
    assert len(blocks) == 7
    eyebrow = blocks["p01.text[0]"]
    assert eyebrow.font_size_pt == 13.0
    assert eyebrow.bold is True
    title = blocks["p01.text[1]"]
    assert title.font_size_pt == 100.0
    assert title.text == "底座方案"
    subtitle = blocks["p01.text[2]"]
    assert subtitle.font_size_pt == pytest.approx(23.0, abs=0.01)
    special = blocks["p01.text[4]"]
    assert special.text == "特殊字符 <&>\"' 与中文、换行\n第二行"
    assert special.font_size_pt == 13.0
    contrast_block = blocks["p01.text[3]"]
    assert contrast_block.color != "#2430F0"
    aligned = blocks["p01.text[7]"]
    assert aligned.align == "right"
    assert aligned.valign == "middle"
    assert aligned.line_spacing == pytest.approx(1.25, abs=0.001)
    assert aligned.bold is False
    long_block = blocks["p01.text[6]"]
    assert _strip_ws(long_block.text) == _strip_ws(snapshot["pages"][0]["text_blocks"][6]["text"])
    assert "\n" in long_block.text
    assert long_block.font_size_pt == 13.0
    assert page.text_blocks[0].rect.x >= 0.0
    assert page.text_blocks[0].rect.x + page.text_blocks[0].rect.w <= blueprint.width_in + 1e-6
    assert page.text_blocks[0].rect.y + page.text_blocks[0].rect.h <= blueprint.height_in + 1e-6
    page2 = blueprint.pages[1]
    assert page2.notes
    assert "页码：2" in page2.notes
    assert "内容口径见页面" in page2.notes
    assert blueprint.validate() == []
    wide = snapshot_to_blueprint(snapshot, canvas="wide")
    assert wide.width_in == 20.0 and wide.height_in == 11.25
    assert wide.pages[0].text_blocks[1].font_size_pt == pytest.approx(150.0, abs=0.01)


def test_snapshot_aliases_and_canvas_validation(tmp_path: Path) -> None:
    snapshot = _base_snapshot(tmp_path)
    alias = copy.deepcopy(snapshot)
    alias["width"] = alias.pop("width_px")
    alias["height"] = alias.pop("height_px")
    alias["slides"] = alias.pop("pages")
    alias["slides"][0]["blocks"] = alias["slides"][0].pop("text_blocks")
    blueprint = snapshot_to_blueprint(alias)
    assert blueprint.width_in == pytest.approx(13.333)
    with pytest.raises(HtmlToNativeError) as exc_info:
        snapshot_to_blueprint(snapshot, canvas=(16, 10))
    assert exc_info.value.code == "canvas_aspect_mismatch"
    for bad_canvas in ("huge", "16x", (0, 9), {"width_in": 16}, True):
        with pytest.raises(HtmlToNativeError) as exc_info:
            snapshot_to_blueprint(snapshot, canvas=bad_canvas)
        assert exc_info.value.code == "invalid_canvas"
    with pytest.raises(HtmlToNativeError) as exc_info:
        snapshot_to_blueprint(snapshot, min_font_pt=12.0)
    assert exc_info.value.code == "invalid_font_policy"
    with pytest.raises(HtmlToNativeError) as exc_info:
        snapshot_to_blueprint(snapshot, max_font_pt=300.0)
    assert exc_info.value.code == "invalid_font_policy"
    with pytest.raises(HtmlToNativeError) as exc_info:
        snapshot_to_blueprint(snapshot, min_font_pt=50.0, max_font_pt=20.0)
    assert exc_info.value.code == "invalid_font_policy"


def test_snapshot_to_blueprint_overflow_reflow_no_text_dropped(tmp_path: Path) -> None:
    text = "这是一段很长很长的正文，用来验证溢出处理不会丢失任何字符；" * 3
    snapshot = {
        "schema_version": 1,
        "title": "溢出测试",
        "width_px": 1920,
        "height_px": 1080,
        "pages": [
            {
                "role": "content",
                "background": "#FFFFFF",
                "text_blocks": [
                    {
                        "text": text,
                        "rect": {"x": 1850, "y": 100, "w": 40, "h": 20},
                        "font_size_px": 18,
                        "color": "#111111",
                    }
                ],
            }
        ],
    }
    blueprint = snapshot_to_blueprint(snapshot)
    block = blueprint.pages[0].text_blocks[0]
    assert _strip_ws(block.text) == _strip_ws(text)
    assert block.font_size_pt >= 13.0
    assert block.rect.x >= 0.0
    assert block.rect.x + block.rect.w <= blueprint.width_in + 1e-6
    assert block.rect.y + block.rect.h <= blueprint.height_in + 1e-6
    assert blueprint.validate() == []


def test_convert_snapshot_full_package_native_pptx_metrics_and_gates(
    tmp_path: Path,
) -> None:
    snapshot = _base_snapshot(tmp_path)
    snapshot_path = _write_json(tmp_path / "deck.snapshot.json", snapshot)
    out_dir = tmp_path / "delivery" / "native"
    result = convert_html_to_native(snapshot_path, out_dir)
    assert isinstance(result, HtmlNativeResult)
    assert result.out_dir == out_dir
    assert result.pptx_path == out_dir / "deck.pptx"
    assert result.blueprint_path == out_dir / "blueprint.json"
    assert result.conversion_report_path == out_dir / "conversion_report.json"
    assert result.editable_map_path == out_dir / "editable_map.json"
    assert result.adapter_report_path == out_dir / "report.json"
    assert sorted(path.name for path in out_dir.iterdir()) == [
        "assets",
        "blueprint.json",
        "conversion_report.json",
        "deck.pptx",
        "editable_map.json",
        "report.json",
    ]
    report = result.report
    assert report["schema_version"] == 1
    assert report["bridge"] == "html_native"
    assert report["source"]["kind"] == "snapshot"
    assert report["canvas"]["mode"] == "standard"
    assert report["canvas"]["width_in"] == pytest.approx(13.333)
    assert report["canvas"]["height_in"] == pytest.approx(7.5)
    assert report["canvas"]["px_per_inch"] == pytest.approx(1920 / 13.333, rel=1e-4)
    assert report["native_ratio"] == pytest.approx(report["metrics"]["native_object_ratio"])
    assert 0.85 <= report["native_ratio"] < 1.0
    assert report["text_editable"] is True
    assert report["editable_text_ratio"] == 1.0
    assert report["editable_text_chars"] > 0
    assert report["totals"]["pages"] == 2
    assert report["totals"]["text_blocks"] == 12
    assert report["totals"]["images"] == 1
    assert report["totals"]["notes_page_count"] == 2
    assert report["totals"]["theme_style_refs"] == 0
    assert report["totals"]["external_relationships"] == 0
    assert report["totals"]["min_font_pt"] >= 13.0
    assert report["metrics"]["picture_count"] == 1
    assert report["metrics"]["fonts_missing_ea_cs"] == 0
    assert report["image_layers"]
    layer = report["image_layers"][0]
    assert layer["page"] == 1
    assert layer["native_editable"] is False
    assert layer["fit"] == "contain"
    assert layer["path"].startswith("assets/") and layer["path"].endswith(".png")
    assert layer["raster_scale"] == 2.0
    staged_asset = out_dir / layer["path"]
    assert staged_asset.is_file()
    assert staged_asset.read_bytes() == (tmp_path / "assets" / "placeholder.png").read_bytes()
    assert len(list((out_dir / "assets").iterdir())) == 1
    skipped_reasons = {(item["kind"], item["reason"]) for item in report["skipped"]}
    assert ("shape", "位于页面外或尺寸退化") in skipped_reasons
    assert ("shape", "无可见填充或边线") in skipped_reasons
    assert ("line", "线段长度为 0 或位于页面外") in skipped_reasons
    assert ("text", "空白文本块") in skipped_reasons
    joined_warnings = "\n".join(report["warnings"])
    assert "低于 13pt" in joined_warnings
    assert "阴影" in joined_warnings
    assert "字体族" in joined_warnings
    assert "缺失备注" in joined_warnings
    assert "溢出" in joined_warnings or "换行" in joined_warnings
    assert report["font_policy"]["clamped_min_blocks"] >= 3
    assert report["font_policy"]["shadow_cleared"] == 1
    assert report["font_policy"]["normalized_font_blocks"] >= 1
    assert report["font_policy"]["notes_synthesized_pages"] == 1
    assert report["gates"]["adapter_policy_ok"] is True
    assert report["gates"]["static_ok"] is True
    assert report["gates"]["ooxml_ok"] is True
    assert report["gates"]["semantic_ok"] is True
    assert report["gates"]["editability_ok"] is True
    deck_sha = hashlib.sha256(result.pptx_path.read_bytes()).hexdigest()
    assert report["output_sha256"] == deck_sha
    assert report["totals"]["output_sha256"] == deck_sha
    stored_report = json.loads(result.conversion_report_path.read_text(encoding="utf-8"))
    assert stored_report == report
    stored_blueprint = NativeDeckBlueprint.load(result.blueprint_path)
    assert stored_blueprint.to_dict() == result.blueprint.to_dict()
    prs = Presentation(str(result.pptx_path))
    assert len(prs.slides) == 2
    assert prs.slide_width == pytest.approx(13.333 * EMU_PER_INCH, abs=2000)
    assert prs.slide_height == pytest.approx(7.5 * EMU_PER_INCH, abs=2000)
    gate_report = run_gates(prs)
    assert gate_report.ok, gate_report.issues
    all_text = _all_shape_text(prs)
    assert "底座方案" in all_text
    assert "特殊字符 <&>\"' 与中文、换行" in all_text
    assert "第二行" in all_text
    assert "424 MB → 3.5 MB" in all_text
    assert "为什么非拆不可：差两个数量级" in all_text
    normalized = _strip_ws(all_text)
    for block in snapshot["pages"][0]["text_blocks"] + snapshot["pages"][1]["text_blocks"]:
        if block["text"].strip():
            assert _strip_ws(block["text"]) in normalized
    runs = _check_fonts_all_yahei(prs)
    assert runs > 10
    for slide in prs.slides:
        for shape in slide.shapes:
            if shape.has_text_frame:
                for paragraph in shape.text_frame.paragraphs:
                    for run in paragraph.runs:
                        if run.font.size is not None:
                            assert 13.0 <= run.font.size.pt <= 200.0
    picture_count = sum(
        1
        for slide in prs.slides
        for shape in slide.shapes
        if shape.shape_type == MSO_SHAPE_TYPE.PICTURE
    )
    assert picture_count == 1
    _assert_slide_xml_clean(result.pptx_path)


def test_editable_map_adapter_report_and_no_style_no_shadow(tmp_path: Path) -> None:
    snapshot_path = _write_json(tmp_path / "snap.json", _base_snapshot(tmp_path))
    result = convert_html_to_native(snapshot_path, tmp_path / "out")
    out_dir = result.out_dir
    assert out_dir is not None
    editable_map = json.loads((out_dir / "editable_map.json").read_text(encoding="utf-8"))
    assert editable_map["schema_version"] == 1
    assert editable_map["adapter"] == "slideforge_native"
    assert len(editable_map["slides"]) == 2
    elements = [item for slide in editable_map["slides"] for item in slide["elements"]]
    refs = {
        item["source_ref"]
        for item in elements
        if not item["source_ref"].endswith(".background")
    }
    blueprint_refs = {
        element.source_ref
        for page in result.blueprint.pages
        for element in [
            *page.shapes,
            *page.lines,
            *page.text_blocks,
            *page.images,
        ]
    }
    assert refs == blueprint_refs
    text_element = next(item for item in elements if item["source_ref"] == "p01.text[1]")
    assert text_element["native_editable"] is True
    assert text_element["kind"] == "text"
    image_element = next(item for item in elements if item["source_ref"] == "p01.image[0]")
    assert image_element["native_editable"] is False
    assert image_element["kind"] == "image"
    adapter_report = json.loads((out_dir / "report.json").read_text(encoding="utf-8"))
    assert adapter_report["output_path"] == "deck.pptx"
    assert adapter_report["editable_map_path"] == "editable_map.json"
    assert adapter_report["report_path"] == "report.json"
    assert adapter_report["output_sha256"] == result.report["output_sha256"]
    assert adapter_report["theme_style_refs"] == 0
    assert adapter_report["fonts_missing_ea_cs"] == 0
    report_text = (out_dir / "report.json").read_text(encoding="utf-8")
    assert str(tmp_path) not in report_text
    assert str(tmp_path) not in (out_dir / "conversion_report.json").read_text(
        encoding="utf-8"
    )
    _assert_slide_xml_clean(result.pptx_path)


def test_editability_and_review_compatibility(tmp_path: Path) -> None:
    snapshot_path = _write_json(tmp_path / "snap.json", _base_snapshot(tmp_path))
    result = convert_html_to_native(snapshot_path, tmp_path / "out")
    report = evaluate_editability(result.pptx_path)
    assert report.ok, report.issues
    assert report.native_object_ratio >= 0.85
    assert report.editable_text_ratio == 1.0
    assert report.editable_text_chars > 0
    assert report.min_font_pt is not None and report.min_font_pt >= 13.0
    assert report.notes_page_count == 2
    assert report.missing_notes_pages == []
    assert report.fonts_missing_ea_cs == 0
    assert report.external_relationships == 0
    assert report.theme_style_refs == 0
    native_gate = evaluate_editability(result.pptx_path, GatePolicy.native())
    assert native_gate.ok, native_gate.issues
    review = review_deck(
        result.pptx_path, require_notes=True, roles=["cover", "content"]
    )
    assert review.slide_count == 2
    assert len(review.page_reviews) == 2
    assert review.verdict in {"pass", "fail", "needs_human"}
    assert review.input_sha256
    assert [page.role for page in review.page_reviews] == ["cover", "content"]


def test_notes_mapping_explicit_and_synthesized(tmp_path: Path) -> None:
    snapshot = _base_snapshot(tmp_path)
    snapshot_path = _write_json(tmp_path / "snap.json", snapshot)
    result = convert_html_to_native(snapshot_path, tmp_path / "out")
    prs = Presentation(str(result.pptx_path))
    notes = _notes_texts(prs)
    assert len(notes) == 2
    assert notes[0] == "备注：证据 <&> 口径 / 缺口。"
    assert "页码：2" in notes[1]
    assert "页面角色：content" in notes[1]
    assert "混合" not in notes[1]
    page_notes = [page.notes for page in result.blueprint.pages]
    assert page_notes[0] == notes[0]
    assert page_notes[1] == notes[1]
    assert result.report["totals"]["notes_page_count"] == 2
    assert result.report["totals"]["notes_chars"] > len(notes[0])
    assert result.report["font_policy"]["notes_synthesized_pages"] == 1


def test_report_redaction_no_absolute_paths(tmp_path: Path) -> None:
    snapshot_path = _write_json(tmp_path / "snap.json", _base_snapshot(tmp_path))
    result = convert_html_to_native(snapshot_path, tmp_path / "out")
    report = result.report
    layer = report["image_layers"][0]
    assert "/private" not in layer["alt"]
    assert "<redacted-path>" in layer["alt"]
    dumped = json.dumps(report, ensure_ascii=False)
    assert str(tmp_path) not in dumped
    assert "/private" not in dumped
    assert "secret.png" not in dumped or "<redacted-path>" in dumped
    sanitized = redact_report_text("x /private/secret.png sk-abcdefghijklmnop")
    assert "/private" not in sanitized
    assert "sk-abcdefghijklmnop" not in sanitized


def test_determinism_repeated_conversion(tmp_path: Path) -> None:
    snapshot = _base_snapshot(tmp_path)
    snapshot_path = _write_json(tmp_path / "snap.json", snapshot)
    first = convert_html_to_native(snapshot_path, tmp_path / "out1")
    second = convert_html_to_native(snapshot_path, tmp_path / "out2")
    assert first.pptx_path.read_bytes() == second.pptx_path.read_bytes()
    for name in ("editable_map.json", "blueprint.json", "conversion_report.json"):
        assert (first.out_dir / name).read_bytes() == (second.out_dir / name).read_bytes()
    assert first.report == second.report
    assert snapshot_to_blueprint(snapshot).to_json() == snapshot_to_blueprint(snapshot).to_json()
    # Blueprint/snapshot direct object output is byte-identical too.
    third = convert_html_to_native(snapshot, tmp_path / "out3", base_dir=tmp_path)
    assert third.pptx_path.read_bytes() == first.pptx_path.read_bytes()
    assert third.report == first.report


def test_blueprint_passthrough_preserved_and_canvas_rescale(tmp_path: Path) -> None:
    blueprint = NativeDeckBlueprint(
        title="蓝图输入",
        author="PPTForge",
        width_in=20.0,
        height_in=11.25,
        units="inches",
        pages=[
            NativePageBlueprint(
                role="cover",
                background="#101820",
                notes="蓝图备注：保留原样。",
                shapes=[NativeShape(rect=NativeRect(1.0, 1.0, 8.0, 4.0), fill="#1E2BFF")],
                text_blocks=[
                    NativeTextBlock(
                        text="蓝图原生文本",
                        rect=NativeRect(1.5, 1.5, 6.0, 1.0),
                        font_size_pt=30.0,
                        color="#FFFFFF",
                    ),
                    NativeTextBlock(
                        text="小字号 13pt",
                        rect=NativeRect(1.5, 6.0, 6.0, 0.5),
                        font_size_pt=13.0,
                        color="#FFFFFF",
                    ),
                ],
            ),
            NativePageBlueprint(
                role="content",
                background="#FFFFFF",
                notes="",
                text_blocks=[
                    NativeTextBlock(
                        text="第二页",
                        rect=NativeRect(1.0, 1.0, 6.0, 0.8),
                        font_size_pt=24.0,
                        color="#111111",
                    )
                ],
            ),
        ],
    )
    bp_path = tmp_path / "deck.blueprint.json"
    bp_path.write_text(blueprint.to_json(), encoding="utf-8")
    preserved = convert_html_to_native(bp_path, tmp_path / "preserved")
    assert preserved.report["source"]["kind"] == "blueprint"
    assert preserved.report["canvas"]["mode"] == "preserved"
    assert preserved.report["canvas"]["width_in"] == 20.0
    assert preserved.report["canvas"]["height_in"] == 11.25
    prs = Presentation(str(preserved.pptx_path))
    assert prs.slide_width == pytest.approx(20.0 * EMU_PER_INCH, abs=2000)
    assert prs.slide_height == pytest.approx(11.25 * EMU_PER_INCH, abs=2000)
    assert "蓝图备注：保留原样。" in _notes_texts(prs)[0]
    assert "页码：2" in _notes_texts(prs)[1]
    assert preserved.report["native_ratio"] == 1.0
    assert preserved.report["text_editable"] is True
    rescaled = convert_html_to_native(bp_path, tmp_path / "rescaled", canvas="standard")
    assert rescaled.report["canvas"]["mode"] == "standard"
    assert rescaled.report["canvas"]["width_in"] == pytest.approx(13.333)
    assert rescaled.report["canvas"]["source_width_in"] == 20.0
    assert rescaled.blueprint.width_in == pytest.approx(13.333)
    page = rescaled.blueprint.pages[0]
    assert page.shapes[0].rect.x == pytest.approx(1.0 * 13.333 / 20.0, abs=0.01)
    assert page.shapes[0].rect.w == pytest.approx(8.0 * 13.333 / 20.0, abs=0.01)
    assert page.text_blocks[0].font_size_pt == pytest.approx(30.0 * 13.333 / 20.0, abs=0.05)
    assert page.text_blocks[1].font_size_pt == 13.0
    assert any("缩放" in warning for warning in rescaled.report["warnings"])
    override = convert_html_to_native(
        blueprint, tmp_path / "override", title="覆盖标题", author="覆盖作者"
    )
    assert override.blueprint.title == "覆盖标题"
    assert override.blueprint.author == "覆盖作者"


def test_atomic_output_refuses_overwrite_and_cleans_failures(tmp_path: Path) -> None:
    snapshot = _base_snapshot(tmp_path)
    snapshot_path = _write_json(tmp_path / "snap.json", snapshot)
    existing_dir = tmp_path / "existing"
    existing_dir.mkdir()
    sentinel = existing_dir / "keep.txt"
    sentinel.write_text("keep", encoding="utf-8")
    with pytest.raises(HtmlToNativeError) as exc_info:
        convert_html_to_native(snapshot_path, existing_dir)
    assert exc_info.value.code == "output_exists"
    assert sentinel.read_text(encoding="utf-8") == "keep"
    existing_file = tmp_path / "existing.pptx"
    existing_file.write_bytes(b"old")
    with pytest.raises(HtmlToNativeError) as exc_info:
        convert_html_to_native(snapshot_path, existing_file)
    assert exc_info.value.code == "output_exists"
    assert existing_file.read_bytes() == b"old"
    existing_dir_file = tmp_path / "as-file"
    existing_dir_file.write_text("x", encoding="utf-8")
    with pytest.raises(HtmlToNativeError) as exc_info:
        convert_html_to_native(snapshot_path, existing_dir_file / "sub")
    assert exc_info.value.code == "output_error"
    link = tmp_path / "link-out"
    link.symlink_to(existing_dir, target_is_directory=True)
    with pytest.raises(HtmlToNativeError) as exc_info:
        convert_html_to_native(snapshot_path, link)
    assert exc_info.value.code == "output_exists"
    assert not (tmp_path / "staging-left").exists()
    # Failure after creating missing parent directories cleans them up.
    broken = _base_snapshot(tmp_path)
    broken["pages"][0]["images"][0]["path"] = "assets/missing.png"
    broken_path = _write_json(tmp_path / "broken.json", broken)
    nested_target = tmp_path / "new-parent" / "deeper" / "out"
    with pytest.raises(HtmlToNativeError) as exc_info:
        convert_html_to_native(broken_path, nested_target)
    assert exc_info.value.code == "invalid_image"
    assert not (tmp_path / "new-parent").exists()
    # No staging residue anywhere in tmp_path.
    names = {p.name for p in tmp_path.iterdir()}
    assert not any(name.startswith(".pptforge-html-") for name in names)
    assert not any(name.startswith(".pptforge-extract-") for name in names)


def test_pptx_file_target_atomic_single_file(tmp_path: Path) -> None:
    snapshot_path = _write_json(tmp_path / "snap.json", _base_snapshot(tmp_path))
    target = tmp_path / "single" / "deck.pptx"
    result = convert_html_to_native(snapshot_path, target)
    assert result.pptx_path == target
    assert result.out_dir is None
    assert result.editable_map_path is None
    assert result.conversion_report_path is None
    assert target.is_file()
    assert sorted(path.name for path in target.parent.iterdir()) == ["deck.pptx"]
    assert hashlib.sha256(target.read_bytes()).hexdigest() == result.report["output_sha256"]
    assert result.report["text_editable"] is True
    assert result.adapter_report is not None
    assert result.adapter_report["output_path"] == "deck.pptx"
    assert str(tmp_path) not in json.dumps(result.adapter_report)
    with pytest.raises(HtmlToNativeError) as exc_info:
        convert_html_to_native(snapshot_path, target)
    assert exc_info.value.code == "output_exists"
    # Invalid target name and existing parent file.
    with pytest.raises(HtmlToNativeError) as exc_info:
        convert_html_to_native(snapshot_path, tmp_path / ".pptx")
    assert exc_info.value.code == "invalid_output" or exc_info.value.code == "output_exists"
    blocker = tmp_path / "blocker"
    blocker.write_text("not a dir", encoding="utf-8")
    with pytest.raises(HtmlToNativeError) as exc_info:
        convert_html_to_native(snapshot_path, blocker / "x.pptx")
    assert exc_info.value.code == "output_error"


def test_invalid_snapshot_and_input_errors(tmp_path: Path) -> None:
    snapshot = _base_snapshot(tmp_path)

    def expect_error(mutator: Any, code: str) -> HtmlToNativeError:
        bad = copy.deepcopy(snapshot)
        mutator(bad)
        with pytest.raises(HtmlToNativeError) as exc_info:
            convert_html_to_native(bad, tmp_path / "bad-out", base_dir=tmp_path)
        assert exc_info.value.code == code
        return exc_info.value

    expect_error(lambda s: s.update(schema_version=2), "invalid_snapshot")
    expect_error(lambda s: s.update(kind="other"), "invalid_snapshot")
    expect_error(lambda s: s.pop("width_px"), "invalid_snapshot")
    expect_error(lambda s: s.update(width_px=0), "invalid_snapshot")
    expect_error(lambda s: s.pop("pages"), "invalid_snapshot")
    expect_error(lambda s: s.update(pages=[]), "invalid_snapshot")
    expect_error(lambda s: s.update(unknown_field=1), "invalid_snapshot")
    expect_error(lambda s: s["pages"][0].update(role="weird"), "invalid_snapshot")
    expect_error(lambda s: s["pages"][0].update(background="blue"), "invalid_snapshot")
    expect_error(
        lambda s: s["pages"][0]["shapes"][0].update(
            rect={"x": "bad", "y": 0, "w": 10, "h": 10}
        ),
        "invalid_snapshot",
    )
    expect_error(
        lambda s: s["pages"][0]["shapes"][0].update(rect={"x": 0, "y": 0, "w": 0, "h": 10}),
        "invalid_snapshot",
    )
    expect_error(
        lambda s: s["pages"][0]["shapes"][0].update(kind="triangle"),
        "invalid_snapshot",
    )
    expect_error(
        lambda s: s["pages"][0]["text_blocks"][0].pop("text"),
        "invalid_snapshot",
    )
    expect_error(
        lambda s: s["pages"][0]["text_blocks"][0].update(font_size_px=-1),
        "invalid_snapshot",
    )
    expect_error(
        lambda s: s["pages"][0]["text_blocks"][0].update(align="diagonal"),
        "invalid_snapshot",
    )
    expect_error(
        lambda s: s["pages"][0]["text_blocks"][0].update(color="#12"),
        "invalid_snapshot",
    )
    expect_error(
        lambda s: s["pages"][0]["images"][0].update(path="/etc/passwd"),
        "invalid_snapshot",
    )
    expect_error(
        lambda s: s["pages"][0]["images"][0].update(path="../outside.png"),
        "invalid_snapshot",
    )
    expect_error(
        lambda s: s["pages"][0]["images"][0].update(
            path="assets/placeholder.png",
            rect={"x": 0, "y": 0, "w": 1920, "h": 1080},
        ),
        "full_page_raster_forbidden",
    )
    expect_error(lambda s: s.update(pages=[{"background": "#FFFFFF"}]), "invalid_snapshot")
    dup = copy.deepcopy(snapshot)
    dup["pages"][0]["text_blocks"][0]["source_ref"] = "dup"
    dup["pages"][0]["text_blocks"][1]["source_ref"] = "dup"
    with pytest.raises(HtmlToNativeError) as exc_info:
        convert_html_to_native(dup, tmp_path / "dup-out", base_dir=tmp_path)
    assert exc_info.value.code == "invalid_blueprint"
    joined_issues = " ".join(exc_info.value.issues)
    assert "source_ref" in joined_issues or "重复" in joined_issues
    with pytest.raises(HtmlToNativeError) as exc_info:
        convert_html_to_native(tmp_path / "missing.json", tmp_path / "o1")
    assert exc_info.value.code == "input_not_found"
    assert str(tmp_path) not in str(exc_info.value)
    malformed = tmp_path / "malformed.json"
    malformed.write_text("{not json", encoding="utf-8")
    with pytest.raises(HtmlToNativeError) as exc_info:
        convert_html_to_native(malformed, tmp_path / "o2")
    assert exc_info.value.code == "invalid_json"
    list_json = tmp_path / "list.json"
    list_json.write_text("[1, 2, 3]", encoding="utf-8")
    with pytest.raises(HtmlToNativeError) as exc_info:
        convert_html_to_native(list_json, tmp_path / "o3")
    assert exc_info.value.code == "invalid_input"
    unknown = tmp_path / "notes.txt"
    unknown.write_text("plain text", encoding="utf-8")
    with pytest.raises(HtmlToNativeError) as exc_info:
        convert_html_to_native(unknown, tmp_path / "o4")
    assert exc_info.value.code == "unrecognized_input"
    with pytest.raises(HtmlToNativeError) as exc_info:
        convert_html_to_native(12345, tmp_path / "o5")
    assert exc_info.value.code == "invalid_input"
    with pytest.raises(HtmlToNativeError) as exc_info:
        convert_html_to_native(
            snapshot, tmp_path / "o6", base_dir=tmp_path, policy={"unknown": True}
        )
    assert exc_info.value.code == "invalid_policy"
    with pytest.raises(HtmlToNativeError) as exc_info:
        convert_html_to_native(
            snapshot, tmp_path / "o9", base_dir=tmp_path, min_font_pt=12
        )
    assert exc_info.value.code == "invalid_font_policy"
    bad_blueprint = tmp_path / "bad.blueprint.json"
    bad_blueprint.write_text(
        json.dumps(
            {
                "title": "坏蓝图",
                "width_in": 10.0,
                "height_in": 5.625,
                "units": "inches",
                "pages": [
                    {
                        "title": None,
                        "subtitle": None,
                        "role": "content",
                        "background": "#FFFFFF",
                        "shapes": [],
                        "lines": [],
                        "text_blocks": [
                            {
                                "text": "太小",
                                "rect": {"x": 1, "y": 1, "w": 2, "h": 1},
                                "source_ref": "p1.text[0]",
                                "font_size_pt": 8.0,
                                "color": "#111111",
                            }
                        ],
                        "images": [],
                        "tables": [],
                        "charts": [],
                        "notes": "备注",
                    }
                ],
            }
        ),
        encoding="utf-8",
    )
    with pytest.raises(HtmlToNativeError) as exc_info:
        convert_html_to_native(bad_blueprint, tmp_path / "o10")
    assert exc_info.value.code == "invalid_blueprint"


def test_image_validation_and_full_page_forbidden(tmp_path: Path) -> None:
    snapshot = _base_snapshot(tmp_path)
    corrupt = tmp_path / "assets" / "corrupt.png"
    corrupt.write_bytes(b"not a png")
    bad = copy.deepcopy(snapshot)
    bad["pages"][0]["images"][0]["path"] = "assets/corrupt.png"
    with pytest.raises(HtmlToNativeError) as exc_info:
        convert_html_to_native(bad, tmp_path / "out-corrupt", base_dir=tmp_path)
    assert exc_info.value.code == "invalid_image"
    assert str(tmp_path) not in str(exc_info.value)
    # Symlink pointing outside base_dir is rejected without leaking the path.
    outside = tmp_path.parent / f"{tmp_path.name}-outside.png"
    _make_png(outside)
    link = tmp_path / "assets" / "escape.png"
    try:
        link.symlink_to(outside)
        bad_link = copy.deepcopy(snapshot)
        bad_link["pages"][0]["images"][0]["path"] = "assets/escape.png"
        with pytest.raises(HtmlToNativeError) as exc_info:
            convert_html_to_native(bad_link, tmp_path / "out-link", base_dir=tmp_path)
        assert exc_info.value.code == "invalid_image"
        assert str(tmp_path) not in str(exc_info.value)
    finally:
        link.unlink(missing_ok=True)
        outside.unlink(missing_ok=True)
    no_text = {
        "schema_version": 1,
        "title": "整页图片",
        "width_px": 1920,
        "height_px": 1080,
        "pages": [
            {
                "role": "content",
                "background": "#FFFFFF",
                "text_blocks": [],
                "images": [
                    {
                        "path": "assets/placeholder.png",
                        "rect": {"x": 0, "y": 0, "w": 1920, "h": 1080},
                    }
                ],
            }
        ],
    }
    with pytest.raises(HtmlToNativeError) as exc_info:
        convert_html_to_native(no_text, tmp_path / "out-full", base_dir=tmp_path)
    assert exc_info.value.code == "invalid_snapshot"
    # A full-page image mixed with text passes snapshot validation but is
    # rejected explicitly as full-page raster fake-native.
    full_image = copy.deepcopy(snapshot)
    full_image["pages"][0]["images"][0]["rect"] = {
        "x": 0,
        "y": 0,
        "w": 1920,
        "h": 1080,
    }
    with pytest.raises(HtmlToNativeError) as exc_info:
        convert_html_to_native(full_image, tmp_path / "out-full2", base_dir=tmp_path)
    assert exc_info.value.code == "full_page_raster_forbidden"


def test_overlap_repair_moves_text_without_loss(tmp_path: Path) -> None:
    snapshot = {
        "schema_version": 1,
        "title": "重叠修复",
        "width_px": 1920,
        "height_px": 1080,
        "pages": [
            {
                "role": "content",
                "background": "#FFFFFF",
                "text_blocks": [
                    {
                        "text": "重叠块 A",
                        "rect": {"x": 100, "y": 700, "w": 400, "h": 50},
                        "font_size_px": 28,
                        "color": "#111111",
                    },
                    {
                        "text": "重叠块 B",
                        "rect": {"x": 110, "y": 710, "w": 400, "h": 50},
                        "font_size_px": 28,
                        "color": "#111111",
                    },
                ],
            }
        ],
    }
    result = convert_html_to_native(snapshot, tmp_path / "overlap-out")
    blocks = result.blueprint.pages[0].text_blocks
    first, second = blocks[0], blocks[1]
    overlap_w = min(first.rect.x + first.rect.w, second.rect.x + second.rect.w) - max(
        first.rect.x, second.rect.x
    )
    overlap_h = min(first.rect.y + first.rect.h, second.rect.y + second.rect.h) - max(
        first.rect.y, second.rect.y
    )
    assert max(0.0, overlap_w) * max(0.0, overlap_h) <= 0.08 + 1e-6
    text = _all_shape_text(Presentation(str(result.pptx_path)))
    assert "重叠块 A" in text and "重叠块 B" in text
    assert result.report["gates"]["static_ok"] is True

def test_cli_html_to_pptx_dir_file_errors(
    tmp_path: Path, capsys: pytest.CaptureFixture[str]
) -> None:
    snapshot_path = _write_json(tmp_path / "snap.json", _base_snapshot(tmp_path))
    out_dir = tmp_path / "cli-out"
    rc, out, err = _run_cli(
        capsys,
        ["design", "html-to-pptx", str(snapshot_path), "--out", str(out_dir)],
    )
    assert rc == 0
    assert err == ""
    assert "HTML 转原生 PPTX 完成" in out
    assert "原生对象比例" in out
    assert "文本可编辑=是" in out
    assert "转换报告 ->" in out
    assert (out_dir / "deck.pptx").is_file()
    assert (out_dir / "conversion_report.json").is_file()
    rc, out, err = _run_cli(
        capsys,
        ["design", "html-to-pptx", str(snapshot_path), "--out", str(out_dir)],
    )
    assert rc == 2
    assert out == ""
    assert err.startswith("错误：")
    assert "output_exists" in err
    pptx_path = tmp_path / "cli-single.pptx"
    rc, out, err = _run_cli(
        capsys,
        [
            "design",
            "html-to-pptx",
            str(snapshot_path),
            "--out",
            str(pptx_path),
            "--canvas",
            "wide",
        ],
    )
    assert rc == 0
    assert err == ""
    assert pptx_path.is_file()
    assert "原生对象比例" in out
    rc, out, err = _run_cli(
        capsys,
        [
            "design",
            "html-to-pptx",
            str(snapshot_path),
            "--out",
            str(tmp_path / "nope-out"),
            "--canvas",
            "16x10",
        ],
    )
    assert rc == 2
    assert out == ""
    assert err.startswith("错误：")
    assert "canvas_aspect_mismatch" in err
    assert not (tmp_path / "nope-out").exists()
    rc, out, err = _run_cli(
        capsys,
        [
            "design",
            "html-to-pptx",
            str(tmp_path / "missing.json"),
            "--out",
            str(tmp_path / "missing-out"),
        ],
    )
    assert rc == 2
    assert out == ""
    assert err.startswith("错误：")
    assert "input_not_found" in err
    assert str(tmp_path) not in err
    rc, out, err = _run_cli(capsys, ["design", "html-to-pptx"])
    assert rc == 2
    assert err.startswith("错误：")
    assert out == ""



def test_contrast_repair_chooses_higher_contrast_direction(tmp_path: Path) -> None:
    fixed = _fix_contrast("#777777", "#808080", 14.0, False)
    assert fixed != "#777777"
    assert _contrast_ratio(fixed, "#808080") >= 4.5
    rgb = fixed.lstrip("#")
    assert int(rgb[0:2], 16) < 0x77
    large = _fix_contrast("#777777", "#808080", 20.0, False)
    assert _contrast_ratio(large, "#808080") >= 3.0
    assert _fix_contrast("#000000", "#FFFFFF", 14.0, False) == "#000000"
    assert _fix_contrast("#FFFFFF", "#000000", 20.0, False) == "#FFFFFF"
    snapshot = {
        "schema_version": 1,
        "title": "中灰对比度",
        "width_px": 1920,
        "height_px": 1080,
        "pages": [
            {
                "role": "content",
                "background": "#FFFFFF",
                "shapes": [
                    {
                        "rect": {"x": 100, "y": 100, "w": 1200, "h": 700},
                        "fill": "#808080",
                    }
                ],
                "text_blocks": [
                    {
                        "text": "中灰背景上的文字",
                        "rect": {"x": 220, "y": 260, "w": 800, "h": 80},
                        "font_size_px": 28,
                        "color": "#777777",
                    }
                ],
            }
        ],
    }
    result = convert_html_to_native(snapshot, tmp_path / "gray-out")
    assert result.report["font_policy"]["contrast_adjusted_blocks"] == 1
    block = result.blueprint.pages[0].text_blocks[0]
    assert _contrast_ratio(block.color, "#808080") >= 4.5
    assert result.report["gates"]["static_ok"] is True


def test_staging_failure_cleanup_and_error_code_contract(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    snapshot_path = _write_json(tmp_path / "snap.json", _base_snapshot(tmp_path))
    with monkeypatch.context() as patch:
        def fail_mkdtemp(*_args: Any, **_kwargs: Any) -> str:
            raise OSError("no space left")

        patch.setattr(html_native.tempfile, "mkdtemp", fail_mkdtemp)
        nested_target = tmp_path / "new-parent" / "deeper" / "out"
        with pytest.raises(HtmlToNativeError) as exc_info:
            convert_html_to_native(snapshot_path, nested_target)
        assert exc_info.value.code == "output_error"
    assert not (tmp_path / "new-parent").exists()
    original_mkdir = Path.mkdir
    rollback_root = tmp_path / "rollback"
    failing_dir = rollback_root / "second"

    def flaky_mkdir(self: Path, *args: Any, **kwargs: Any) -> None:
        if self == failing_dir:
            raise OSError("permission denied")
        original_mkdir(self, *args, **kwargs)

    with monkeypatch.context() as patch:
        patch.setattr(Path, "mkdir", flaky_mkdir)
        with pytest.raises(HtmlToNativeError) as exc_info:
            html_native._ensure_parent_dirs(rollback_root / "second")
        assert exc_info.value.code == "output_error"
    assert not rollback_root.exists()

    def fail_build(self: Any, *_args: Any, **_kwargs: Any) -> Any:
        raise BlueprintValidationError("模拟适配器拒绝")

    with monkeypatch.context() as patch:
        patch.setattr(SlideForgeNativeAdapter, "build", fail_build)
        adapter_target = tmp_path / "adapter-fail" / "out"
        with pytest.raises(HtmlToNativeError) as exc_info:
            convert_html_to_native(snapshot_path, adapter_target)
        assert exc_info.value.code == "invalid_blueprint"
    assert not (tmp_path / "adapter-fail").exists()
    assert not any(
        path.name.startswith(".pptforge-html-") for path in tmp_path.iterdir()
    )


def test_non_inch_blueprint_explicit_canvas_rejected(tmp_path: Path) -> None:
    payload = {
        "title": "归一化蓝图",
        "width_in": 13.333,
        "height_in": 7.5,
        "units": "normalized",
        "pages": [
            {
                "title": None,
                "subtitle": None,
                "role": "content",
                "background": "#FFFFFF",
                "shapes": [
                    {
                        "rect": {"x": 0.1, "y": 0.1, "w": 0.5, "h": 0.2},
                        "kind": "rect",
                        "source_ref": "p1.shape[0]",
                        "fill": "#1E2BFF",
                    }
                ],
                "lines": [
                    {
                        "x1": 0.1,
                        "y1": 0.35,
                        "x2": 0.8,
                        "y2": 0.35,
                        "source_ref": "p1.line[0]",
                        "color": "#111111",
                        "width_pt": 1.0,
                    }
                ],
                "text_blocks": [
                    {
                        "text": "归一化文本",
                        "rect": {"x": 0.1, "y": 0.45, "w": 0.5, "h": 0.1},
                        "source_ref": "p1.text[0]",
                        "font_size_pt": 24.0,
                        "color": "#111111",
                    }
                ],
                "images": [],
                "tables": [],
                "charts": [],
                "notes": "归一化备注",
            }
        ],
    }
    out = tmp_path / "normalized-out"
    with pytest.raises(HtmlToNativeError) as exc_info:
        convert_html_to_native(payload, out, canvas="standard")
    assert exc_info.value.code == "invalid_blueprint"
    assert "inches" in exc_info.value.message or "units" in exc_info.value.message
    assert not out.exists()
    assert not list(tmp_path.glob(".pptforge-html-*"))


def test_blank_lines_preserved_in_pre_and_plain_text(tmp_path: Path) -> None:
    long_text = ("长" * 50) + "\n\n短"
    snapshot = {
        "schema_version": 1,
        "title": "空行保留",
        "width_px": 1920,
        "height_px": 1080,
        "pages": [
            {
                "role": "content",
                "background": "#FFFFFF",
                "text_blocks": [
                    {
                        "text": "A\n\nB",
                        "rect": {"x": 100, "y": 80, "w": 500, "h": 120},
                        "font_size_px": 24,
                        "color": "#111111",
                        "pre": True,
                    },
                    {
                        "text": "C\n\nD",
                        "rect": {"x": 100, "y": 300, "w": 500, "h": 120},
                        "font_size_px": 24,
                        "color": "#111111",
                    },
                    {
                        "text": "\nE\n\nF\n",
                        "rect": {"x": 100, "y": 520, "w": 500, "h": 140},
                        "font_size_px": 24,
                        "color": "#111111",
                        "pre": True,
                    },
                    {
                        "text": long_text,
                        "rect": {"x": 100, "y": 760, "w": 700, "h": 80},
                        "font_size_px": 24,
                        "color": "#111111",
                    },
                ],
            }
        ],
    }
    blueprint = snapshot_to_blueprint(snapshot)
    blocks = blueprint.pages[0].text_blocks
    assert blocks[0].text == "A\n\nB"
    assert blocks[1].text == "C\n\nD"
    assert blocks[2].text == "E\n\nF"
    assert "\n\n" in blocks[3].text
    assert _strip_ws(blocks[3].text) == _strip_ws(long_text)
    for block in blocks:
        line_count = len(block.text.split("\n"))
        needed = line_count * block.font_size_pt * 1.28 / 72.0
        assert block.rect.h >= needed - 1e-3
    result = convert_html_to_native(snapshot, tmp_path / "blank-out")
    all_text = _all_shape_text(Presentation(str(result.pptx_path)))
    assert "A\n\nB" in all_text
    assert "C\n\nD" in all_text
    assert "E\n\nF" in all_text
    assert result.report["gates"]["static_ok"] is True



def _rich_snapshot() -> dict[str, Any]:
    return {
        "schema_version": 1,
        "kind": "dom_snapshot",
        "title": "富文本测试",
        "width_px": 1920,
        "height_px": 1080,
        "pages": [
            {
                "role": "content",
                "background": "#FFFFFF",
                "text_blocks": [
                    {
                        "text": "04/ 14",
                        "rect": {"x": 1500, "y": 900, "w": 180, "h": 60},
                        "font_size_px": 34,
                        "color": "#111111",
                        "bold": True,
                        "font_family": "IBM Plex Mono",
                        "runs": [
                            {
                                "text": "04",
                                "bold": True,
                                "italic": False,
                                "color": "#111111",
                                "font_size_px": 34,
                                "font_family": "IBM Plex Mono",
                                "letter_spacing_px": 0,
                            },
                            {
                                "text": "/ 14",
                                "bold": False,
                                "italic": False,
                                "color": "#111111",
                                "font_size_px": 18,
                                "font_family": "IBM Plex Mono",
                                "letter_spacing_px": 0,
                            },
                        ],
                    },
                    {
                        "text": "Code italic tail",
                        "rect": {"x": 100, "y": 100, "w": 900, "h": 100},
                        "font_size_px": 48,
                        "color": "#0A0A0B",
                        "bold": True,
                        "italic": False,
                        "font_family": "IBM Plex Mono",
                        "letter_spacing_px": 2,
                        "runs": [
                            {
                                "text": "Code ",
                                "bold": True,
                                "italic": False,
                                "color": "#0A0A0B",
                                "font_size_px": 48,
                                "font_family": "IBM Plex Mono",
                                "letter_spacing_px": 2,
                            },
                            {
                                "text": "italic",
                                "bold": True,
                                "italic": True,
                                "color": "#B22222",
                                "font_size_px": 32,
                                "font_family": "Newsreader",
                                "letter_spacing_px": 0,
                            },
                            {
                                "text": " tail",
                                "bold": True,
                                "italic": False,
                                "color": "#0A0A0B",
                                "font_size_px": 48,
                                "font_family": "IBM Plex Mono",
                                "letter_spacing_px": 2,
                            },
                        ],
                    },
                    {
                        "text": "可见备注区正文",
                        "rect": {"x": 100, "y": 320, "w": 700, "h": 70},
                        "font_size_px": 30,
                        "color": "#111111",
                        "italic": True,
                        "font_family": "Newsreader",
                        "letter_spacing_px": 1,
                    },
                ],
            }
        ],
    }


def _rich_policy_available() -> bool:
    adapter_fields = set(getattr(AdapterGatePolicy, "__dataclass_fields__", {}))
    return bool(
        _RICH_TEXT_SUPPORTED
        and {"allowed_font_families", "font_size_mode", "reading_min_font_pt"}
        <= adapter_fields
    )


def _design_policy_full() -> bool:
    design_fields = set(getattr(GatePolicy, "__dataclass_fields__", {}))
    return {
        "allowed_font_families",
        "font_size_mode",
        "reading_min_font_pt",
    } <= design_fields


def _assert_pptx_rich_runs(
    pptx_path: Path, note_text: str = "可见备注区正文"
) -> None:
    prs = Presentation(str(pptx_path))
    frames = [
        shape.text_frame
        for slide in prs.slides
        for shape in slide.shapes
        if shape.has_text_frame and shape.text_frame.text
    ]
    page_frame = next(frame for frame in frames if "04/ 14" in frame.text)
    assert "04/ 14" in page_frame.text and "\n" not in page_frame.text
    page_runs = [run for paragraph in page_frame.paragraphs for run in paragraph.runs]
    assert [run.text for run in page_runs] == ["04", "/ 14"]
    assert page_runs[0].font.name == "IBM Plex Mono"
    assert page_runs[1].font.name == "IBM Plex Mono"
    assert page_runs[0].font.size is not None
    assert page_runs[1].font.size is not None
    assert page_runs[0].font.size.pt > page_runs[1].font.size.pt
    rich_frame = next(frame for frame in frames if "Code italic tail" in frame.text)
    rich_runs = [
        run for paragraph in rich_frame.paragraphs for run in paragraph.runs
    ]
    assert [run.text for run in rich_runs] == ["Code ", "italic", " tail"]
    assert [run.font.name for run in rich_runs] == [
        "IBM Plex Mono",
        "Newsreader",
        "IBM Plex Mono",
    ]
    assert rich_runs[1].font.italic is True
    assert rich_runs[0].font.italic is not True
    assert str(rich_runs[1].font.color.rgb) == "B22222"
    assert rich_runs[0].font.size is not None and rich_runs[1].font.size is not None
    assert rich_runs[0].font.size.pt > rich_runs[1].font.size.pt
    note_frame = next(frame for frame in frames if note_text in frame.text)
    note_runs = [run for paragraph in note_frame.paragraphs for run in paragraph.runs]
    assert note_runs[0].font.italic is True
    assert note_runs[0].font.name == "Newsreader"
    spacing_values: list[str] = []
    for run in rich_runs:
        rpr = run._r.find(
            "{http://schemas.openxmlformats.org/drawingml/2006/main}rPr"
        )
        if rpr is not None and rpr.get("spc") is not None:
            spacing_values.append(str(rpr.get("spc")))
    assert any(value not in ("0", "-0") for value in spacing_values)


def test_snapshot_rich_text_runs_italic_fonts_and_small_page_number(
    tmp_path: Path,
) -> None:
    snapshot = _rich_snapshot()
    blueprint = snapshot_to_blueprint(snapshot)
    blocks = blueprint.pages[0].text_blocks
    assert blocks[0].text == "04/ 14"
    assert "\n" not in blocks[0].text
    assert blocks[1].text == "Code italic tail"
    assert blocks[2].text == "可见备注区正文"
    if _RICH_TEXT_SUPPORTED:
        block0 = blocks[0]
        block1 = blocks[1]
        block2 = blocks[2]
        assert getattr(block0, "font_family", None) == "Microsoft YaHei"
        assert block0.runs
        assert block1.runs
        assert block2.italic is True
    rich_policy = _rich_policy_available()
    policy = (
        {
            "allowed_font_families": [
                "Microsoft YaHei",
                "IBM Plex Mono",
                "Newsreader",
            ],
            "font_size_mode": "reading",
            "reading_min_font_pt": 13.0,
        }
        if rich_policy
        else None
    )
    snapshot_path = _write_json(tmp_path / "rich.snapshot.json", snapshot)
    result = convert_html_to_native(snapshot_path, tmp_path / "rich-out", policy=policy)
    report = result.report
    assert report["text_editable"] is True
    assert report["gates"]["editability_ok"] is True
    stats = report["font_policy"]
    assert stats["input_run_blocks"] == 2
    assert stats["input_run_segments"] == 5
    assert stats["italic_runs"] >= 2
    assert stats["letter_spacing_runs"] >= 3
    text = _all_shape_text(Presentation(str(result.pptx_path)))
    assert "04/ 14" in text
    assert "Code italic tail" in text
    assert "可见备注区正文" in text
    if rich_policy:
        assert stats["rich_text_supported"] is True
        assert set(stats["font_families_output"]) >= {
            "IBM Plex Mono",
            "Newsreader",
        }
        assert stats["passed_through_font_blocks"] >= 2
        assert stats["passed_through_font_runs"] >= 3
        _assert_pptx_rich_runs(result.pptx_path)
    else:
        assert stats["rich_text_supported"] is False
        assert stats["font_families_output"] == ["Microsoft YaHei"]
        assert stats["normalized_font_blocks"] >= 1
        assert stats["normalized_font_runs"] >= 1
        _check_fonts_all_yahei(Presentation(str(result.pptx_path)))


def test_editability_policy_mapping_and_reading_fonts(tmp_path: Path) -> None:
    base_policy = AdapterGatePolicy()
    mapped = _editability_policy_from_adapter(base_policy)
    assert mapped.min_native_object_ratio == base_policy.min_native_object_ratio
    assert mapped.require_notes == base_policy.require_notes
    assert mapped.require_font_family == base_policy.require_font_family
    assert mapped.min_font_pt == base_policy.min_font_pt
    families, fallback = _policy_font_settings(base_policy)
    assert families == ("Microsoft YaHei",)
    assert fallback == "Microsoft YaHei"
    if _rich_policy_available():
        allowed = ["Newsreader", "IBM Plex Mono", "Microsoft YaHei"]
        custom = AdapterGatePolicy(
            allowed_font_families=allowed,
            font_size_mode="reading",
            reading_min_font_pt=11.0,
        )
        mapped_custom = _editability_policy_from_adapter(custom)
        if _design_policy_full():
            assert tuple(mapped_custom.allowed_font_families) == tuple(allowed)
            assert mapped_custom.font_size_mode == "reading"
            assert mapped_custom.reading_min_font_pt == 11.0
            assert mapped_custom.effective_min_font_pt() == 11.0
        else:
            assert mapped_custom.require_font_family == custom.require_font_family
            assert mapped_custom.min_native_object_ratio == custom.min_native_object_ratio
        custom_families, custom_fallback = _policy_font_settings(custom)
        assert custom_families == tuple(allowed)
        assert custom_fallback == "Microsoft YaHei"
        blueprint_payload = {
            "title": "非 YaHei 蓝图",
            "width_in": 13.333,
            "height_in": 7.5,
            "units": "inches",
            "pages": [
                {
                    "title": None,
                    "subtitle": None,
                    "role": "content",
                    "background": "#FFFFFF",
                    "shapes": [],
                    "lines": [],
                    "images": [],
                    "tables": [],
                    "charts": [],
                    "notes": "非 YaHei 备注",
                    "text_blocks": [
                        {
                            "text": "Serif Mono",
                            "rect": {"x": 1.0, "y": 1.0, "w": 8.0, "h": 1.0},
                            "source_ref": "p1.text[0]",
                            "font_size_pt": 24.0,
                            "color": "#111111",
                            "bold": False,
                            "font_family": "Newsreader",
                            "italic": True,
                            "char_spacing_pt": 1.5,
                            "runs": [
                                {
                                    "text": "Serif ",
                                    "bold": False,
                                    "italic": True,
                                    "color": "#111111",
                                    "font_family": "Newsreader",
                                    "font_size_pt": 24.0,
                                    "char_spacing_pt": 1.5,
                                },
                                {
                                    "text": "Mono",
                                    "bold": True,
                                    "italic": False,
                                    "color": "#B22222",
                                    "font_family": "IBM Plex Mono",
                                    "font_size_pt": 18.0,
                                },
                            ],
                        }
                    ],
                }
            ],
        }
        bp_path = _write_json(tmp_path / "font.blueprint.json", blueprint_payload)
        with pytest.raises(HtmlToNativeError) as exc_info:
            convert_html_to_native(bp_path, tmp_path / "default-font-out")
        assert exc_info.value.code in {"policy_failed", "editability_gate_failed"}
        allowed_out = convert_html_to_native(
            bp_path,
            tmp_path / "allowed-font-out",
            policy={
                "allowed_font_families": allowed,
                "font_size_mode": "reading",
                "reading_min_font_pt": 11.0,
            },
        )
        assert allowed_out.report["gates"]["adapter_policy_ok"] is True
        assert allowed_out.report["gates"]["editability_ok"] is True
        expected_mode = "design_gate" if _design_policy_full() else "adapter_semantic_fallback"
        assert allowed_out.report["gates"]["editability_mode"] == expected_mode
        prs = Presentation(str(allowed_out.pptx_path))
        runs = [
            run
            for slide in prs.slides
            for shape in slide.shapes
            if shape.has_text_frame
            for paragraph in shape.text_frame.paragraphs
            for run in paragraph.runs
            if run.text
        ]
        fonts = {run.font.name for run in runs}
        assert "Newsreader" in fonts and "IBM Plex Mono" in fonts
        assert any(run.font.italic is True for run in runs if run.text == "Serif ")
    else:
        assert "allowed_font_families" not in {
            *getattr(mapped, "__dataclass_fields__", {})
        }
        fake_policy = type(
            "FakePolicy",
            (),
            {
                "min_native_object_ratio": 0.85,
                "require_all_text_editable": True,
                "require_notes": True,
                "require_font_family": "Custom Font",
                "require_ea_font": True,
                "min_font_pt": 14.0,
                "forbid_svg_only_blip": True,
                "forbid_external_relationships": True,
                "max_picture_area_ratio": 0.5,
                "allowed_font_families": ["Custom Font"],
                "font_size_mode": "reading",
                "reading_min_font_pt": 10.0,
            },
        )()
        mapped_fake = _editability_policy_from_adapter(fake_policy)
        assert mapped_fake.min_native_object_ratio == 0.85
        assert mapped_fake.require_font_family == "Custom Font"
        assert mapped_fake.require_notes is True
        assert mapped_fake.min_font_pt == 14.0
        assert mapped_fake.max_picture_area_ratio == 0.5
        snapshot = _rich_snapshot()
        with pytest.raises(HtmlToNativeError) as exc_info:
            convert_html_to_native(
                snapshot,
                tmp_path / "unsupported-policy",
                policy={"allowed_font_families": ["Archivo"]},
            )
        assert exc_info.value.code == "invalid_policy"


def test_unsupported_image_formats_rejected_early(tmp_path: Path) -> None:
    for fmt, ext in (("WEBP", "webp"), ("ICO", "ico")):
        asset = tmp_path / "assets" / f"unsupported.{ext}"
        asset.parent.mkdir(parents=True, exist_ok=True)
        Image.new("RGB", (48, 48), (20, 40, 200)).save(asset, format=fmt)
        snapshot = _base_snapshot(tmp_path)
        snapshot["pages"][0]["images"][0]["path"] = f"assets/unsupported.{ext}"
        out = tmp_path / f"unsupported-{ext}"
        with pytest.raises(HtmlToNativeError) as exc_info:
            convert_html_to_native(snapshot, out, base_dir=tmp_path)
        assert exc_info.value.code == "invalid_image"
        assert "格式" in exc_info.value.message
        assert not out.exists()
        assert not list(tmp_path.glob(".pptforge-html-*"))


def test_minimal_native_run_filters_fields_and_degrades_safely(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    from dataclasses import dataclass

    @dataclass
    class MinimalRun:
        text: str
        bold: bool | None = None
        color: str | None = None

    minimal = html_native._make_native_text_run(
        MinimalRun,
        frozenset({"text", "bold", "color"}),
        text="plain",
        bold=True,
        italic=True,
        color="#112233",
        font_family="Archivo",
        font_size_pt=15.0,
        char_spacing_pt=1.5,
    )
    assert minimal is not None
    assert minimal.text == "plain"
    assert minimal.bold is True
    assert minimal.color == "#112233"

    class ExplodingRun:
        def __init__(self, **_kwargs: Any) -> None:
            raise TypeError("rich run fields unsupported")

    compat_fields = frozenset(
        {
            "text",
            "rect",
            "source_ref",
            "font_size_pt",
            "color",
            "bold",
            "align",
            "valign",
            "line_spacing",
        }
    )
    with monkeypatch.context() as patch:
        patch.setattr(html_native, "_RICH_TEXT_SUPPORTED", False)
        patch.setattr(html_native, "_NATIVE_TEXT_RUN_CLS", ExplodingRun)
        patch.setattr(html_native, "_NATIVE_RUN_FIELDS", frozenset({"text"}))
        patch.setattr(html_native, "_NATIVE_TEXT_FIELDS", compat_fields)
        result = convert_html_to_native(
            _rich_snapshot(), tmp_path / "degraded-out"
        )
    assert result.report["font_policy"]["rich_text_supported"] is False
    assert result.report["font_policy"]["input_run_blocks"] >= 2
    assert result.report["font_policy"]["input_run_segments"] >= 5
    assert result.report["font_policy"]["normalized_font_blocks"] >= 1
    for block in result.blueprint.pages[0].text_blocks:
        assert getattr(block, "runs", []) == []
    assert result.report["gates"]["static_ok"] is True
    _check_fonts_all_yahei(Presentation(str(result.pptx_path)))


def test_callable_allowed_families_policy_maps_and_passes_design_gate(
    tmp_path: Path,
) -> None:
    allowed = ["Archivo", "IBM Plex Mono", "Newsreader", "Microsoft YaHei"]

    class CallableOnlyPolicy(AdapterGatePolicy):
        def allowed_families(self) -> list[str]:
            return list(allowed)

    policy = CallableOnlyPolicy()
    families, fallback = _policy_font_settings(policy)
    assert families == tuple(allowed)
    assert fallback == "Microsoft YaHei"
    design_fields = set(getattr(GatePolicy, "__dataclass_fields__", {}))
    can_represent = _editability_policy_can_represent(policy)
    assert can_represent is ("allowed_font_families" in design_fields)
    mapped = _editability_policy_from_adapter(policy)
    assert mapped.min_native_object_ratio == policy.min_native_object_ratio
    assert mapped.require_notes == policy.require_notes
    if "allowed_font_families" in design_fields:
        assert tuple(mapped.allowed_font_families) == tuple(allowed)
    result = convert_html_to_native(
        _rich_snapshot(),
        tmp_path / "callable-policy-out",
        canvas="wide",
        policy=policy,
    )
    assert result.report["gates"]["static_ok"] is True
    assert result.report["gates"]["editability_ok"] is True
    assert result.report["font_policy"]["rich_text_supported"] is True
    assert set(result.report["font_policy"]["font_families_output"]) >= {
        "IBM Plex Mono",
        "Newsreader",
    }
    _assert_pptx_rich_runs(result.pptx_path)


def test_default_notes_format_neutral_for_jpeg_and_bmp_images(
    tmp_path: Path,
) -> None:
    assets = tmp_path / "assets"
    assets.mkdir(parents=True, exist_ok=True)
    Image.new("RGB", (64, 48), (30, 43, 255)).save(assets / "photo.jpg", format="JPEG")
    Image.new("RGB", (64, 48), (255, 176, 0)).save(assets / "photo.bmp", format="BMP")
    snapshot = {
        "schema_version": 1,
        "title": "图片备注",
        "width_px": 1920,
        "height_px": 1080,
        "pages": [
            {
                "role": "content",
                "background": "#FFFFFF",
                "shapes": [
                    {
                        "rect": {"x": 100 + i * 120, "y": 100, "w": 80, "h": 80},
                        "fill": "#1E2BFF",
                    }
                    for i in range(4)
                ],
                "text_blocks": [
                    {
                        "text": "JPEG 页原生文本",
                        "rect": {"x": 100, "y": 260, "w": 600, "h": 60},
                        "font_size_px": 32,
                        "color": "#111111",
                    }
                ],
                "images": [
                    {
                        "path": "assets/photo.jpg",
                        "rect": {"x": 1000, "y": 200, "w": 320, "h": 240},
                        "fit": "contain",
                    }
                ],
            },
            {
                "role": "content",
                "background": "#FFFFFF",
                "shapes": [
                    {
                        "rect": {"x": 100 + i * 120, "y": 100, "w": 80, "h": 80},
                        "fill": "#FFB000",
                    }
                    for i in range(4)
                ],
                "text_blocks": [
                    {
                        "text": "BMP 页原生文本",
                        "rect": {"x": 100, "y": 260, "w": 600, "h": 60},
                        "font_size_px": 32,
                        "color": "#111111",
                    }
                ],
                "images": [
                    {
                        "path": "assets/photo.bmp",
                        "rect": {"x": 1000, "y": 200, "w": 320, "h": 240},
                        "fit": "contain",
                    }
                ],
            },
        ],
    }
    result = convert_html_to_native(
        snapshot, tmp_path / "image-notes-out", base_dir=tmp_path
    )
    layers = result.report["image_layers"]
    assert len(layers) == 2
    assert layers[0]["path"].endswith(".jpg")
    assert layers[1]["path"].endswith(".bmp")
    prs = Presentation(str(result.pptx_path))
    assert len(_notes_texts(prs)) == 2
    for notes in _notes_texts(prs):
        assert "图片层" in notes
        assert "混合" in notes
        assert "高 DPI" not in notes
        assert "透明" not in notes
        assert "PNG" not in notes
    assert "JPEG 页原生文本" in _all_shape_text(prs)
    assert "BMP 页原生文本" in _all_shape_text(prs)
    assert result.report["gates"]["static_ok"] is True
    assert result.report["gates"]["editability_ok"] is True


@pytest.mark.parametrize(
    ("failed_gates", "expected_code"),
    [
        (["static"], "quality_gate_failed"),
        (["ooxml"], "quality_gate_failed"),
        (["semantic"], "quality_gate_failed"),
        (["policy"], "policy_failed"),
        (["static", "policy"], "quality_gate_failed"),
        ([], "adapter_failed"),
    ],
)
def test_adapter_failure_code_uses_failing_gate(
    tmp_path: Path,
    monkeypatch: pytest.MonkeyPatch,
    failed_gates: list[str],
    expected_code: str,
) -> None:
    gates: dict[str, dict[str, Any]] = {
        name: {"ok": name not in failed_gates, "issues": []}
        for name in ("static", "ooxml", "semantic", "policy")
    }
    for name in failed_gates:
        gates[name]["issues"] = [f"{name} failure detail"]
    report = AdapterReport(
        adapter="slideforge_native",
        adapter_version="test",
        engine_license="MIT",
        gate_results=gates,
        error="synthetic adapter failure" if not failed_gates else None,
    )
    fake_output = AdapterOutput(pptx_path=None, report=report, success=False)
    target = tmp_path / f"gate-fail-{'-'.join(failed_gates) or 'unknown'}"
    snapshot = _base_snapshot(tmp_path)
    with monkeypatch.context() as patch:
        patch.setattr(
            SlideForgeNativeAdapter,
            "build",
            lambda *_args, **_kwargs: fake_output,
        )
        with pytest.raises(HtmlToNativeError) as exc_info:
            convert_html_to_native(snapshot, target, base_dir=tmp_path)
    assert exc_info.value.code == expected_code
    if failed_gates:
        assert any("failure detail" in issue for issue in exc_info.value.issues)
    else:
        assert any(
            "synthetic adapter failure" in issue
            for issue in exc_info.value.issues
        )
    assert not target.exists()

def test_docs_no_local_machine_paths_and_contract_mentions() -> None:
    root = Path(__file__).resolve().parents[1]
    docs = (root / "docs" / "design" / "html-native-bridge.md").read_text(
        encoding="utf-8"
    )
    home_prefix = "/" + "home" + "/"
    forbidden = (
        home_prefix,
        "1005" + "3917",
        "civenv-" + "aesth005",
        "tmp-" + "aesth005",
        "native/" + "product",
        "blueprint_" + "invalid",
    )
    for token in forbidden:
        assert token not in docs
    assert "invalid_blueprint" in docs
    assert "adapter_failed" in docs and "html_to_native_error" in docs
    assert "html_extraction_not_available" in docs
    assert "AESTH-005b" in docs
    assert "--canvas wide" in docs
    assert "runs" in docs and "allowed_font_families" in docs
    tests_text = Path(__file__).resolve().read_text(encoding="utf-8")
    for token in (home_prefix, "1005" + "3917", "civenv-" + "aesth005", "tmp-" + "aesth005"):
        assert token not in tests_text


def test_html_input_requires_part2_extraction(
    tmp_path: Path, capsys: pytest.CaptureFixture[str]
) -> None:
    html_path = tmp_path / "deck.html"
    html_path.write_text(
        "<html><body><div class='slide'>hi</div></body></html>", encoding="utf-8"
    )
    with pytest.raises(HtmlToNativeError) as exc_info:
        convert_html_to_native(html_path, tmp_path / "html-out")
    assert exc_info.value.code == "html_extraction_not_available"
    assert "AESTH-005b" in exc_info.value.message
    assert "snapshot" in exc_info.value.message
    assert not (tmp_path / "html-out").exists()
    with pytest.raises(HtmlToNativeError) as exc_info:
        convert_html_to_native(
            "<html><body><div class='slide'>hi</div></body></html>",
            tmp_path / "html-text-out",
        )
    assert exc_info.value.code == "html_extraction_not_available"
    cli_out = tmp_path / "cli-html-out"
    rc, out, err = _run_cli(
        capsys,
        ["design", "html-to-pptx", str(html_path), "--out", str(cli_out)],
    )
    assert rc == 2
    assert out == ""
    assert err.startswith("错误：")
    assert "AESTH-005b" in err
    assert not cli_out.exists()
