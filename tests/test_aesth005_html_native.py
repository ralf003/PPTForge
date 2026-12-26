"""AESTH-005 HTML deck → NativeDeckBlueprint → native PPTX bridge regression tests."""

from __future__ import annotations

import copy
import hashlib
import json
import os
import re
import shutil
import sys
import threading
import zipfile
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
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
    PreviewUnavailableError,
    convert_html_to_native,
    evaluate_editability,
    extract_html_snapshot,
    html_native,
    render_deck,
    review_deck,
    snapshot_to_blueprint,
)
from pptforge.design.html_native import (
    _RICH_TEXT_SUPPORTED,
    DEFAULT_MAX_FONT_PT,
    DEFAULT_MIN_FONT_PT,
    NO_SANDBOX_OPT_IN_ENV,
    _allow_no_sandbox,
    _builtin_browser_args,
    _builtin_extractor_script,
    _builtin_launch_config,
    _contrast_ratio,
    _editability_policy_can_represent,
    _editability_policy_from_adapter,
    _fix_contrast,
    _policy_font_settings,
    _sanitize_active_markup,
    _security_report,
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

def test_snapshot_to_blueprint_wide_custom_canvas_and_font_clamps(
    tmp_path: Path,
) -> None:
    snapshot = _base_snapshot(tmp_path)
    wide = snapshot_to_blueprint(snapshot, canvas="wide")
    assert wide.width_in == 20.0 and wide.height_in == 11.25
    page = wide.pages[0]
    blocks = {block.source_ref: block for block in page.text_blocks}
    assert blocks["p01.text[0]"].font_size_pt == pytest.approx(15.0, abs=0.01)
    assert blocks["p01.text[1]"].font_size_pt == pytest.approx(150.0, abs=0.01)
    assert blocks["p01.text[2]"].font_size_pt == pytest.approx(34.5, abs=0.01)
    assert page.shapes[0].rect.x == pytest.approx(1180 / 96.0, abs=0.01)
    assert page.shapes[0].line_width_pt == pytest.approx(1.5, abs=0.01)
    custom = snapshot_to_blueprint(snapshot, canvas="16x9")
    assert custom.width_in == pytest.approx(16.0)
    assert custom.height_in == pytest.approx(9.0)
    custom_blocks = {block.source_ref: block for block in custom.pages[0].text_blocks}
    assert custom_blocks["p01.text[1]"].font_size_pt == pytest.approx(120.0, abs=0.01)
    assert custom_blocks["p01.text[0]"].font_size_pt == 13.0
    mapping_canvas = snapshot_to_blueprint(snapshot, canvas={"width_in": 16, "height_in": 9})
    assert mapping_canvas.width_in == 16.0
    tuple_canvas = snapshot_to_blueprint(snapshot, canvas=(16.0, 9.0))
    assert tuple_canvas.width_in == 16.0
    small = {
        "schema_version": 1,
        "title": "小画布",
        "width_px": 1280,
        "height_px": 720,
        "pages": [
            {
                "background": "#FFFFFF",
                "text_blocks": [
                    {
                        "text": "正文 18px",
                        "rect": {"x": 128, "y": 100, "w": 300, "h": 40},
                        "font_size_px": 18,
                        "color": "#111111",
                    }
                ],
            }
        ],
    }
    small_bp = snapshot_to_blueprint(small)
    assert small_bp.width_in == pytest.approx(13.333)
    assert small_bp.pages[0].text_blocks[0].font_size_pt == pytest.approx(13.5, abs=0.01)
    assert small_bp.pages[0].text_blocks[0].rect.x == pytest.approx(128 / 96.0 - 0.02, abs=0.01)
    huge = {
        "schema_version": 1,
        "width_px": 1920,
        "height_px": 1080,
        "pages": [
            {
                "text_blocks": [
                    {
                        "text": "巨大字号",
                        "rect": {"x": 100, "y": 100, "w": 900, "h": 200},
                        "font_size_px": 900,
                        "color": "#111111",
                    }
                ]
            }
        ],
    }
    huge_bp = snapshot_to_blueprint(huge)
    assert huge_bp.pages[0].text_blocks[0].font_size_pt == 200.0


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
    assert report["security"]["input_trust"] == "structured_offline"
    assert report["security"]["chromium_sandbox"] is None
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
            snapshot, tmp_path / "o7", base_dir=tmp_path, raster_scale=9
        )
    assert exc_info.value.code == "invalid_argument"
    with pytest.raises(HtmlToNativeError) as exc_info:
        convert_html_to_native(
            snapshot, tmp_path / "o8", base_dir=tmp_path, raster_pages="0"
        )
    assert exc_info.value.code == "invalid_argument"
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


def test_contrast_and_overlap_repaired(tmp_path: Path) -> None:
    snapshot = {
        "schema_version": 1,
        "title": "对比度与重叠",
        "width_px": 1920,
        "height_px": 1080,
        "pages": [
            {
                "role": "content",
                "background": "#FFFFFF",
                "shapes": [
                    {
                        "rect": {"x": 100, "y": 100, "w": 900, "h": 500},
                        "fill": "#0A0A0B",
                    }
                ],
                "text_blocks": [
                    {
                        "text": "暗底上的低对比文字",
                        "rect": {"x": 160, "y": 160, "w": 600, "h": 60},
                        "font_size_px": 32,
                        "color": "#111111",
                        "bold": True,
                    },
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
    snapshot_path = _write_json(tmp_path / "overlap.json", snapshot)
    result = convert_html_to_native(snapshot_path, tmp_path / "out")
    blocks = result.blueprint.pages[0].text_blocks
    dark_block = next(block for block in blocks if "低对比" in block.text)
    from pptforge.design import contrast_ratio
    assert dark_block.color != "#111111"
    assert contrast_ratio(dark_block.color, "#0A0A0B") >= 3.0
    first, second = blocks[1], blocks[2]
    overlap_w = min(first.rect.x + first.rect.w, second.rect.x + second.rect.w) - max(
        first.rect.x, second.rect.x
    )
    overlap_h = min(first.rect.y + first.rect.h, second.rect.y + second.rect.h) - max(
        first.rect.y, second.rect.y
    )
    area = max(0.0, overlap_w) * max(0.0, overlap_h)
    assert area <= 0.08 + 1e-6
    assert "重叠块 A" in _all_shape_text(Presentation(str(result.pptx_path)))
    assert "重叠块 B" in _all_shape_text(Presentation(str(result.pptx_path)))
    assert result.report["font_policy"]["contrast_adjusted_blocks"] == 1
    assert result.report["font_policy"]["overlap_moves"] >= 1


def test_injected_extractor_callable_script_and_env(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    html_path = tmp_path / "deck.html"
    html_path.write_text("<html><body><div class='slide'>hi</div></body></html>", encoding="utf-8")
    snapshot = _base_snapshot(tmp_path)
    options_seen: dict[str, Any] = {}

    def callable_extractor(path: Path, options: dict[str, Any]) -> dict[str, Any]:
        options_seen["html"] = path
        options_seen.update(options)
        assets_dir = Path(options["assets_dir"])
        assets_dir.mkdir(parents=True, exist_ok=True)
        _make_png(assets_dir.parent / "callable.png")
        snap = copy.deepcopy(snapshot)
        snap["title"] = "来自可调用提取器"
        snap["pages"] = [
            {
                "role": "cover",
                "background": "#FFFFFF",
                "text_blocks": [
                    {
                        "text": "可调用提取器输出",
                        "rect": {"x": 100, "y": 100, "w": 700, "h": 60},
                        "font_size_px": 32,
                        "color": "#111111",
                    }
                ],
            }
        ]
        return snap

    callable_out = convert_html_to_native(
        html_path,
        tmp_path / "out-callable",
        extractor=callable_extractor,
        raster_selectors=[".illus svg"],
        raster_pages="1,2",
        raster_scale=3,
    )
    assert options_seen["html"] == html_path
    assert options_seen["raster_selectors"] == [".illus svg"]
    assert options_seen["raster_pages"] == [1, 2]
    assert options_seen["raster_scale"] == 3.0
    assert options_seen["assets_dir"].endswith(os.sep + "assets")
    assert callable_out.blueprint.title == "来自可调用提取器"
    assert "可调用提取器输出" in _all_shape_text(
        Presentation(str(callable_out.pptx_path))
    )
    assert callable_out.report["source"]["kind"] == "html"

    script = tmp_path / "extract_fixture.py"
    script.write_text(
        "\n".join(
            [
                "import argparse, json",
                "from pathlib import Path",
                "ap = argparse.ArgumentParser()",
                "ap.add_argument('--html')",
                "ap.add_argument('--out')",
                "ap.add_argument('--assets-dir')",
                "ap.add_argument('--page-selector')",
                "ap.add_argument('--raster-selector', action='append', default=[])",
                "ap.add_argument('--raster-pages', default='')",
                "ap.add_argument('--raster-scale')",
                "args = ap.parse_args()",
                "snap = {",
                "  'schema_version': 1, 'kind': 'dom_snapshot',",
                "  'title': '来自外部脚本提取器',",
                "  'width_px': 1920, 'height_px': 1080,",
                "  'pages': [{",
                "    'role': 'cover', 'background': '#FFFFFF',",
                "    'text_blocks': [{",
                "      'text': '外部脚本 ' + str(args.raster_scale),",
                "      'rect': {'x': 100, 'y': 100, 'w': 800, 'h': 70},",
                "      'font_size_px': 32, 'color': '#111111'",
                "    }],",
                "  }],",
                "}",
                "Path(args.out).write_text(json.dumps(snap, ensure_ascii=False), encoding='utf-8')",
            ]
        )
        + "\n",
        encoding="utf-8",
    )
    script_out = convert_html_to_native(
        html_path, tmp_path / "out-script", extractor=script, raster_scale=2
    )
    text = _all_shape_text(Presentation(str(script_out.pptx_path)))
    assert "外部脚本 2" in text
    monkeypatch.setenv(
        "PPTFORGE_HTML_EXTRACTOR", f'"{sys.executable}" "{script}"'
    )
    env_out = convert_html_to_native(html_path, tmp_path / "out-env")
    assert "外部脚本 2" in _all_shape_text(Presentation(str(env_out.pptx_path)))
    monkeypatch.delenv("PPTFORGE_HTML_EXTRACTOR")
    standalone = extract_html_snapshot(html_path, extractor=script)
    assert standalone["title"] == "来自外部脚本提取器"
    assert standalone["pages"][0]["text_blocks"][0]["text"].startswith("外部脚本")


def test_extractor_errors_and_redaction(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    html_path = tmp_path / "deck.html"
    html_path.write_text("<html><body><div class='slide'>hi</div></body></html>", encoding="utf-8")
    with pytest.raises(HtmlToNativeError) as exc_info:
        convert_html_to_native(
            html_path, tmp_path / "o1", extractor=str(tmp_path / "missing_extractor.py")
        )
    assert exc_info.value.code == "extractor_not_found"

    def failing(_path: Path, _options: dict[str, Any]) -> dict[str, Any]:
        raise RuntimeError(f"boom at {tmp_path}/private.py")

    with pytest.raises(HtmlToNativeError) as exc_info:
        convert_html_to_native(html_path, tmp_path / "o2", extractor=failing)
    assert exc_info.value.code == "extractor_failed"
    assert str(tmp_path) not in str(exc_info.value)

    def wrong_type(_path: Path, _options: dict[str, Any]) -> list[Any]:
        return []

    with pytest.raises(HtmlToNativeError) as exc_info:
        convert_html_to_native(html_path, tmp_path / "o3", extractor=wrong_type)
    assert exc_info.value.code == "extractor_invalid_output"

    def invalid_snapshot(_path: Path, _options: dict[str, Any]) -> dict[str, Any]:
        return {
            "schema_version": 1,
            "kind": "dom_snapshot",
            "title": "缺尺寸",
            "pages": [],
        }

    with pytest.raises(HtmlToNativeError) as exc_info:
        convert_html_to_native(html_path, tmp_path / "o4", extractor=invalid_snapshot)
    assert exc_info.value.code == "invalid_snapshot"
    assert "提取器输出非法" in exc_info.value.message

    failing_script = tmp_path / "fail_extract.py"
    failing_script.write_text(
        "import sys\nprint('bad ' + sys.argv[0], file=sys.stderr)\nsys.exit(7)\n",
        encoding="utf-8",
    )
    with pytest.raises(HtmlToNativeError) as exc_info:
        convert_html_to_native(
            html_path, tmp_path / "o5", extractor=failing_script
        )
    assert exc_info.value.code == "extractor_failed"
    assert str(tmp_path) not in str(exc_info.value)
    monkeypatch.setenv("PPTFORGE_HTML_EXTRACTOR_PYTHON", str(tmp_path / "nope"))
    with pytest.raises(HtmlToNativeError) as exc_info:
        convert_html_to_native(html_path, tmp_path / "o6")
    assert exc_info.value.code in {"html_extraction_not_available", "extractor_failed"}


def _tiny_live_html() -> str:
    return """<!doctype html>
<html><head><meta charset="utf-8"><title>Live Fixture</title>
<style>
*{box-sizing:border-box;margin:0;padding:0}
.slide{position:relative;width:1920px;height:1080px;background:#F7F6F1;overflow:hidden}
.box{position:absolute;left:100px;top:200px;width:700px;height:400px;background:#1E2BFF;
     border:4px solid #0A0A0B;border-radius:20px;box-shadow:0 8px 20px rgba(0,0,0,.2)}
.title{position:absolute;left:120px;top:120px;font:700 64px/1.2 sans-serif;color:#0A0A0B}
.white{position:absolute;left:140px;top:260px;font:700 40px/1.3 sans-serif;color:#FFFFFF}
.illus{position:absolute;left:1100px;top:300px;width:260px;height:180px}
.illus svg{display:block;width:260px;height:180px}
.full{position:absolute;left:0;top:0;width:1920px;height:1080px}
.notes{display:none}
</style></head><body>
<div class="slide" data-notes="备注：live 测试证据与口径。">
  <div class="title">实时提取样例 &amp; 特殊字符</div>
  <div class="box"></div>
  <div class="white">白色正文 424 MB</div>
  <div class="illus"><svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 260 180">
    <rect x="10" y="10" width="240" height="160" fill="none" stroke="#0A0A0B" stroke-width="4"/>
    <circle cx="130" cy="90" r="50" fill="#FFB000"/>
  </svg></div>
  <div class="full"></div>
  <aside class="notes">隐藏备注</aside>
</div>
</body></html>
"""


def test_live_browser_extraction_optional_environment(tmp_path: Path) -> None:
    html_path = tmp_path / "live.html"
    html_path.write_text(_tiny_live_html(), encoding="utf-8")
    out_dir = tmp_path / "live-out"
    try:
        result = convert_html_to_native(
            html_path,
            out_dir,
            raster_selectors=[".illus svg"],
            raster_scale=2,
        )
    except HtmlToNativeError as exc:
        assert exc.code == "html_extraction_not_available"
        assert "Playwright" in exc.message or "Chrome" in exc.message
        assert "snapshot" in exc.message
        return
    assert result.report["source"]["kind"] == "html"
    assert result.report["text_editable"] is True
    assert result.report["canvas"]["mode"] == "standard"
    assert result.report["native_ratio"] >= 0.80
    layers = result.report["image_layers"]
    assert len(layers) == 1
    assert layers[0]["raster_scale"] == 2.0
    layer_path = out_dir / layers[0]["path"]
    assert layer_path.is_file()
    with Image.open(layer_path) as image:
        assert image.mode == "RGBA"
        assert image.width >= 500
        assert image.height >= 340
        alpha_min, alpha_max = image.getchannel("A").getextrema()
        assert alpha_min < 255 and alpha_max > 0
    prs = Presentation(str(result.pptx_path))
    all_text = _all_shape_text(prs)
    assert "实时提取样例 & 特殊字符" in all_text
    assert "白色正文 424 MB" in all_text
    assert "live 测试证据与口径" in _notes_texts(prs)[0]
    assert "隐藏备注" not in all_text
    # Full-page selector is rejected explicitly, never silently rasterized.
    with pytest.raises(HtmlToNativeError) as exc_info:
        convert_html_to_native(
            html_path,
            tmp_path / "live-full-out",
            raster_selectors=[".full"],
        )
    assert exc_info.value.code == "full_page_raster_forbidden"
    # Rasterizing an HTML text container is rejected (text must stay native).
    with pytest.raises(HtmlToNativeError) as exc_info:
        convert_html_to_native(
            html_path,
            tmp_path / "live-text-out",
            raster_selectors=[".title"],
        )
    assert exc_info.value.code == "raster_target_has_text"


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
    rc, out, err = _run_cli(
        capsys,
        [
            "design",
            "html-to-pptx",
            str(snapshot_path),
            "--out",
            str(tmp_path / "bad-scale"),
            "--raster-scale",
            "abc",
        ],
    )
    assert rc == 2
    assert err.startswith("错误：")
    assert out == ""
    rc, out, err = _run_cli(capsys, ["design", "html-to-pptx"])
    assert rc == 2
    assert err.startswith("错误：")
    assert out == ""



def test_canvas_contract_standard_wide_api_and_cli_smoke(
    tmp_path: Path, capsys: pytest.CaptureFixture[str]
) -> None:
    """标准/宽画布的字号换算口径与 CLI --canvas wide|standard 真实产物断言。"""
    snapshot = {
        "schema_version": 1,
        "kind": "dom_snapshot",
        "title": "画布口径",
        "width_px": 1920,
        "height_px": 1080,
        "pages": [
            {
                "role": "content",
                "background": "#FFFFFF",
                "text_blocks": [
                    {
                        "text": "阅读型正文 18px",
                        "rect": {"x": 88, "y": 100, "w": 700, "h": 34},
                        "font_size_px": 18,
                        "color": "#111111",
                    },
                    {
                        "text": "说明 23px",
                        "rect": {"x": 88, "y": 180, "w": 700, "h": 38},
                        "font_size_px": 23,
                        "color": "#111111",
                    },
                    {
                        "text": "投影型正文 26px",
                        "rect": {"x": 88, "y": 260, "w": 800, "h": 44},
                        "font_size_px": 26,
                        "color": "#111111",
                    },
                    {
                        "text": "数据 48px",
                        "rect": {"x": 88, "y": 360, "w": 700, "h": 80},
                        "font_size_px": 48,
                        "color": "#111111",
                        "bold": True,
                    },
                    {
                        "text": "页面大标题 94px",
                        "rect": {"x": 88, "y": 500, "w": 1500, "h": 130},
                        "font_size_px": 94,
                        "color": "#111111",
                        "bold": True,
                    },
                ],
            }
        ],
    }
    standard = snapshot_to_blueprint(snapshot, canvas="standard")
    wide = snapshot_to_blueprint(snapshot, canvas="wide")
    standard_sizes = [tb.font_size_pt for tb in standard.pages[0].text_blocks]
    wide_sizes = [tb.font_size_pt for tb in wide.pages[0].text_blocks]
    assert standard_sizes == pytest.approx([13.0, 13.0, 13.0, 24.0, 47.0], abs=0.02)
    assert wide_sizes == pytest.approx([13.5, 17.25, 19.5, 36.0, 70.5], abs=0.02)
    assert standard.width_in == pytest.approx(13.333)
    assert wide.width_in == 20.0 and wide.height_in == 11.25
    assert standard.pages[0].text_blocks[0].rect.x < wide.pages[0].text_blocks[0].rect.x
    assert standard.pages[0].text_blocks[3].rect.w < wide.pages[0].text_blocks[3].rect.w

    snapshot_path = _write_json(tmp_path / "canvas.snapshot.json", snapshot)
    standard_dir = tmp_path / "cli-standard"
    rc, out, err = _run_cli(
        capsys,
        [
            "design",
            "html-to-pptx",
            str(snapshot_path),
            "--out",
            str(standard_dir),
            "--canvas",
            "standard",
        ],
    )
    assert rc == 0 and err == "" and "HTML 转原生 PPTX 完成" in out
    standard_report = json.loads(
        (standard_dir / "conversion_report.json").read_text(encoding="utf-8")
    )
    assert standard_report["canvas"]["mode"] == "standard"
    assert standard_report["canvas"]["width_in"] == pytest.approx(13.333)
    standard_prs = Presentation(str(standard_dir / "deck.pptx"))
    assert standard_prs.slide_width == pytest.approx(13.333 * EMU_PER_INCH, abs=2000)
    assert standard_prs.slide_height == pytest.approx(7.5 * EMU_PER_INCH, abs=2000)
    standard_pptx_sizes = sorted(
        {
            round(run.font.size.pt, 2)
            for slide in standard_prs.slides
            for shape in slide.shapes
            if shape.has_text_frame
            for paragraph in shape.text_frame.paragraphs
            for run in paragraph.runs
            if run.text and run.font.size is not None
        }
    )
    assert standard_pptx_sizes == pytest.approx([13.0, 24.0, 47.0], abs=0.02)
    assert standard_report["font_policy"]["clamped_min_blocks"] == 3

    wide_pptx_path = tmp_path / "cli-wide.pptx"
    rc, out, err = _run_cli(
        capsys,
        [
            "design",
            "html-to-pptx",
            str(snapshot_path),
            "--out",
            str(wide_pptx_path),
            "--canvas",
            "wide",
        ],
    )
    assert rc == 0 and err == "" and "HTML 转原生 PPTX 完成" in out
    wide_prs = Presentation(str(wide_pptx_path))
    assert wide_prs.slide_width == pytest.approx(20.0 * EMU_PER_INCH, abs=2000)
    assert wide_prs.slide_height == pytest.approx(11.25 * EMU_PER_INCH, abs=2000)
    wide_pptx_sizes = sorted(
        {
            round(run.font.size.pt, 2)
            for slide in wide_prs.slides
            for shape in slide.shapes
            if shape.has_text_frame
            for paragraph in shape.text_frame.paragraphs
            for run in paragraph.runs
            if run.text and run.font.size is not None
        }
    )
    assert wide_pptx_sizes == pytest.approx([13.5, 17.25, 19.5, 36.0, 70.5], abs=0.02)
    default_dir = tmp_path / "cli-default"
    rc, out, err = _run_cli(
        capsys,
        [
            "design",
            "html-to-pptx",
            str(snapshot_path),
            "--out",
            str(default_dir),
        ],
    )
    assert rc == 0 and err == ""
    assert (default_dir / "deck.pptx").is_file()
    default_report = json.loads(
        (default_dir / "conversion_report.json").read_text(encoding="utf-8")
    )
    assert default_report["canvas"]["mode"] == "standard"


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


def test_extractor_path_with_spaces_and_unicode(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    html_path = tmp_path / "deck.html"
    html_path.write_text("<html><body><div class='slide'>hi</div></body></html>", encoding="utf-8")
    marker = "带空格路径提取成功"
    spaced = tmp_path / "目录 with space" / "提取 脚本.py"
    spaced.parent.mkdir(parents=True, exist_ok=True)
    spaced.write_text(
        "\n".join(
            [
                "import argparse, json",
                "from pathlib import Path",
                "ap = argparse.ArgumentParser()",
                "ap.add_argument('--out', required=True)",
                "args, _unknown = ap.parse_known_args()",
                "snap = {",
                "  'schema_version': 1, 'kind': 'dom_snapshot',",
                "  'title': 'spaced extractor', 'width_px': 1920, 'height_px': 1080,",
                "  'pages': [{",
                "    'role': 'cover', 'background': '#FFFFFF',",
                "    'text_blocks': [{",
                f"      'text': {marker!r},",
                "      'rect': {'x': 100, 'y': 100, 'w': 900, 'h': 80},",
                "      'font_size_px': 32, 'color': '#111111'",
                "    }],",
                "  }],",
                "}",
                "Path(args.out).write_text(json.dumps(snap, ensure_ascii=False), encoding='utf-8')",
            ]
        )
        + "\n",
        encoding="utf-8",
    )
    runs = [
        ("path-obj", spaced),
        ("path-str", str(spaced)),
    ]
    for label, extractor in runs:
        result = convert_html_to_native(
            html_path, tmp_path / f"out-{label}", extractor=extractor
        )
        assert marker in _all_shape_text(Presentation(str(result.pptx_path)))
    monkeypatch.setenv("PPTFORGE_HTML_EXTRACTOR", str(spaced))
    env_out = convert_html_to_native(html_path, tmp_path / "out-env")
    assert marker in _all_shape_text(Presentation(str(env_out.pptx_path)))
    monkeypatch.setenv(
        "PPTFORGE_HTML_EXTRACTOR", f'"{sys.executable}" "{spaced}"'
    )
    quoted_out = convert_html_to_native(html_path, tmp_path / "out-quoted")
    assert marker in _all_shape_text(Presentation(str(quoted_out.pptx_path)))
    monkeypatch.delenv("PPTFORGE_HTML_EXTRACTOR", raising=False)
    exec_tool = tmp_path / "bin dir" / "run tool"
    exec_tool.parent.mkdir(parents=True, exist_ok=True)
    exec_tool.write_text("#!/bin/sh\nexit 0\n", encoding="utf-8")
    os.chmod(exec_tool, 0o755)
    assert html_native._resolve_extractor_command(exec_tool) == [str(exec_tool)]
    assert html_native._resolve_extractor_command(str(exec_tool)) == [str(exec_tool)]
    plain = tmp_path / "bin dir" / "not executable"
    plain.write_text("x", encoding="utf-8")
    with pytest.raises(HtmlToNativeError) as exc_info:
        html_native._resolve_extractor_command(plain)
    assert exc_info.value.code == "invalid_extractor"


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

def test_security_sanitizer_browser_args_and_opt_in_report(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    monkeypatch.delenv(NO_SANDBOX_OPT_IN_ENV, raising=False)
    monkeypatch.delenv("PPTFORGE_HTML_EXTRACTOR", raising=False)
    assert _allow_no_sandbox() is False
    assert "--no-sandbox" not in _builtin_browser_args(False)
    assert "--no-sandbox" in _builtin_browser_args(True)
    security, warnings = _security_report("html", None)
    assert security["input_trust"] == "untrusted_html"
    assert security["extractor"] == "builtin"
    assert security["chromium_sandbox"] is True
    assert security["no_sandbox_opt_in"] is False
    assert security["isolated_profile"] is True
    assert security["untrusted_javascript"] == "disabled"
    assert security["raster_html_sanitized"] is True
    assert "data/about" in security["network_policy"]
    assert "file restricted" in security["network_policy"]
    assert warnings == []
    monkeypatch.setenv(NO_SANDBOX_OPT_IN_ENV, "1")
    assert _allow_no_sandbox() is True
    opt_security, opt_warnings = _security_report("html", None)
    assert opt_security["chromium_sandbox"] is False
    assert opt_security["no_sandbox_opt_in"] is True
    assert any(
        NO_SANDBOX_OPT_IN_ENV in warning and "沙箱" in warning
        for warning in opt_warnings
    )
    injected_security, injected_warnings = _security_report("html", "python3 custom.py")
    assert injected_security["extractor"] == "injected_external"
    assert injected_security["chromium_sandbox"] is None
    assert injected_warnings == []
    offline_security, offline_warnings = _security_report("snapshot", None)
    assert offline_security["input_trust"] == "structured_offline"
    assert offline_warnings == []
    dirty = (
        '<div onclick="evil()" style="color:red">'
        "<script>alert(1)</script>"
        '<a href="javascript:alert(2)">x</a>'
        '<iframe src="x"></iframe>'
        '<base href="file:///outside/">'
        '<meta http-equiv="refresh" content="0;url=file:///outside/x">'
        '<link rel="stylesheet" href="file:///outside/x.css">'
        '<svg viewBox="0 0 10 10" onload="x">'
        '<linearGradient id="g"></linearGradient><circle r="2"/></svg></div>'
    )
    clean = _sanitize_active_markup(dirty)
    lowered = clean.lower()
    assert "script" not in lowered
    assert "onclick" not in lowered and "onload" not in lowered
    assert "javascript:" not in lowered and "iframe" not in lowered
    assert "<base" not in lowered and "<meta" not in lowered and "<link" not in lowered
    assert 'viewBox="0 0 10 10"' in clean
    assert "<linearGradient" in clean and "</linearGradient>" in clean
    assert "<circle" in clean
    script = _builtin_extractor_script()
    assert "def _sanitize_active_markup" in script
    assert "java_script_enabled" in script
    assert "apply_network_block" in script
    assert "launch_config = _builtin_launch_config(args.allow_no_sandbox)" in script
    assert "def _builtin_launch_config" in script
    assert "def _builtin_browser_args" in script
    assert '"chromium_sandbox": launch_config["chromium_sandbox"]' in script
    assert 'launch_args = ["--force-color-profile=srgb"' not in script
    assert '"--no-sandbox",\n        "--force-color-profile' not in script
    assert "context.browser" not in script
    assert "无法获取浏览器实例" not in script
    assert "get_raster_browser" in script and "p.chromium.launch" in script
    assert "file_url_allowed" in script
    assert ".pptforge-raster-root > svg:first-child" in script
    assert "svg{display:block;width:" not in script
    for allow in (False, True):
        config = _builtin_launch_config(allow)
        assert config["chromium_sandbox"] is (not allow)
        assert ("--no-sandbox" in config["args"]) is allow
    # Report integration records the built-in opt-in warning even without a browser.
    html_path = tmp_path / "deck.html"
    html_path.write_text("<html><body><div class='slide'>x</div></body></html>", encoding="utf-8")
    snapshot = {
        "schema_version": 1,
        "title": "opt-in",
        "width_px": 1920,
        "height_px": 1080,
        "pages": [
            {
                "role": "cover",
                "background": "#FFFFFF",
                "text_blocks": [
                    {
                        "text": "安全文本",
                        "rect": {"x": 100, "y": 100, "w": 600, "h": 60},
                        "font_size_px": 32,
                        "color": "#111111",
                    }
                ],
            }
        ],
    }
    with monkeypatch.context() as patch:
        patch.setattr(
            html_native,
            "_extract_snapshot_with_workspace",
            lambda *_args, **_kwargs: copy.deepcopy(snapshot),
        )
        result = convert_html_to_native(html_path, tmp_path / "opt-in-report")
    assert result.report["security"]["extractor"] == "builtin"
    assert result.report["security"]["chromium_sandbox"] is False
    assert result.report["security"]["no_sandbox_opt_in"] is True
    assert any(
        NO_SANDBOX_OPT_IN_ENV in warning for warning in result.report["warnings"]
    )


def test_live_security_scripts_disabled_network_blocked_sandbox_default(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    hits: list[str] = []

    class Handler(BaseHTTPRequestHandler):
        def do_GET(self) -> None:
            hits.append(self.path)
            self.send_response(200)
            self.end_headers()
            self.wfile.write(b"ok")

        def log_message(self, format: str, *args: Any) -> None:
            return

    server = ThreadingHTTPServer(("127.0.0.1", 0), Handler)
    port = server.server_address[1]
    thread = threading.Thread(target=server.serve_forever, daemon=True)
    thread.start()
    monkeypatch.delenv(NO_SANDBOX_OPT_IN_ENV, raising=False)
    try:
        html = f"""<!doctype html>
<html><head><meta charset="utf-8"><title>Safe Title</title>
<link rel="stylesheet" href="http://127.0.0.1:{port}/blocked.css">
<style>
*{{box-sizing:border-box;margin:0;padding:0}}
.slide{{position:relative;width:1920px;height:1080px;background:#F7F6F1;overflow:hidden}}
.title{{position:absolute;left:100px;top:80px;font:700 64px/1.2 sans-serif;color:#0A0A0B}}
.sub{{position:absolute;left:100px;top:180px;font:400 32px/1.3 sans-serif;color:#222}}
.box{{position:absolute;left:100px;top:280px;width:700px;height:300px;background:#1E2BFF;
     border:4px solid #0A0A0B;border-radius:20px}}
.rule{{position:absolute;left:100px;top:640px;width:700px;height:6px;background:#0A0A0B}}
.illus{{position:absolute;left:1100px;top:300px;width:260px;height:180px}}
.illus svg{{display:block;width:260px;height:180px}}
</style></head><body onload="document.title='PWNED'">
<div class="slide" data-notes="安全备注" onclick="document.title='PWNED'">
  <div class="title">Safe Title</div>
  <div class="sub">安全正文 424 MB</div>
  <div class="box"></div>
  <div class="rule"></div>
  <img src="http://127.0.0.1:{port}/blocked.png"
       style="position:absolute;left:0;top:0;width:2px;height:2px" alt="x">
  <div class="illus"><svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 260 180">
    <script>document.title='PWNED'</script>
    <rect x="10" y="10" width="240" height="160" fill="none" stroke="#0A0A0B"
          stroke-width="4" onload="document.title='PWNED'"/>
    <circle cx="130" cy="90" r="50" fill="#FFB000"/>
  </svg></div>
  <script>
    document.title = 'PWNED';
    document.querySelector('.title').textContent = 'SCRIPT_RAN';
    fetch('http://127.0.0.1:{port}/fetch');
  </script>
</div>
</body></html>
"""
        html_path = tmp_path / "untrusted.html"
        html_path.write_text(html, encoding="utf-8")
        out = tmp_path / "safe-out"
        try:
            result = convert_html_to_native(
                html_path, out, raster_selectors=[".illus svg"], raster_scale=2
            )
        except HtmlToNativeError as exc:
            assert exc.code == "html_extraction_not_available"
            assert "snapshot" in exc.message
            return
        assert hits == []
        blueprint = json.loads((out / "blueprint.json").read_text(encoding="utf-8"))
        assert blueprint["title"] == "Safe Title"
        prs = Presentation(str(result.pptx_path))
        visible = _all_shape_text(prs)
        assert "Safe Title" in visible
        assert "安全正文 424 MB" in visible
        assert "SCRIPT_RAN" not in visible and "PWNED" not in visible
        assert _notes_texts(prs)[0] == "安全备注"
        security = result.report["security"]
        assert security["extractor"] == "builtin"
        assert security["chromium_sandbox"] is True
        assert security["no_sandbox_opt_in"] is False
        assert security["untrusted_javascript"] == "disabled"
        assert "data/about" in security["network_policy"]
        assert "file restricted" in security["network_policy"]
        assert security["raster_html_sanitized"] is True
        assert not any(
            NO_SANDBOX_OPT_IN_ENV in warning for warning in result.report["warnings"]
        )
        assert result.report["image_layers"]
        assert (out / result.report["image_layers"][0]["path"]).is_file()
        monkeypatch.setenv(NO_SANDBOX_OPT_IN_ENV, "1")
        opt_in = tmp_path / "opt-in-live"
        opt_result = convert_html_to_native(
            html_path, opt_in, raster_selectors=[".illus svg"], raster_scale=2
        )
        assert hits == []
        assert opt_result.report["security"]["chromium_sandbox"] is False
        assert opt_result.report["security"]["no_sandbox_opt_in"] is True
        assert any(
            NO_SANDBOX_OPT_IN_ENV in warning
            for warning in opt_result.report["warnings"]
        )
    finally:
        server.shutdown()
        server.server_close()
        thread.join(timeout=5)



def test_live_notes_contract_visible_notes_and_rich_runs(tmp_path: Path) -> None:
    html_path = tmp_path / "rich_live.html"
    html_path.write_text(
        """<!doctype html><html><head><meta charset="utf-8"><title>Rich Live</title>
<style>
*{box-sizing:border-box;margin:0;padding:0}
.slide{position:relative;width:1920px;height:1080px;background:#F7F6F1;overflow:hidden}
.mix{position:absolute;left:100px;top:100px;width:1400px;height:120px;
     font:700 64px/1.2 "IBM Plex Mono",monospace;letter-spacing:2px;color:#0A0A0B}
.mix em{font-style:italic;font-family:"Newsreader",serif;color:#B22222;font-size:44px}
.note{margin:8px 0 0 12px;font:italic 30px/1.2 "Newsreader",serif;color:#444}
.box{position:absolute;left:100px;top:300px;width:600px;height:240px;background:#1E2BFF;
     border-radius:16px}
.pageno{position:absolute;right:100px;bottom:60px;font:700 34px/1 "IBM Plex Mono",monospace;
        color:#0A0A0B}
.pageno small{font-size:18px;font-weight:400}
.notes{position:absolute;left:100px;top:650px;width:900px;height:80px;background:#FFE9A8;
       font:400 32px/1.2 sans-serif;color:#0A0A0B}
aside.notes{display:none}
</style></head><body>
<div class="slide" data-notes="真实备注 data-notes">
 <div class="mix">Code <em>italic</em> tail</div>
 <div class="note">可见说明文字</div>
 <div class="box"></div>
 <div class="pageno">04<small>/ 14</small></div>
 <div class="notes">可见 notes 注释区正文</div>
 <aside class="notes">aside 演讲者备注</aside>
</div></body></html>
""",
        encoding="utf-8",
    )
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
    out = tmp_path / "rich-live-out"
    try:
        result = convert_html_to_native(html_path, out, policy=policy)
    except HtmlToNativeError as exc:
        assert exc.code == "html_extraction_not_available"
        assert "snapshot" in exc.message
        return
    prs = Presentation(str(result.pptx_path))
    visible = _all_shape_text(prs)
    assert "可见 notes 注释区正文" in visible
    assert "真实备注 data-notes" not in visible
    assert "aside 演讲者备注" not in visible
    assert "04/ 14" in visible and "04\n" not in visible
    notes = _notes_texts(prs)[0]
    assert "真实备注 data-notes" in notes
    assert "aside 演讲者备注" in notes
    assert "可见 notes 注释区正文" not in notes
    stats = result.report["font_policy"]
    assert stats["input_run_blocks"] >= 2
    assert stats["input_run_segments"] >= 5
    assert stats["italic_runs"] >= 2
    assert stats["letter_spacing_runs"] >= 1
    if rich_policy:
        assert stats["rich_text_supported"] is True
        assert set(stats["font_families_output"]) >= {
            "IBM Plex Mono",
            "Newsreader",
        }
        _assert_pptx_rich_runs(result.pptx_path, note_text="可见说明文字")
    else:
        assert stats["rich_text_supported"] is False
        assert stats["font_families_output"] == ["Microsoft YaHei"]
        _check_fonts_all_yahei(prs)



def test_live_layout_small_page_number_flex_year_pair_and_no_wrap(
    tmp_path: Path,
) -> None:
    html_path = tmp_path / "layout_live.html"
    html_path.write_text(
        """<!doctype html><html><head><meta charset="utf-8"><title>Layout Live</title>
<style>
*{box-sizing:border-box;margin:0;padding:0}
.slide{position:relative;width:1920px;height:1080px;background:#F7F6F1;overflow:hidden}
.rule{position:absolute;left:88px;top:244px;width:1744px;height:4px;background:#1E2BFF}
.label{position:absolute;left:210.8px;top:45.5px;font:700 19px/1 "Archivo",sans-serif;
       letter-spacing:1.9px;color:#1E2BFF}
.title{position:absolute;left:88px;top:76px;width:1800px;font:900 90px/1 "Archivo",sans-serif;
       color:#0A0A0B;white-space:nowrap}
.pageno{position:absolute;right:88px;top:32px;font:900 48px/1 "Archivo",sans-serif;
        letter-spacing:-1.92px;color:#0A0A0B}
.pageno small{font-size:18px;font-weight:600;letter-spacing:1.44px;color:#6B6B64}
.yr{position:absolute;top:285px;display:flex;align-items:baseline;gap:8px;
    font:900 72px/0.9 "Archivo",sans-serif;letter-spacing:-3.24px;color:#0A0A0B}
.yr .q{font:900 40px/1 "Archivo",sans-serif;letter-spacing:-0.8px;color:#1E2BFF}
.y1{left:88px}.y2{left:399.7px}
.stage{position:absolute;top:390px;font:900 44px/1 "Archivo",sans-serif;color:#0A0A0B}
.s1{left:88px}.s2{left:399.7px}
.body{position:absolute;left:88px;top:470px;font:400 30px/1.3 "Source Han Sans CN",sans-serif;
      color:#222222}
</style></head><body>
<div class="slide" data-notes="布局回归备注">
  <div class="rule"></div>
  <div class="label">ARCHITECTURE OVERVIEW</div>
  <div class="title">通用路线图标题布局回归测试</div>
  <div class="pageno">03<small>/ 14</small></div>
  <div class="yr y1">2027<span class="q">Q1</span></div>
  <div class="yr y2">2027<span class="q">Q2</span></div>
  <div class="stage s1">阶段一</div>
  <div class="stage s2">阶段二</div>
  <div class="body">正文示例用于验证原生文本与布局稳定性。</div>
</div></body></html>
""",
        encoding="utf-8",
    )
    policy = _layout_regression_policy()
    out = tmp_path / "layout-live-out"
    try:
        result = convert_html_to_native(
            html_path, out, canvas="wide", policy=policy
        )
    except HtmlToNativeError as exc:
        assert exc.code == "html_extraction_not_available"
        assert "snapshot" in exc.message
        return
    blueprint = json.loads((out / "blueprint.json").read_text(encoding="utf-8"))
    blocks = blueprint["pages"][0]["text_blocks"]
    texts = [block["text"] for block in blocks]
    assert "03/ 14" in texts
    assert all("03/\n" not in text for text in texts)
    assert "ARCHITECTURE OVERVIEW" in texts
    year_blocks = [block for block in blocks if block["text"] == "2027"]
    q_blocks = [block for block in blocks if block["text"] in {"Q1", "Q2"}]
    assert len(year_blocks) == 2 and len(q_blocks) == 2
    for block in year_blocks:
        assert block["font_size_pt"] == pytest.approx(54.0, abs=0.01)
        assert block["rect"]["y"] >= 244 / 96.0
    for block in q_blocks:
        assert block["font_size_pt"] == pytest.approx(30.0, abs=0.01)
    assert abs(year_blocks[0]["rect"]["y"] - year_blocks[1]["rect"]["y"]) < 0.02
    assert abs(q_blocks[0]["rect"]["y"] - q_blocks[1]["rect"]["y"]) < 0.02
    assert result.report["font_policy"]["shrunk_for_overlap_blocks"] == 0
    assert result.report["gates"]["static_ok"] is True
    assert result.report["gates"]["editability_ok"] is True
    if _rich_policy_available():
        pageno = next(block for block in blocks if block["text"] == "03/ 14")
        assert pageno["font_family"] == "Archivo"
        assert pageno.get("runs")
        label = next(
            block for block in blocks if block["text"] == "ARCHITECTURE OVERVIEW"
        )
        assert label["font_family"] == "Archivo"


def test_font_kind_and_run_schema_strictness(tmp_path: Path) -> None:
    assert html_native._font_kind("sans-serif") == "sans"
    assert html_native._font_kind("Arial") == "sans"
    assert html_native._font_kind("Helvetica Neue") == "sans"
    assert html_native._font_kind("Source Han Sans CN") == "sans"
    assert html_native._font_kind("serif") == "serif"
    assert html_native._font_kind("Newsreader") == "serif"
    assert html_native._font_kind("IBM Plex Mono") == "mono"
    script = _builtin_extractor_script()
    assert "font_weight: +seg.st.weight" not in script
    legacy_snapshot = {
        "schema_version": 1,
        "title": "legacy run weight",
        "width_px": 1920,
        "height_px": 1080,
        "pages": [
            {
                "role": "content",
                "background": "#FFFFFF",
                "text_blocks": [
                    {
                        "text": "Legacy",
                        "rect": {"x": 100, "y": 100, "w": 600, "h": 80},
                        "font_size_px": 32,
                        "color": "#111111",
                        "runs": [
                            {
                                "text": "Legacy",
                                "color": "#111111",
                                "font_family": "IBM Plex Mono",
                                "font_size_px": 32,
                                "font_weight": 700,
                            }
                        ],
                    }
                ],
            }
        ],
    }
    blueprint = snapshot_to_blueprint(legacy_snapshot)
    data = blueprint.to_dict()
    assert "font_weight" not in json.dumps(data)
    if _RICH_TEXT_SUPPORTED:
        blocks = blueprint.pages[0].text_blocks
        run = blocks[0].runs[0]
        assert run.bold is True
        assert "font_weight" not in data["pages"][0]["text_blocks"][0]["runs"][0]


def test_builtin_launch_config_matches_security_contract(
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    monkeypatch.delenv(NO_SANDBOX_OPT_IN_ENV, raising=False)
    monkeypatch.delenv("PPTFORGE_HTML_EXTRACTOR", raising=False)
    default = _builtin_launch_config(False)
    security, warnings = _security_report("html", None)
    assert default["chromium_sandbox"] is security["chromium_sandbox"] is True
    assert "--no-sandbox" not in default["args"]
    assert warnings == []
    monkeypatch.setenv(NO_SANDBOX_OPT_IN_ENV, "1")
    opt_in = _builtin_launch_config(True)
    opt_security, opt_warnings = _security_report("html", None)
    assert opt_in["chromium_sandbox"] is opt_security["chromium_sandbox"] is False
    assert "--no-sandbox" in opt_in["args"]
    assert any(NO_SANDBOX_OPT_IN_ENV in warning for warning in opt_warnings)
    script = _builtin_extractor_script()
    assert "launch_config = _builtin_launch_config(args.allow_no_sandbox)" in script
    assert '"chromium_sandbox": launch_config["chromium_sandbox"]' in script
    assert "def _builtin_launch_config" in script
    assert "chromium_sandbox" in script
    assert "context.browser" not in script
    assert "file_url_allowed(url, roots)" in script
    assert "pptforge-raster-root > svg:first-child" in script

def test_builtin_notes_contract_selectors_and_run_markers() -> None:
    script = _builtin_extractor_script()
    assert 'aside.notes, [data-role="notes"]' in script
    assert "aside.notes, .notes" not in script
    assert "isNotes" in script and "data-notes" in script
    assert "styleKey" in script and "letterSpacing" in script and "block.runs" in script


def _layout_regression_policy() -> dict[str, Any] | None:
    if not _rich_policy_available():
        return None
    return {
        "allowed_font_families": [
            "Archivo",
            "IBM Plex Mono",
            "Newsreader",
            "Microsoft YaHei",
        ],
        "font_size_mode": "reading",
        "reading_min_font_pt": 9.0,
        "require_notes": True,
    }


def test_run_width_respects_letter_spacing_small_runs_and_multiline(
    tmp_path: Path,
) -> None:
    base_label = {
        "text": "ARCHITECTURE OVERVIEW",
        "rect": {"x": 210.8, "y": 45.5, "w": 250, "h": 21},
        "font_size_px": 19,
        "color": "#1E2BFF",
        "bold": True,
        "font_family": "Archivo",
    }
    spaced_label = {
        **base_label,
        "letter_spacing_px": 4.0,
    }
    snapshot = {
        "schema_version": 1,
        "title": "run 宽度回归",
        "width_px": 1920,
        "height_px": 1080,
        "pages": [
            {
                "role": "content",
                "background": "#F7F6F1",
                "text_blocks": [
                    {
                        "text": "02/ 14",
                        "rect": {"x": 1729.06, "y": 32, "w": 102.94, "h": 52},
                        "font_size_px": 48,
                        "color": "#0A0A0B",
                        "bold": True,
                        "font_family": "Archivo",
                        "letter_spacing_px": -1.92,
                        "valign": "middle",
                        "runs": [
                            {
                                "text": "02",
                                "bold": True,
                                "italic": False,
                                "color": "#0A0A0B",
                                "font_size_px": 48,
                                "font_family": "Archivo",
                                "letter_spacing_px": -1.92,
                            },
                            {
                                "text": "/ 14",
                                "bold": True,
                                "italic": False,
                                "color": "#6B6B64",
                                "font_size_px": 18,
                                "font_family": "Archivo",
                                "letter_spacing_px": 1.44,
                            },
                        ],
                    },
                    {
                        "text": "02 CONTENTS",
                        "rect": {"x": 1648, "y": 32, "w": 158.6, "h": 52},
                        "font_size_px": 34,
                        "color": "#181511",
                        "font_family": "Newsreader",
                        "italic": True,
                        "valign": "middle",
                        "runs": [
                            {
                                "text": "02 ",
                                "italic": True,
                                "color": "#181511",
                                "font_size_px": 34,
                                "font_family": "Newsreader",
                            },
                            {
                                "text": "CONTENTS",
                                "italic": False,
                                "color": "#746858",
                                "font_size_px": 18,
                                "font_family": "IBM Plex Mono",
                                "letter_spacing_px": 1.62,
                            },
                        ],
                    },
                    {**base_label, "rect": {"x": 210.8, "y": 145.5, "w": 250, "h": 21}},
                    {
                        **spaced_label,
                        "rect": {"x": 210.8, "y": 205.5, "w": 250, "h": 21},
                    },
                    {
                        "text": "多行混排容器\nSecond line with trailing words",
                        "rect": {"x": 210.8, "y": 300, "w": 420, "h": 60},
                        "font_size_px": 28,
                        "color": "#111111",
                        "font_family": "IBM Plex Mono",
                        "letter_spacing_px": 1.2,
                    },
                ],
            }
        ],
    }
    blueprint = snapshot_to_blueprint(
        snapshot, canvas="wide", allowed_font_families=None
    )
    blocks = blueprint.pages[0].text_blocks
    assert blocks[0].text == "02/ 14"
    assert "\n" not in blocks[0].text
    assert blocks[1].text == "02 CONTENTS"
    assert "\n" not in blocks[1].text
    assert blocks[2].text == "ARCHITECTURE OVERVIEW"
    assert "\n" not in blocks[2].text
    assert blocks[4].text == "多行混排容器\nSecond line with trailing words"
    assert len(blocks[4].text.split("\n")) == 2
    assert blocks[4].rect.h >= 2 * blocks[4].font_size_pt * 1.28 / 72.0 - 1e-3
    narrow_block = blocks[2]
    spaced_block = blocks[3]
    assert spaced_block.text == "ARCHITECTURE OVERVIEW"
    assert spaced_block.rect.w > narrow_block.rect.w + 0.5
    policy = _layout_regression_policy()
    result = convert_html_to_native(
        snapshot, tmp_path / "run-width-out", canvas="wide", policy=policy
    )
    assert result.report["gates"]["static_ok"] is True
    assert result.report["gates"]["editability_ok"] is True
    prs = Presentation(str(result.pptx_path))
    all_text = _all_shape_text(prs)
    assert "02/ 14" in all_text
    assert "02 CONTENTS" in all_text
    assert "02\n" not in all_text
    assert "02/\n" not in all_text


def test_flex_year_pair_and_title_not_displaced(tmp_path: Path) -> None:
    base = {
        "schema_version": 1,
        "title": "flex 配对回归",
        "width_px": 1920,
        "height_px": 1080,
        "pages": [
            {
                "role": "content",
                "background": "#F7F6F1",
                "shapes": [
                    {
                        "rect": {"x": 88, "y": 244, "w": 1744, "h": 4},
                        "fill": "#1E2BFF",
                    }
                ],
                "text_blocks": [
                    {
                        "text": "13/ 14",
                        "rect": {"x": 1729.06, "y": 32, "w": 102.94, "h": 52},
                        "font_size_px": 48,
                        "color": "#0A0A0B",
                        "bold": True,
                        "font_family": "Archivo",
                        "letter_spacing_px": -1.92,
                        "valign": "middle",
                        "runs": [
                            {
                                "text": "13",
                                "bold": True,
                                "color": "#0A0A0B",
                                "font_size_px": 48,
                                "font_family": "Archivo",
                                "letter_spacing_px": -1.92,
                            },
                            {
                                "text": "/ 14",
                                "bold": True,
                                "color": "#6B6B64",
                                "font_size_px": 18,
                                "font_family": "Archivo",
                                "letter_spacing_px": 1.44,
                            },
                        ],
                    },
                    {
                        "text": "通用路线图标题布局回归测试",
                        "rect": {"x": 88, "y": 76, "w": 1800, "h": 130},
                        "font_size_px": 90,
                        "color": "#0A0A0B",
                        "bold": True,
                        "font_family": "Archivo",
                        "valign": "middle",
                    },
                    {
                        "text": "2027",
                        "rect": {"x": 88, "y": 259, "w": 179.1, "h": 78},
                        "font_size_px": 72,
                        "color": "#0A0A0B",
                        "bold": True,
                        "font_family": "Archivo",
                        "letter_spacing_px": -3.24,
                        "valign": "middle",
                    },
                    {
                        "text": "Q1",
                        "rect": {"x": 275.1, "y": 287, "w": 58.4, "h": 43},
                        "font_size_px": 40,
                        "color": "#1E2BFF",
                        "bold": True,
                        "font_family": "Archivo",
                        "letter_spacing_px": -0.8,
                        "valign": "middle",
                    },
                    {
                        "text": "2027",
                        "rect": {"x": 399.7, "y": 259, "w": 179.1, "h": 78},
                        "font_size_px": 72,
                        "color": "#0A0A0B",
                        "bold": True,
                        "font_family": "Archivo",
                        "letter_spacing_px": -3.24,
                        "valign": "middle",
                    },
                    {
                        "text": "Q2",
                        "rect": {"x": 586.7, "y": 287, "w": 58.4, "h": 43},
                        "font_size_px": 40,
                        "color": "#1E2BFF",
                        "bold": True,
                        "font_family": "Archivo",
                        "letter_spacing_px": -0.8,
                        "valign": "middle",
                    },
                    {
                        "text": "阶段一",
                        "rect": {"x": 88, "y": 340.8, "w": 133.3, "h": 64},
                        "font_size_px": 44,
                        "color": "#0A0A0B",
                        "bold": True,
                        "font_family": "Archivo",
                        "valign": "middle",
                    },
                    {
                        "text": "阶段二",
                        "rect": {"x": 399.7, "y": 340.8, "w": 133.3, "h": 64},
                        "font_size_px": 44,
                        "color": "#0A0A0B",
                        "bold": True,
                        "font_family": "Archivo",
                        "valign": "middle",
                    },
                ],
            }
        ],
    }
    policy = _layout_regression_policy()
    result = convert_html_to_native(
        base, tmp_path / "flex-out", canvas="wide", policy=policy
    )
    blueprint = result.blueprint
    blocks = blueprint.pages[0].text_blocks
    by_ref = {block.source_ref: block for block in blocks}
    pageno = by_ref["p01.text[0]"]
    title = by_ref["p01.text[1]"]
    years = [by_ref["p01.text[2]"], by_ref["p01.text[4]"]]
    quarters = [by_ref["p01.text[3]"], by_ref["p01.text[5]"]]
    assert pageno.text == "13/ 14" and "\n" not in pageno.text
    assert title.font_size_pt == pytest.approx(67.5, abs=0.01)
    title_bottom = title.rect.y + title.rect.h
    line_y = 244 / 96.0
    assert title_bottom <= line_y + 1e-3
    for year in years:
        assert year.font_size_pt == pytest.approx(54.0, abs=0.01)
        assert year.rect.y >= line_y
    for quarter in quarters:
        assert quarter.font_size_pt == pytest.approx(30.0, abs=0.01)
    assert abs(years[0].rect.y - years[1].rect.y) < 0.02
    assert abs(quarters[0].rect.y - quarters[1].rect.y) < 0.02
    assert quarters[0].rect.x == pytest.approx(275.1 / 96.0 - 0.02, abs=0.05)
    assert quarters[1].rect.x == pytest.approx(586.7 / 96.0 - 0.02, abs=0.05)
    stage1 = by_ref["p01.text[6]"]
    stage2 = by_ref["p01.text[7]"]
    assert abs(stage1.rect.y - stage2.rect.y) < 0.02
    assert result.report["font_policy"]["shrunk_for_overlap_blocks"] == 0
    assert result.report["gates"]["static_ok"] is True
    assert result.report["gates"]["editability_ok"] is True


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



def test_html_missing_tooling_uses_compat_error_code(
    tmp_path: Path,
    monkeypatch: pytest.MonkeyPatch,
    capsys: pytest.CaptureFixture[str],
) -> None:
    html_path = tmp_path / "deck.html"
    html_path.write_text(
        "<html><body><div class='slide'>compat</div></body></html>",
        encoding="utf-8",
    )
    monkeypatch.delenv("PPTFORGE_HTML_EXTRACTOR", raising=False)
    monkeypatch.setenv(
        "PPTFORGE_HTML_EXTRACTOR_PYTHON", str(tmp_path / "missing-python")
    )
    out = tmp_path / "compat-out"
    with pytest.raises(HtmlToNativeError) as exc_info:
        convert_html_to_native(html_path, out)
    assert exc_info.value.code == "html_extraction_not_available"
    assert "AESTH-005b" in exc_info.value.message
    assert "snapshot" in exc_info.value.message
    assert not out.exists()
    with pytest.raises(HtmlToNativeError) as exc_info:
        convert_html_to_native(
            "<html><body><div class='slide'>compat</div></body></html>",
            tmp_path / "compat-text-out",
        )
    assert exc_info.value.code == "html_extraction_not_available"
    assert not (tmp_path / "compat-text-out").exists()
    cli_out = tmp_path / "compat-cli-out"
    rc, stdout, stderr = _run_cli(
        capsys,
        ["design", "html-to-pptx", str(html_path), "--out", str(cli_out)],
    )
    assert rc == 2
    assert stdout == ""
    assert stderr.startswith("错误：")
    assert "AESTH-005b" in stderr
    assert "html_extraction_not_available" in stderr
    assert not cli_out.exists()



def _count_magenta_pixels(image: Image.Image) -> int:
    data = image.tobytes()
    count = 0
    for offset in range(0, len(data), 4):
        red, green, blue, alpha = data[offset : offset + 4]
        if alpha > 0 and red > 200 and green < 80 and blue > 200:
            count += 1
    return count

def test_live_file_url_restriction_inline_text_and_nested_svg(
    tmp_path: Path,
) -> None:
    html_parent = tmp_path / "doc"
    html_parent.mkdir(parents=True, exist_ok=True)
    outside = tmp_path / "outside"
    outside.mkdir(parents=True, exist_ok=True)
    _make_png(outside / "secret.png", size=(32, 32))
    Image.new("RGB", (32, 32), (255, 0, 255)).save(
        outside / "secret.png", format="PNG"
    )
    (outside / "secret.css").write_text(
        ".title { color: #FF00FF !important; }", encoding="utf-8"
    )
    secret_uri = (outside / "secret.png").as_uri()
    secret_css_uri = (outside / "secret.css").as_uri()
    html_path = html_parent / "deck.html"
    html_path.write_text(
        f"""<!doctype html><html><head><meta charset="utf-8"><title>Root Test</title>
<base href="{outside.as_uri()}/">
<link rel="stylesheet" href="{secret_css_uri}">
<link rel="stylesheet" href="secret.css">
<style>
*{{box-sizing:border-box;margin:0;padding:0}}
.slide{{position:relative;width:1920px;height:1080px;background:#F7F6F1;overflow:hidden}}
.title{{position:absolute;left:100px;top:100px;font:700 48px/1.2 sans-serif;color:#111111}}
.box{{position:absolute;left:100px;top:260px;width:300px;height:120px;background:#1E2BFF}}
.illus{{position:absolute;left:700px;top:300px;width:260px;height:180px}}
.illus svg{{display:block;width:260px;height:180px}}
.probe{{position:absolute;left:1200px;top:300px;width:80px;height:80px}}
</style></head><body>
<div class="slide" data-notes="root security">
Direct slide text<span> inline span text</span>
<div class="title">Safe Title</div>
<div class="box"></div>
<div class="illus">
<svg class="outer" xmlns="http://www.w3.org/2000/svg" width="260" height="180"
     viewBox="0 0 260 180">
  <rect x="0" y="0" width="260" height="180" fill="none"/>
  <svg x="20" y="20" width="60" height="60" viewBox="0 0 60 60">
    <circle cx="30" cy="30" r="25" fill="#00C853"/>
  </svg>
  <image href="{secret_uri}" x="140" y="20" width="80" height="80"/>
</svg>
</div>
<img class="probe" src="secret.png" alt="">
</div></body></html>
""",
        encoding="utf-8",
    )
    assets_dir = html_parent / "assets"
    try:
        snapshot = extract_html_snapshot(
            html_path,
            raster_selectors=[".illus svg.outer", ".probe"],
            raster_scale=2,
            assets_dir=assets_dir,
        )
    except HtmlToNativeError as exc:
        assert exc.code == "html_extraction_not_available"
        return
    blocks = snapshot["pages"][0]["text_blocks"]
    joined = "\n".join(block["text"] for block in blocks)
    assert "Direct slide text" in joined
    assert "inline span text" in joined
    title = next(block for block in blocks if "Safe Title" in block["text"])
    assert title["color"] != "#FF00FF"
    images = snapshot["pages"][0]["images"]
    assert len(images) == 2
    outer_img = next(item for item in images if "p01-raster0" in item["path"])
    probe_img = next(item for item in images if "p01-raster1" in item["path"])
    with Image.open(assets_dir.parent / outer_img["path"]) as image:
        rgba = image.convert("RGBA")
        assert image.width >= 500 and image.height >= 340
        assert rgba.getpixel((50 * 2, 50 * 2))[1] > 120
        assert rgba.getpixel((100 * 2, 100 * 2))[3] == 0
        assert _count_magenta_pixels(rgba) == 0
    with Image.open(assets_dir.parent / probe_img["path"]) as image:
        rgba = image.convert("RGBA")
        assert _count_magenta_pixels(rgba) == 0


def test_load_source_accepts_overlong_html_text_and_rejects_long_path() -> None:
    long_html = "<div class='slide'>" + ("x" * 5000) + "</div>"
    assert len(long_html) > 4096
    kind, payload, path = html_native._load_source(long_html, None)
    assert kind == "html_text"
    assert payload == long_html
    assert path is None
    tagged = "prefix " + ("<section>" + "y" * 4500 + "</section>")
    kind2, payload2, _path2 = html_native._load_source(tagged, None)
    assert kind2 == "html_text"
    assert payload2 == tagged
    with pytest.raises(HtmlToNativeError) as exc_info:
        html_native._load_source("z" * 5000, None)
    assert exc_info.value.code == "input_not_found"


def test_wrap_text_hard_breaks_overlong_single_token() -> None:
    token = "https://example.com/" + ("A" * 120)
    lines = html_native._wrap_text_px(token, 14.0, False, 90.0)
    assert len(lines) > 1
    assert "".join(lines) == token
    for line in lines:
        assert html_native._measure_text_px(line, 14.0, False) <= 90.0 + 1e-6
    snapshot = {
        "schema_version": 1,
        "title": "hard break",
        "width_px": 1920,
        "height_px": 1080,
        "pages": [
            {
                "role": "content",
                "background": "#FFFFFF",
                "text_blocks": [
                    {
                        "text": token,
                        "rect": {"x": 100, "y": 100, "w": 220, "h": 30},
                        "font_size_px": 24,
                        "color": "#111111",
                    }
                ],
            }
        ],
    }
    blueprint = snapshot_to_blueprint(snapshot)
    block = blueprint.pages[0].text_blocks[0]
    assert "\n" in block.text
    assert _strip_ws(block.text) == _strip_ws(token)
    assert block.rect.x + block.rect.w <= blueprint.width_in + 1e-6


def test_sanitizer_scheme_obfuscation_and_safe_data_images() -> None:
    dirty = (
        '<a href="java\tscript:alert(1)">a</a>'
        '<a href="&#x09;javascript:alert(2)">b</a>'
        '<a href="JaVaScRiPt:alert(3)">c</a>'
        '<a href="vbscript:msgbox(1)">d</a>'
        '<a href="data:text/html,<script>alert(1)</script>">e</a>'
        '<a href="data:image/svg+xml,<svg onload=alert(1)>">f</a>'
        '<a href="foo:bar">g</a>'
        '<img src="data:image/png;base64,AAA">'
        '<img src="data:image/jpeg;base64,BBB">'
        '<img src="data:image/gif;base64,CCC">'
        '<a href="https://example.com/x">ok</a>'
        '<a href="#anchor">anchor</a>'
    )
    clean = _sanitize_active_markup(dirty)
    lowered = clean.lower()
    assert "javascript:" not in lowered
    assert "vbscript:" not in lowered
    assert "data:text/html" not in lowered
    assert "data:image/svg+xml" not in lowered
    assert "foo:bar" not in lowered
    assert "java\tscript" not in lowered
    assert 'href="https://example.com/x"' in clean
    assert 'href="#anchor"' in clean
    assert 'src="data:image/png;base64,AAA"' in clean
    assert 'src="data:image/jpeg;base64,BBB"' in clean
    assert 'src="data:image/gif;base64,CCC"' in clean


def test_assets_dir_required_error_and_docs(tmp_path: Path) -> None:
    html_path = tmp_path / "deck.html"
    html_path.write_text(
        "<html><body><div class='slide'>x</div></body></html>", encoding="utf-8"
    )
    with pytest.raises(HtmlToNativeError) as exc_info:
        extract_html_snapshot(html_path, raster_selectors=[".illus svg"])
    assert exc_info.value.code == "assets_dir_required"
    docs = (
        Path(__file__).resolve().parents[1]
        / "docs"
        / "design"
        / "html-native-bridge.md"
    ).read_text(encoding="utf-8")
    assert "assets_dir_required" in docs


def test_live_negative_origin_shape_is_clipped(tmp_path: Path) -> None:
    html_path = tmp_path / "negative_origin.html"
    html_path.write_text(
        """<!doctype html><html><head><meta charset="utf-8"><title>Neg</title>
<style>
*{box-sizing:border-box;margin:0;padding:0}
.slide{position:relative;width:1920px;height:1080px;background:#FFFFFF;overflow:hidden}
.neg{position:absolute;left:-100px;top:-50px;width:300px;height:200px;background:#1E2BFF}
.off{position:absolute;left:-400px;top:100px;width:100px;height:100px;background:#00C853}
.title{position:absolute;left:300px;top:100px;font:700 48px/1.2 sans-serif;color:#111111}
</style></head><body>
<div class="slide"><div class="title">Clipped shape</div>
<div class="neg"></div><div class="off"></div></div>
</body></html>
""",
        encoding="utf-8",
    )
    try:
        snapshot = extract_html_snapshot(html_path)
    except HtmlToNativeError as exc:
        assert exc.code == "html_extraction_not_available"
        return
    shapes = snapshot["pages"][0]["shapes"]
    blue = [item for item in shapes if item.get("fill") == "#1E2BFF"]
    assert len(blue) == 1
    rect = blue[0]["rect"]
    assert rect["x"] == pytest.approx(0.0, abs=0.05)
    assert rect["y"] == pytest.approx(0.0, abs=0.05)
    assert rect["w"] == pytest.approx(200.0, abs=0.1)
    assert rect["h"] == pytest.approx(150.0, abs=0.1)
    assert not any(item.get("fill") == "#00C853" for item in shapes)
    script = _builtin_extractor_script()
    assert "const x0 = Math.max(0, px);" in script
    assert "const x1 = Math.min(W, px + pw);" in script


def test_run_size_scaling_consistent_when_block_hits_max(tmp_path: Path) -> None:
    snapshot = {
        "schema_version": 1,
        "title": "run clamp consistency",
        "width_px": 1920,
        "height_px": 1080,
        "pages": [
            {
                "role": "content",
                "background": "#FFFFFF",
                "text_blocks": [
                    {
                        "text": "Big small",
                        "rect": {"x": 100, "y": 100, "w": 1200, "h": 200},
                        "font_size_px": 376,
                        "color": "#111111",
                        "font_family": "Archivo",
                        "bold": True,
                        "runs": [
                            {
                                "text": "Big ",
                                "bold": True,
                                "color": "#111111",
                                "font_size_px": 376,
                                "font_family": "Archivo",
                            },
                            {
                                "text": "small",
                                "bold": True,
                                "color": "#111111",
                                "font_size_px": 188,
                                "font_family": "Archivo",
                            },
                        ],
                    }
                ],
            }
        ],
    }
    deck = html_native._parse_snapshot(snapshot)
    canvas = html_native._resolve_snapshot_canvas("wide", 1920.0, 1080.0)
    spec = deck.pages[0].text_blocks[0]
    styles = html_native._build_char_styles(
        spec, canvas.px_per_inch, 200.0, 13.0, 200.0
    )
    run_fs_px = styles[-1][1].fs_px
    assert run_fs_px * 72.0 / canvas.px_per_inch == pytest.approx(141.0, abs=0.01)
    bp = snapshot_to_blueprint(snapshot, canvas="wide")
    block = bp.pages[0].text_blocks[0]
    assert block.font_size_pt == pytest.approx(200.0, abs=0.01)
    if _RICH_TEXT_SUPPORTED:
        assert block.runs[-1].font_size_pt == pytest.approx(141.0, abs=0.01)
    else:
        assert "small" in block.text
    layout = html_native._compute_layout(
        spec,
        block.font_size_pt,
        canvas.px_per_inch,
        1920.0,
        1080.0,
        min_pt=13.0,
        max_pt=200.0,
    )
    assert layout is not None
    assert layout.box_h >= block.font_size_pt * 1.28 / 72.0
    policy = _layout_regression_policy()
    result = convert_html_to_native(
        snapshot, tmp_path / "run-clamp-out", canvas="wide", policy=policy
    )
    assert result.report["gates"]["static_ok"] is True
    assert result.report["gates"]["editability_ok"] is True
    artifact = json.loads(
        (tmp_path / "run-clamp-out" / "blueprint.json").read_text(encoding="utf-8")
    )
    art_block = artifact["pages"][0]["text_blocks"][0]
    if art_block.get("runs"):
        assert art_block["runs"][-1]["font_size_pt"] == pytest.approx(141.0, abs=0.01)


def test_snapshot_resource_caps_reject_excessive_inputs() -> None:
    base_page = {
        "role": "content",
        "background": "#FFFFFF",
        "text_blocks": [
            {
                "text": "x",
                "rect": {"x": 10, "y": 10, "w": 100, "h": 30},
                "font_size_px": 18,
                "color": "#111111",
            }
        ],
    }

    def base_snapshot() -> dict[str, Any]:
        return {
            "schema_version": 1,
            "title": "caps",
            "width_px": 1920,
            "height_px": 1080,
            "pages": [copy.deepcopy(base_page)],
        }

    too_many_pages = base_snapshot()
    too_many_pages["pages"] = [copy.deepcopy(base_page) for _ in range(101)]
    with pytest.raises(HtmlToNativeError, match="pages"):
        snapshot_to_blueprint(too_many_pages)
    too_wide = base_snapshot()
    too_wide["width_px"] = 12001
    with pytest.raises(HtmlToNativeError) as exc_info:
        snapshot_to_blueprint(too_wide)
    assert exc_info.value.code == "invalid_snapshot"
    too_tall = base_snapshot()
    too_tall["height_px"] = 13000
    with pytest.raises(HtmlToNativeError) as exc_info:
        snapshot_to_blueprint(too_tall)
    assert exc_info.value.code == "invalid_snapshot"
    too_many_shapes = base_snapshot()
    too_many_shapes["pages"][0]["shapes"] = [
        {"rect": {"x": 10, "y": 10, "w": 10, "h": 10}, "fill": "#111111"}
        for _ in range(2001)
    ]
    with pytest.raises(HtmlToNativeError) as exc_info:
        snapshot_to_blueprint(too_many_shapes)
    assert exc_info.value.code == "invalid_snapshot"
    assert "shapes" in exc_info.value.message
    too_many_texts = base_snapshot()
    too_many_texts["pages"] = [
        {
            "role": "content",
            "background": "#FFFFFF",
            "text_blocks": [
                {
                    "text": "t",
                    "rect": {"x": 10, "y": 10, "w": 100, "h": 30},
                    "font_size_px": 18,
                    "color": "#111111",
                }
                for _ in range(1501)
            ],
        }
    ]
    with pytest.raises(HtmlToNativeError) as exc_info:
        snapshot_to_blueprint(too_many_texts)
    assert exc_info.value.code == "invalid_snapshot"
    assert "text_blocks" in exc_info.value.message
    too_many_total = base_snapshot()
    too_many_total["pages"][0]["shapes"] = [
        {"rect": {"x": 10, "y": 10, "w": 10, "h": 10}, "fill": "#111111"}
        for _ in range(1900)
    ]
    too_many_total["pages"][0]["lines"] = [
        {"x1": 0, "y1": 0, "x2": 10, "y2": 0, "color": "#111111"}
        for _ in range(2100)
    ]
    with pytest.raises(HtmlToNativeError) as exc_info:
        snapshot_to_blueprint(too_many_total)
    assert exc_info.value.code == "invalid_snapshot"
    assert "lines" in exc_info.value.message or "元素总数" in exc_info.value.message
    script = _builtin_extractor_script()
    assert "__CAP_" not in script
    for marker in (
        "PTF_LIMIT_PAGE_SIZE",
        "PTF_LIMIT_DOM_ELEMENTS",
        "PTF_LIMIT_GRID_LINES",
        "PTF_LIMIT_SHAPES",
        "PTF_LIMIT_TEXT_BLOCKS",
        "EXTRACTOR_LIMIT",
    ):
        assert marker in script


def test_live_resource_caps_reject_malicious_html(tmp_path: Path) -> None:
    grid_html = tmp_path / "grid.html"
    grid_html.write_text(
        """<!doctype html><html><head><style>
*{box-sizing:border-box;margin:0;padding:0}
.slide{position:relative;width:1920px;height:1080px;background:#fff;overflow:hidden}
.grid{position:absolute;left:0;top:0;width:1920px;height:1080px;
      background:repeating-linear-gradient(#eee 0 1px, transparent 1px 2px);
      background-size:2px 2px}
.t{position:absolute;left:100px;top:100px;font:700 40px/1.2 sans-serif;color:#111}
</style></head><body><div class="slide"><div class="grid"></div>
<div class="t">Grid bomb</div></div></body></html>
""",
        encoding="utf-8",
    )
    try:
        extract_html_snapshot(grid_html)
    except HtmlToNativeError as exc:
        assert exc.code in {"extractor_limit_exceeded", "html_extraction_not_available"}
    else:
        raise AssertionError("expected huge repeating gradient to be rejected")

    many = tmp_path / "many.html"
    many.write_text(
        "<!doctype html><html><body><div class='slide'>"
        + "".join("<div></div>" for _ in range(5001))
        + "<div>text</div></div></body></html>",
        encoding="utf-8",
    )
    try:
        extract_html_snapshot(many)
    except HtmlToNativeError as exc:
        assert exc.code in {"extractor_limit_exceeded", "html_extraction_not_available"}
    else:
        raise AssertionError("expected too many DOM elements to be rejected")

    huge_svg = tmp_path / "huge_svg.html"
    huge_svg.write_text(
        """<!doctype html><html><head><style>
*{box-sizing:border-box;margin:0;padding:0}
.slide{position:relative;width:1920px;height:1080px;background:#fff;overflow:hidden}
.big{position:absolute;left:60px;top:40px}
</style></head><body><div class="slide">
<div class="t" style="position:absolute;left:80px;top:80px">Raster area</div>
<svg class="big" xmlns="http://www.w3.org/2000/svg" width="1800" height="1000">
<rect width="1800" height="1000" fill="#1E2BFF"/></svg>
</div></body></html>
""",
        encoding="utf-8",
    )
    with pytest.raises(HtmlToNativeError) as exc_info:
        extract_html_snapshot(
            huge_svg,
            assets_dir=tmp_path / "huge_assets",
            raster_selectors=[".big"],
            raster_scale=8,
        )
    assert exc_info.value.code in {
        "extractor_limit_exceeded",
        "html_extraction_not_available",
    }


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


def test_html_input_requires_part2_extraction(
    tmp_path: Path,
    capsys: pytest.CaptureFixture[str],
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    monkeypatch.delenv("PPTFORGE_HTML_EXTRACTOR", raising=False)
    monkeypatch.setenv(
        "PPTFORGE_HTML_EXTRACTOR_PYTHON", str(tmp_path / "missing-python")
    )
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
    assert "PPTFORGE_HTML_ALLOW_NO_SANDBOX" in docs
    assert "invalid_blueprint" in docs
    assert "html_extraction_not_available" in docs
    assert "AESTH-005b" in docs
    assert "adapter_failed" in docs and "html_to_native_error" in docs
    assert "html_to_native_error" in docs
    assert "--canvas wide" in docs
    tests_text = Path(__file__).resolve().read_text(encoding="utf-8")
    for token in (home_prefix, "1005" + "3917", "civenv-" + "aesth005", "tmp-" + "aesth005"):
        assert token not in tests_text

def test_render_and_review_optional_environment(tmp_path: Path) -> None:
    snapshot_path = _write_json(tmp_path / "snap.json", _base_snapshot(tmp_path))
    result = convert_html_to_native(snapshot_path, tmp_path / "out")
    if shutil.which("soffice") is None or shutil.which("pdftoppm") is None:
        with pytest.raises(PreviewUnavailableError):
            render_deck(result.pptx_path, tmp_path / "render", dpi=72)
        return
    render = render_deck(
        result.pptx_path, tmp_path / "render", dpi=72, contact_sheet=True
    )
    assert len(render.pngs) == 2
    assert all(Path(path).is_file() for path in render.pngs)
    review = review_deck(
        result.pptx_path, renders=render.pngs, require_notes=True, roles=["cover", "content"]
    )
    assert review.slide_count == 2
    assert len(review.page_reviews) == 2
    assert review.verdict in {"pass", "fail", "needs_human"}
