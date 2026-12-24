"""RF-022 regression: refine transform delivery-level quality verification."""

from __future__ import annotations

import hashlib
import json
import shutil
from pathlib import Path

import pytest
from PIL import Image, ImageDraw
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.util import Inches, Pt

from pptforge import cli
from pptforge.engine.preview import PreviewUnavailableError
from pptforge.engine.shapes import strip_theme_style
from pptforge.gates.checks import GateReport
from pptforge.refine import cli as refine_cli
from pptforge.refine import quality as quality_module
from pptforge.refine.transform import (
    TRANSFORM_SCHEMA_VERSION,
    transform_deck,
    write_transform_report,
)

HAS_RENDER_TOOLS = (
    shutil.which("soffice") is not None and shutil.which("pdftoppm") is not None
)

_GRID = (
    (0.35, 0.35, 6.1, 3.2, "0B1F3A"),
    (6.85, 0.35, 6.1, 3.2, "1F5C8B"),
    (0.35, 4.0, 6.1, 3.15, "2E7D5B"),
    (6.85, 4.0, 6.1, 3.15, "B45309"),
)


def _sha(path: Path) -> str:
    return hashlib.sha256(path.read_bytes()).hexdigest()


def _grid_slide(slide, title: str) -> None:
    for left, top, width, height, color in _GRID:
        shape = slide.shapes.add_shape(
            MSO_SHAPE.RECTANGLE,
            Inches(left),
            Inches(top),
            Inches(width),
            Inches(height),
        )
        strip_theme_style(shape)
        shape.fill.solid()
        shape.fill.fore_color.rgb = RGBColor.from_string(color)
        shape.line.fill.background()
    box = slide.shapes.add_textbox(Inches(0.7), Inches(0.8), Inches(4.5), Inches(0.8))
    run = box.text_frame.paragraphs[0].add_run()
    run.text = title
    run.font.name = "Microsoft YaHei"
    run.font.size = Pt(24)
    run.font.color.rgb = RGBColor.from_string("FFFFFF")


def _quality_source(tmp_path: Path, name: str = "quality_source.pptx") -> Path:
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    first = prs.slides.add_slide(prs.slide_layouts[6])
    _grid_slide(first, "交付质量验证")
    first.notes_slide.notes_text_frame.text = "质量验证样例"
    second = prs.slides.add_slide(prs.slide_layouts[6])
    _grid_slide(second, "内容页验证")
    out = tmp_path / name
    prs.save(str(out))
    return out


def _bad_static_source(tmp_path: Path, name: str = "bad_static.pptx") -> Path:
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    box = slide.shapes.add_textbox(Inches(1), Inches(1), Inches(4), Inches(0.8))
    run = box.text_frame.paragraphs[0].add_run()
    run.text = "小字"
    run.font.name = "Arial"
    run.font.size = Pt(10)
    run.font.color.rgb = RGBColor.from_string("0B1F3A")
    out = tmp_path / name
    prs.save(str(out))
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


def _patch_unavailable(monkeypatch) -> None:
    monkeypatch.setattr(
        quality_module,
        "_missing_render_tools",
        lambda: ["soffice", "pdftoppm"],
    )


def _patch_render(monkeypatch, result) -> None:
    monkeypatch.setattr(quality_module, "_missing_render_tools", lambda: [])

    def fake_preview(pptx, out_dir=None, *, dpi=110):
        if isinstance(result, Exception):
            raise result
        return list(result)

    monkeypatch.setattr(quality_module, "preview_pptx", fake_preview)


def test_verify_quality_default_keeps_legacy_behavior(tmp_path, monkeypatch) -> None:
    import pptforge.refine.transform as tf

    src = _quality_source(tmp_path)
    out = tmp_path / "out" / "default.pptx"

    def fail_verify(*_args, **_kwargs):
        raise AssertionError("默认 transform 不应执行交付质量验证")

    monkeypatch.setattr(tf, "verify_delivery_quality", fail_verify)
    report = transform_deck(src, out)
    assert out.is_file()
    assert report.schema_version == TRANSFORM_SCHEMA_VERSION == 2
    assert report.quality is None
    payload = json.loads(report.to_json())
    assert "quality" not in payload
    target = write_transform_report(report, tmp_path / "out" / "report.json")
    assert "quality" not in json.loads(target.read_text(encoding="utf-8"))


def test_verify_quality_static_failure_blocks_without_artifact(
    tmp_path, monkeypatch
) -> None:
    src = _bad_static_source(tmp_path)
    before = _sha(src)
    out = tmp_path / "out" / "optimized.pptx"
    _patch_unavailable(monkeypatch)
    with pytest.raises(ValueError, match="交付质量门未通过") as excinfo:
        transform_deck(src, out, verify_quality=True)
    message = str(excinfo.value)
    assert "静态门未通过" in message
    assert "字体" in message or "字号" in message
    assert not out.exists()
    assert list((tmp_path / "out").iterdir()) == []
    assert _sha(src) == before

    legacy_out = tmp_path / "legacy" / "out.pptx"
    legacy = transform_deck(src, legacy_out)
    assert legacy_out.is_file()
    assert legacy.quality is None


def test_verify_quality_ooxml_failure_blocks(tmp_path, monkeypatch) -> None:
    src = _quality_source(tmp_path)
    out = tmp_path / "out" / "ooxml_fail.pptx"
    _patch_unavailable(monkeypatch)
    monkeypatch.setattr(
        quality_module,
        "validate_pptx_package",
        lambda _path: GateReport(
            issues=["[OOXML003] ppt/slides/slide1.xml: 模拟 XML 解析失败"]
        ),
    )
    with pytest.raises(ValueError, match="OOXML 包校验未通过") as excinfo:
        transform_deck(src, out, verify_quality=True)
    assert "OOXML003" in str(excinfo.value)
    assert not out.exists()
    assert list((tmp_path / "out").iterdir()) == []


def test_verify_quality_render_unavailable_annotated_and_serialized(
    tmp_path, monkeypatch
) -> None:
    src = _quality_source(tmp_path)
    before = _sha(src)
    out = tmp_path / "out" / "unavailable.pptx"
    _patch_unavailable(monkeypatch)
    report = transform_deck(src, out, verify_quality=True)
    assert out.is_file()
    assert _sha(src) == before
    assert report.output_path == str(out.resolve())
    quality = report.quality
    assert quality is not None
    assert quality["ok"] is True
    assert quality["static"] == {"status": "passed", "issues": []}
    assert quality["ooxml"] == {"status": "passed", "issues": []}
    assert quality["render"] == "unavailable"
    assert quality["visual"]["status"] == "unavailable"
    assert quality["visual"]["issues"] == []
    assert quality["visual"]["pages"] == []
    assert quality["blocking"] == []
    assert any("待渲染验证" in note for note in quality["notes"])

    payload = json.loads(report.to_json())
    assert payload["schema_version"] == TRANSFORM_SCHEMA_VERSION
    assert payload["quality"]["render"] == "unavailable"
    assert payload["quality"]["static"]["status"] == "passed"
    assert payload["quality"]["ooxml"]["status"] == "passed"
    target = write_transform_report(report, tmp_path / "out" / "report.json")
    loaded = json.loads(target.read_text(encoding="utf-8"))
    assert loaded == payload
    assert report.to_json() == report.to_json()


def test_verify_quality_render_passed_with_visual_metrics(
    tmp_path, monkeypatch
) -> None:
    src = _quality_source(tmp_path)
    out = tmp_path / "out" / "rendered.pptx"
    pngs = [
        _good_png(tmp_path / "page1.png"),
        _good_png(tmp_path / "page2.png"),
    ]
    _patch_render(monkeypatch, pngs)
    report = transform_deck(src, out, verify_quality=True)
    assert out.is_file()
    quality = report.quality
    assert quality is not None
    assert quality["ok"] is True
    assert quality["render"] == "passed"
    assert "PowerPoint" in quality["render_detail"]
    visual = quality["visual"]
    assert visual["status"] == "passed"
    assert visual["roles"] == ["cover", "content"]
    assert len(visual["pages"]) == 2
    first, second = visual["pages"]
    assert first["page"] == 1 and first["role"] == "cover"
    assert second["page"] == 2 and second["role"] == "content"
    assert first["ink_ratio"] > 0.15
    assert first["max_empty_ratio"] <= 0.28
    assert second["ink_ratio"] > 0.15
    assert visual["issues"] == []
    assert quality["blocking"] == []
    assert any("PowerPoint" in note for note in quality["notes"])
    payload = json.loads(report.to_json())
    assert payload["quality"]["visual"]["pages"][1]["role"] == "content"


def test_verify_quality_visual_failure_blocks(tmp_path, monkeypatch) -> None:
    src = _quality_source(tmp_path)
    out = tmp_path / "out" / "blank.pptx"
    pngs = [
        _blank_png(tmp_path / "blank1.png"),
        _blank_png(tmp_path / "blank2.png"),
    ]
    _patch_render(monkeypatch, pngs)
    with pytest.raises(ValueError, match="视觉门未通过") as excinfo:
        transform_deck(src, out, verify_quality=True)
    assert "疑似空页" in str(excinfo.value)
    assert not out.exists()
    assert list((tmp_path / "out").iterdir()) == []


def test_verify_quality_render_failure_blocks_when_tools_present(
    tmp_path, monkeypatch
) -> None:
    src = _quality_source(tmp_path)
    out = tmp_path / "out" / "render_failed.pptx"
    _patch_render(
        monkeypatch, PreviewUnavailableError("soffice 转换 PDF 失败：boom")
    )
    with pytest.raises(ValueError, match="渲染失败") as excinfo:
        transform_deck(src, out, verify_quality=True)
    assert "boom" in str(excinfo.value)
    assert not out.exists()
    assert list((tmp_path / "out").iterdir()) == []


def test_verify_quality_render_page_count_mismatch_blocks(
    tmp_path, monkeypatch
) -> None:
    src = _quality_source(tmp_path)
    out = tmp_path / "out" / "mismatch.pptx"
    _patch_render(monkeypatch, [_good_png(tmp_path / "only_one.png")])
    with pytest.raises(ValueError, match="渲染页数") as excinfo:
        transform_deck(src, out, verify_quality=True)
    assert "不一致" in str(excinfo.value)
    assert not out.exists()
    assert list((tmp_path / "out").iterdir()) == []


def test_quality_cli_main_transform_verify_paths(
    tmp_path, capsys, monkeypatch
) -> None:
    _patch_unavailable(monkeypatch)
    good = _quality_source(tmp_path, name="good_cli.pptx")
    out_dir = tmp_path / "deliver_ok"
    rc = cli.main(
        [
            "refine",
            "transform",
            str(good),
            "--out-dir",
            str(out_dir),
            "--verify-quality",
        ]
    )
    captured = capsys.readouterr()
    assert rc == 0, captured.err
    assert "refine transform 完成" in captured.out
    assert "待渲染验证" in captured.out
    optimized = out_dir / "optimized.pptx"
    report_path = out_dir / "report.json"
    assert optimized.is_file() and report_path.is_file()
    report = json.loads(report_path.read_text(encoding="utf-8"))
    assert report["quality"]["render"] == "unavailable"
    assert report["quality"]["static"]["status"] == "passed"
    assert report["quality"]["ooxml"]["status"] == "passed"
    assert report["quality"]["visual"]["status"] == "unavailable"
    content_map = json.loads((out_dir / "content-map.json").read_text(encoding="utf-8"))
    assert content_map["source_sha256"] == report["source_sha256"]

    bad = _bad_static_source(tmp_path, name="bad_cli.pptx")
    fail_dir = tmp_path / "deliver_fail"
    rc = cli.main(
        [
            "refine",
            "transform",
            str(bad),
            "--out-dir",
            str(fail_dir),
            "--verify-quality",
        ]
    )
    captured = capsys.readouterr()
    assert rc == 2
    assert captured.err.startswith("错误：")
    assert "交付质量门未通过" in captured.err
    assert not (fail_dir / "optimized.pptx").exists()
    assert not (fail_dir / "report.json").exists()
    assert not (fail_dir / "content-map.json").exists()
    assert not list(fail_dir.glob(".refine-*"))


def test_quality_refine_cli_transform_verify_paths(
    tmp_path, capsys, monkeypatch
) -> None:
    _patch_unavailable(monkeypatch)
    good = _quality_source(tmp_path, name="good_refine_cli.pptx")
    out = tmp_path / "out" / "verified.pptx"
    report_path = tmp_path / "out" / "report.json"
    rc = refine_cli.main(
        [
            "transform",
            str(good),
            "--out",
            str(out),
            "--report",
            str(report_path),
            "--verify-quality",
        ]
    )
    captured = capsys.readouterr()
    assert rc == 0, captured.err
    assert "待渲染验证" in captured.out
    assert out.is_file()
    loaded = json.loads(report_path.read_text(encoding="utf-8"))
    assert loaded["quality"]["render"] == "unavailable"
    assert loaded["quality"]["static"]["status"] == "passed"

    bad = _bad_static_source(tmp_path, name="bad_refine_cli.pptx")
    fail_out = tmp_path / "fail" / "blocked.pptx"
    rc = refine_cli.main(
        [
            "transform",
            str(bad),
            "--out",
            str(fail_out),
            "--verify-quality",
        ]
    )
    captured = capsys.readouterr()
    assert rc == 2
    assert "错误：" in captured.err
    assert "交付质量门未通过" in captured.err
    assert not fail_out.exists()


def test_verify_quality_real_render_or_explicit_unavailable(tmp_path) -> None:
    src = _quality_source(tmp_path, name="render_src.pptx")
    out = tmp_path / "out" / "real.pptx"
    report = transform_deck(src, out, verify_quality=True)
    assert out.is_file()
    quality = report.quality
    assert quality is not None
    assert quality["ok"] is True, quality["blocking"]
    assert quality["static"]["status"] == "passed"
    assert quality["ooxml"]["status"] == "passed"
    assert quality["visual"]["roles"] == ["cover", "content"]
    assert report.coverage["preserved"] == report.coverage["total"]
    if HAS_RENDER_TOOLS:
        assert quality["render"] == "passed", quality["render_detail"]
        assert quality["visual"]["status"] == "passed", quality["visual"]["issues"]
        assert len(quality["visual"]["pages"]) == 2
        assert all(page["ink_ratio"] > 0.15 for page in quality["visual"]["pages"])
        assert all(
            page["max_empty_ratio"] <= 0.28 for page in quality["visual"]["pages"]
        )
    else:
        assert quality["render"] == "unavailable"
        assert quality["visual"]["status"] == "unavailable"
        assert any("待渲染验证" in note for note in quality["notes"])
