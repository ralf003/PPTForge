"""AESTH-007b 端到端重设计流水线回归（合成 PPTX/文档、交付包、门禁、原子与 CLI）。"""

from __future__ import annotations

import hashlib
import inspect
import json
import os
import zipfile
from concurrent.futures import ThreadPoolExecutor
from dataclasses import dataclass
from dataclasses import replace as dataclass_replace
from pathlib import Path
from typing import Any

import pytest
from PIL import Image, ImageDraw
from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.enum.chart import XL_CHART_TYPE
from pptx.enum.shapes import MSO_SHAPE
from pptx.util import Inches, Pt

from pptforge import cli
from pptforge.design import html_native
from pptforge.design import redesign as redesign_module
from pptforge.design.content_outline import outline_from_pptx
from pptforge.design.html_template import DeckOutline, SlideElement, SlideSpec
from pptforge.design.models import ReviewFinding
from pptforge.design.redesign import (
    FIXED_PACKAGE_FILES,
    RedesignError,
    redesign_source,
)
from pptforge.design.review import load_review_json

STYLES: tuple[str, ...] = ("editorial", "swiss", "technical")
REQUIRED_FILES: tuple[str, ...] = (*FIXED_PACKAGE_FILES,)


def _sha(path: Path) -> str:
    return hashlib.sha256(path.read_bytes()).hexdigest()


def _run_cli(capsys: Any, argv: list[str]) -> tuple[int, str, str]:
    rc = cli.main(argv)
    captured = capsys.readouterr()
    return rc, captured.out, captured.err


def _good_png(path: Path) -> Path:
    image = Image.new("RGB", (640, 360), (255, 255, 255))
    draw = ImageDraw.Draw(image)
    for row in range(3):
        for col in range(2):
            x0 = 18 + col * 310
            y0 = 18 + row * 112
            draw.rectangle([x0, y0, x0 + 292, y0 + 94], fill=(20, 60, 100))
    image.save(path)
    return path


def _install_fake_preview(monkeypatch: pytest.MonkeyPatch) -> None:
    import pptforge.design.render as render_module

    def fake_preview(pptx: Path, out_dir: Path | None = None, *, dpi: int = 110) -> list[Path]:
        assert out_dir is not None
        out = Path(out_dir)
        out.mkdir(parents=True, exist_ok=True)
        count = len(Presentation(str(pptx)).slides)
        paths: list[Path] = []
        for index in range(1, count + 1):
            paths.append(_good_png(out / f"slide-{index}.png"))
        return paths

    monkeypatch.setattr(redesign_module, "_preview_tools_available", lambda: True)
    monkeypatch.setattr(render_module, "preview_pptx", fake_preview)


def _add_text_lines(
    slide: Any,
    lines: list[str],
    *,
    left: float,
    top: float,
    width: float,
    height: float,
    size: int,
    bold: bool = False,
) -> Any:
    box = slide.shapes.add_textbox(Inches(left), Inches(top), Inches(width), Inches(height))
    frame = box.text_frame
    frame.word_wrap = True
    for index, line in enumerate(lines):
        paragraph = frame.paragraphs[0] if index == 0 else frame.add_paragraph()
        run = paragraph.add_run()
        run.text = line
        run.font.size = Pt(size)
        run.font.bold = bold
        run.font.name = "Microsoft YaHei"
    return box


def _build_synthetic_pptx(directory: Path) -> Path:
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    prs.core_properties.title = "城市韧性数据平台"
    prs.core_properties.author = "张三"
    blank = prs.slide_layouts[6]

    cover = prs.slides.add_slide(blank)
    _add_text_lines(
        cover, ["城市韧性数据平台"], left=0.8, top=1.2, width=8.5, height=1.0, size=36, bold=True
    )
    _add_text_lines(cover, ["2026 年度复盘"], left=0.8, top=2.5, width=8.5, height=0.6, size=20)
    _add_text_lines(
        cover,
        ["汇报人：张三", "日期：2026-01"],
        left=0.8,
        top=4.8,
        width=6.0,
        height=1.2,
        size=14,
    )

    content = prs.slides.add_slide(blank)
    _add_text_lines(
        content, ["核心发现"], left=0.8, top=0.6, width=8.5, height=0.8, size=32, bold=True
    )
    _add_text_lines(
        content,
        ["故障响应时间下降 35%", "覆盖 12 个业务域", "API 可用性达到 99.95%"],
        left=0.8,
        top=1.8,
        width=8.5,
        height=2.4,
        size=20,
    )
    content.shapes.add_shape(MSO_SHAPE.OVAL, Inches(11.8), Inches(0.4), Inches(0.4), Inches(0.4))
    content.notes_slide.notes_text_frame.text = "口径：统计周期 2026 Q1-Q4"

    table_slide = prs.slides.add_slide(blank)
    _add_text_lines(
        table_slide, ["关键数据"], left=0.8, top=0.6, width=8.5, height=0.8, size=32, bold=True
    )
    table = table_slide.shapes.add_table(
        3, 3, Inches(0.8), Inches(1.8), Inches(5.4), Inches(1.8)
    ).table
    table_rows = [
        ["指标", "改造前", "改造后"],
        ["响应时间（分钟）", "120", "78"],
        ["可用性", "99.5%", "99.95%"],
    ]
    for r_index, row in enumerate(table_rows):
        for c_index, value in enumerate(row):
            table.cell(r_index, c_index).text = value
    chart_data = CategoryChartData()
    chart_data.categories = ["Q1", "Q2", "Q3", "Q4"]
    chart_data.add_series("改造前", [12, 18, 24, 30])
    chart_data.add_series("改造后", [20, 28, 36, 44])
    chart = table_slide.shapes.add_chart(
        XL_CHART_TYPE.COLUMN_CLUSTERED,
        Inches(6.6),
        Inches(1.8),
        Inches(6.0),
        Inches(4.2),
        chart_data,
    ).chart
    chart.has_title = True
    chart.chart_title.text_frame.text = "季度指标趋势"
    table_slide.notes_slide.notes_text_frame.text = "图表数据：内部系统导出"

    summary = prs.slides.add_slide(blank)
    _add_text_lines(
        summary, ["下一步行动"], left=0.8, top=0.6, width=8.5, height=0.8, size=32, bold=True
    )
    _add_text_lines(
        summary,
        ["扩展至 20 个业务域", "引用来源：[1] 年度审计报告"],
        left=0.8,
        top=1.8,
        width=8.5,
        height=1.8,
        size=20,
    )
    summary.notes_slide.notes_text_frame.text = "行动项待评审"

    output = directory / "synthetic_deck.pptx"
    prs.save(str(output))
    return output


def _branded_copy(source: Path, target: Path) -> Path:
    with zipfile.ZipFile(source) as archive:
        entries = {name: archive.read(name) for name in archive.namelist()}
    theme_name = next(
        name
        for name in entries
        if name.startswith("ppt/theme/") and name.endswith(".xml")
    )
    theme = entries[theme_name].decode("utf-8")
    theme = theme.replace(
        '<a:accent1><a:srgbClr val="4F81BD"/></a:accent1>',
        '<a:accent1><a:srgbClr val="1E2BFF"/></a:accent1>',
    )
    entries[theme_name] = theme.encode("utf-8")
    with zipfile.ZipFile(target, "w", compression=zipfile.ZIP_DEFLATED) as archive:
        for name, data in entries.items():
            archive.writestr(name, data)
    return target


def _build_markdown(directory: Path) -> Path:
    path = directory / "brief.md"
    path.write_text(
        "# 城市韧性平台复盘\n\n"
        "## 一、核心发现\n\n"
        "- 故障响应时间下降 35%\n"
        "- 覆盖 12 个业务域\n"
        "- API 可用性达到 99.95%\n\n"
        "## 二、指标明细\n\n"
        "| 指标 | 改造前 | 改造后 |\n"
        "| --- | --- | --- |\n"
        "| 响应时间 | 120 | 78 |\n"
        "| 可用性 | 99.5% | 99.95% |\n\n"
        "## 三、下一步行动\n\n"
        "- 扩展至 20 个业务域\n"
        "- 引用来源：[1] 年度审计报告\n",
        encoding="utf-8",
    )
    return path


def _build_txt(directory: Path) -> Path:
    path = directory / "brief.txt"
    path.write_text(
        "一、核心发现\n"
        "故障响应时间下降 35%\n"
        "覆盖 12 个业务域\n"
        "API 可用性达到 99.95%\n\n"
        "二、下一步\n"
        "扩展至 20 个业务域\n"
        "引用来源：[1] 年度审计报告\n",
        encoding="utf-8",
    )
    return path


def _extract_pptx_text(path: Path) -> tuple[str, list[str]]:
    prs = Presentation(str(path))
    chunks: list[str] = []
    notes: list[str] = []
    for slide in prs.slides:
        for shape in slide.shapes:
            if shape.has_text_frame:
                chunks.append(shape.text_frame.text)
            if shape.has_table:
                for row in shape.table.rows:
                    for cell in row.cells:
                        chunks.append(cell.text)
        notes.append(slide.notes_slide.notes_text_frame.text if slide.has_notes_slide else "")
    return "\n".join(chunks), notes


def _parse_json(path: Path) -> dict[str, Any]:
    payload = json.loads(path.read_text(encoding="utf-8"))
    assert isinstance(payload, dict)
    return payload


@pytest.fixture(scope="module")
def synthetic_source(tmp_path_factory: pytest.TempPathFactory) -> Path:
    directory = tmp_path_factory.mktemp("redesign-source")
    return _build_synthetic_pptx(directory)


def _assert_package_basics(
    out_dir: Path,
    *,
    source: Path,
    expected_style: str,
    expected_origin: str,
    expected_profile: str,
) -> dict[str, Any]:
    for name in REQUIRED_FILES:
        assert (out_dir / name).is_file(), name
    assert not any(path.name.startswith(".") for path in out_dir.iterdir())
    outline_payload = _parse_json(out_dir / "outline.json")
    outline = DeckOutline.from_dict(outline_payload)
    report = _parse_json(out_dir / "report.json")
    assert report["schema_version"] == 1
    assert report["command"] == "redesign"
    assert report["status"] == "passed"
    assert report["source"]["format"] == "pptx"
    assert report["source"]["sha256"] == _sha(source)
    assert report["design"]["origin"] == expected_origin
    assert report["design"]["render_style"] == expected_style
    assert report["design"]["profile_id"] == expected_profile
    assert report["outline"]["slides"] == len(outline.slides)
    assert report["outline"]["sha256"] == hashlib.sha256(
        (out_dir / "outline.json").read_bytes()
    ).hexdigest()
    assert report["quality"]["ok"] is True
    assert report["conversion"]["native_ratio"] >= 0.9
    assert report["conversion"]["text_editable"] is True
    assert report["review"]["verdict"] in ("needs_human", "fail")
    assert report["quality"]["design_review"]["blocking"] is False
    assert report["preview"]["rendered"] is False
    assert report["preview"]["visual"]["status"] == "not_run"
    artifacts = report["artifacts"]
    for key, name in (
        ("deck", "deck.pptx"),
        ("html", "deck.html"),
        ("outline", "outline.json"),
        ("design_review", "design-review.json"),
        ("editable_map", "editable-map.json"),
        ("conversion_report", "conversion-report.json"),
    ):
        assert artifacts[key]["path"] == name
        assert artifacts[key]["sha256"] == _sha(out_dir / name)
        assert len(artifacts[key]["sha256"]) == 64
    review = load_review_json(out_dir / "design-review.json")
    assert review.profile_id == expected_profile
    assert review.verdict in ("needs_human", "fail")
    assert review.appendix is not None
    assert review.appendix["design_source"]["origin"] == expected_origin
    assert review.appendix["provenance"]["source_format"] == "pptx"
    assert review.appendix["provenance"]["render_style"] == expected_style
    assert isinstance(review.appendix["limitations"], list)
    assert review.appendix["semantic_gate"]["ok"] is True
    editable_map = _parse_json(out_dir / "editable-map.json")
    assert editable_map["schema_version"] == 1
    assert editable_map["adapter"] == "slideforge_native"
    assert len(editable_map["slides"]) == len(outline.slides)
    conversion_report = _parse_json(out_dir / "conversion-report.json")
    assert conversion_report["bridge"] == "html_native"
    assert conversion_report["source"]["kind"] == "snapshot"
    assert conversion_report["gates"]["static_ok"] is True
    assert conversion_report["gates"]["ooxml_ok"] is True
    assert conversion_report["gates"]["semantic_ok"] is True
    assert conversion_report["gates"]["editability_ok"] is True
    return report


def test_redesign_pptx_swiss_end_to_end_delivery_package(
    synthetic_source: Path, tmp_path: Path
) -> None:
    before = _sha(synthetic_source)
    out_dir = tmp_path / "delivery"
    result = redesign_source(synthetic_source, out_dir, style_id="swiss", canvas="wide")
    report = _assert_package_basics(
        out_dir,
        source=synthetic_source,
        expected_style="swiss",
        expected_origin="user_style",
        expected_profile="swiss",
    )
    assert result.out_dir == out_dir
    assert result.deck_pptx == out_dir / "deck.pptx"
    assert result.deck_html == out_dir / "deck.html"
    assert result.report_json == out_dir / "report.json"
    assert report["design"]["canvas"] == {"mode": "wide", "width_in": 20.0, "height_in": 11.25}
    html_text = (out_dir / "deck.html").read_text(encoding="utf-8")
    assert "width: 1920px; height: 1080px" in html_text
    assert 'data-pptf-style="swiss"' in html_text
    assert "http://" not in html_text and "https://" not in html_text
    assert "<script" not in html_text.lower()
    stored_outline = DeckOutline.from_dict(_parse_json(out_dir / "outline.json"))
    assert html_text.count("data-notes=") == len(stored_outline.slides)
    texts, notes = _extract_pptx_text(out_dir / "deck.pptx")
    for needle in [
        "城市韧性数据平台",
        "故障响应时间下降 35%",
        "覆盖 12 个业务域",
        "API 可用性达到 99.95%",
        "响应时间（分钟）",
        "99.95%",
        "季度指标趋势",
        "Q1",
        "改造前",
        "扩展至 20 个业务域",
        "引用来源：[1] 年度审计报告",
    ]:
        assert needle in texts, needle
    assert any("统计周期 2026 Q1-Q4" in item for item in notes)
    assert any("图表数据：内部系统导出" in item for item in notes)
    assert any("行动项待评审" in item for item in notes)
    prs = Presentation(str(out_dir / "deck.pptx"))
    assert prs.slide_width == pytest.approx(20.0 * 914400, abs=2000)
    assert prs.slide_height == pytest.approx(11.25 * 914400, abs=2000)
    assert report["quality"]["editability"]["native_object_ratio"] == 1.0
    assert report["quality"]["editability"]["notes_page_count"] == len(prs.slides)
    assert report["quality"]["editability"]["font_family_violations"] == 0
    assert report["limitations"]
    assert any("未请求 --preview" in item for item in report["limitations"])
    assert any("needs_human" in item for item in report["limitations"])
    assert _sha(synthetic_source) == before
    report_text = (out_dir / "report.json").read_text(encoding="utf-8")
    assert str(tmp_path) not in report_text
    assert "/home/" not in report_text
    assert "城市韧性数据平台" not in report_text
    assert "故障响应时间下降 35%" not in report_text
    for path in out_dir.glob("*.json"):
        text = path.read_text(encoding="utf-8")
        assert str(tmp_path) not in text
        assert "/home/" not in text


def test_redesign_all_styles_and_determinism(synthetic_source: Path, tmp_path: Path) -> None:
    outputs: dict[str, Path] = {}
    for style_id in STYLES:
        out_dir = tmp_path / f"out-{style_id}"
        result = redesign_source(synthetic_source, out_dir, style_id=style_id, canvas="wide")
        report = _assert_package_basics(
            out_dir,
            source=synthetic_source,
            expected_style=style_id,
            expected_origin="user_style",
            expected_profile=style_id,
        )
        outputs[style_id] = out_dir
        assert result.report["quality"]["editability"]["min_font_pt"] >= 13.0
        assert f'data-pptf-style="{style_id}"' in (out_dir / "deck.html").read_text(
            encoding="utf-8"
        )
        assert report["design"]["style_version"] == "1.0.0"
    first = tmp_path / "det-a"
    second = tmp_path / "det-b"
    redesign_source(synthetic_source, first, style_id="swiss", canvas="wide")
    redesign_source(synthetic_source, second, style_id="swiss", canvas="wide")
    for name in REQUIRED_FILES:
        assert (first / name).read_bytes() == (second / name).read_bytes(), name


def test_redesign_document_inputs_markdown_and_txt(tmp_path: Path) -> None:
    md = _build_markdown(tmp_path)
    txt = _build_txt(tmp_path)
    for source, expected_format in ((md, "md"), (txt, "txt")):
        out_dir = tmp_path / f"out-{expected_format}"
        redesign_source(source, out_dir, canvas="wide")
        report = _parse_json(out_dir / "report.json")
        assert report["source"]["format"] == expected_format
        assert report["source"]["sha256"] == _sha(source)
        assert report["design"]["origin"] == "preset_style"
        assert report["design"]["style_id"] == "swiss"
        assert report["design"]["render_style"] == "swiss"
        assert report["design"]["profile_id"] == "swiss"
        assert report["quality"]["ok"] is True
        texts, _notes = _extract_pptx_text(out_dir / "deck.pptx")
        needles = ["故障响应时间下降 35%", "99.95%", "20 个业务域"]
        if expected_format == "md":
            needles.append("城市韧性平台复盘")
        for needle in needles:
            assert needle in texts, (expected_format, needle)
        outline = DeckOutline.from_dict(_parse_json(out_dir / "outline.json"))
        assert len(outline.slides) >= 3
        assert outline.slides[0].role == "cover"
        assert "未请求 --preview" in " ".join(report["limitations"])
    explicit = tmp_path / "out-editorial"
    result = redesign_source(md, explicit, style_id="editorial", canvas="standard")
    report = _parse_json(explicit / "report.json")
    assert report["design"]["origin"] == "user_style"
    assert report["design"]["render_style"] == "editorial"
    assert report["design"]["canvas"]["mode"] == "standard"
    assert report["design"]["canvas"]["width_in"] == pytest.approx(13.333)
    assert result.deck_pptx.is_file()


def test_redesign_template_priority_provenance_and_limitations(
    synthetic_source: Path, tmp_path: Path
) -> None:
    template = tmp_path / "brand_template.pptx"
    template_prs = Presentation()
    template_prs.slide_width = Inches(13.333)
    template_prs.slide_height = Inches(7.5)
    template_prs.core_properties.title = "模板"
    template_prs.save(str(template))
    out_dir = tmp_path / "out-template"
    result = redesign_source(
        synthetic_source,
        out_dir,
        template_path=template,
        canvas="wide",
    )
    report = _parse_json(out_dir / "report.json")
    assert report["design"]["origin"] == "user_template"
    assert report["design"]["style_id"] is None
    assert report["design"]["render_style"] == "swiss"
    assert report["design"]["profile_id"] == "consulting"
    assert report["design"]["design_source"]["metadata"]["sha256"] == _sha(template)
    assert any("模板" in item and "未将" in item for item in report["limitations"])
    assert any("用户模板" in item for item in report["warnings"])
    assert report["quality"]["ok"] is True
    assert 'data-pptf-style="swiss"' in (out_dir / "deck.html").read_text(encoding="utf-8")
    explicit_template = tmp_path / "out-template-style"
    redesign_source(
        synthetic_source,
        explicit_template,
        template_path=template,
        style_id="technical",
        canvas="wide",
    )
    explicit_report = _parse_json(explicit_template / "report.json")
    assert explicit_report["design"]["origin"] == "user_template"
    assert explicit_report["design"]["render_style"] == "technical"
    assert any("模板" in item and "未将" in item for item in explicit_report["limitations"])
    assert result.design_review_json.is_file()
    report_text = (out_dir / "report.json").read_text(encoding="utf-8")
    review_text = (out_dir / "design-review.json").read_text(encoding="utf-8")
    for text in (report_text, review_text):
        assert str(tmp_path) not in text
        assert str(template) not in text
        assert template.name not in text
        assert "/home/" not in text


def test_redesign_branded_source_theme_limitations(synthetic_source: Path, tmp_path: Path) -> None:
    branded = _branded_copy(synthetic_source, tmp_path / "branded.pptx")
    out_dir = tmp_path / "out-brand"
    result = redesign_source(branded, out_dir, canvas="wide")
    report = _parse_json(out_dir / "report.json")
    assert report["design"]["origin"] == "source_theme"
    assert report["design"]["style_id"] is None
    assert report["design"]["render_style"] == "swiss"
    assert report["design"]["design_source"]["metadata"]["brand_detected"] is True
    assert report["design"]["design_source"]["metadata"]["theme_slots"]["accent1"] == "1E2BFF"
    assert any("源稿品牌主题" in item and "未将" in item for item in report["limitations"])
    assert any("源稿品牌主题" in item for item in report["warnings"])
    assert report["quality"]["ok"] is True
    assert result.deck_pptx.is_file()


def test_redesign_preview_render_contact_sheet(
    synthetic_source: Path, tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    _install_fake_preview(monkeypatch)
    out_dir = tmp_path / "out-preview"
    result = redesign_source(
        synthetic_source, out_dir, style_id="swiss", canvas="wide", preview=True, dpi=110
    )
    report = _parse_json(out_dir / "report.json")
    preview_dir = out_dir / "preview"
    assert preview_dir.is_dir()
    assert (out_dir / "contact-sheet.png").is_file()
    pngs = sorted(preview_dir.glob("slide-*.png"))
    assert len(pngs) == report["outline"]["slides"]
    assert (preview_dir / "contact-sheet.png").is_file()
    assert report["preview"]["rendered"] is True
    assert report["preview"]["persisted"] is True
    assert report["preview"]["contact_sheet"] == "preview/contact-sheet.png"
    assert report["preview"]["visual"]["status"] == "passed"
    assert report["preview"]["visual"]["ok"] is True
    assert len(report["preview"]["visual"]["pages"]) == len(pngs)
    assert report["artifacts"]["contact_sheet"]["sha256"] == _sha(out_dir / "contact-sheet.png")
    assert len(report["artifacts"]["preview"]["files"]) == len(pngs) + 1
    review = load_review_json(out_dir / "design-review.json")
    assert review.appendix is not None
    assert review.appendix["render"]["rendered"] is True
    assert review.appendix["render"]["contact_sheet"] == "preview/contact-sheet.png"
    assert result.preview_dir == preview_dir
    assert result.contact_sheet == out_dir / "contact-sheet.png"
    assert _parse_json(out_dir / "conversion-report.json")["gates"]["static_ok"] is True


def test_redesign_errors_no_residual_and_atomic_preserve(
    synthetic_source: Path,
    tmp_path: Path,
    capsys: pytest.CaptureFixture[str],
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    missing = tmp_path / "missing.pptx"
    empty = tmp_path / "empty.pptx"
    empty.write_bytes(b"")
    corrupt = tmp_path / "corrupt.pptx"
    corrupt.write_text("not a pptx", encoding="utf-8")
    unsupported = tmp_path / "source.xyz"
    unsupported.write_text("data", encoding="utf-8")
    empty_md = tmp_path / "empty.md"
    empty_md.write_text("  \n", encoding="utf-8")
    cases = [
        (missing, "missing"),
        (empty, "empty"),
        (corrupt, "corrupt"),
        (unsupported, "unsupported"),
        (empty_md, "empty-doc"),
    ]
    for source, label in cases:
        out_dir = tmp_path / f"out-{label}"
        rc, out, err = _run_cli(
            capsys,
            ["redesign", str(source), "--out", str(out_dir), "--style", "swiss"],
        )
        assert rc == 2, (label, out, err)
        assert out == ""
        assert err.startswith("错误：")
        assert not out_dir.exists()
    bad_out = tmp_path / "out-bad"
    rc, out, err = _run_cli(
        capsys,
        ["redesign", str(synthetic_source), "--out", str(bad_out), "--style", "unknown"],
    )
    assert rc == 2
    assert out == ""
    assert err.startswith("错误：")
    assert not bad_out.exists()
    rc, out, err = _run_cli(
        capsys,
        ["redesign", str(synthetic_source), "--out", str(bad_out), "--canvas", "square"],
    )
    assert rc == 2
    assert out == ""
    assert err.startswith("错误：")
    assert not bad_out.exists()
    rc, out, err = _run_cli(
        capsys,
        [
            "redesign",
            str(synthetic_source),
            "--out",
            str(bad_out),
            "--style",
            "swiss",
            "--report",
            str(bad_out / "report.json"),
        ],
    )
    assert rc == 2
    assert out == ""
    assert err.startswith("错误：")
    assert not bad_out.exists()
    with pytest.raises(RedesignError, match="不存在"):
        redesign_source(missing, tmp_path / "lib-out")
    assert not (tmp_path / "lib-out").exists()

    existing = tmp_path / "existing-out"
    existing.mkdir()
    (existing / "keep.txt").write_text("keep", encoding="utf-8")
    (existing / "deck.pptx").write_bytes(b"old-deck")
    before_keep = (existing / "keep.txt").read_bytes()
    before_deck = (existing / "deck.pptx").read_bytes()

    def failing_convert(*args: Any, **kwargs: Any) -> Any:
        raise html_native.HtmlToNativeError(
            "模拟门禁失败", code="quality_gate_failed", issues=["static gate failed"]
        )

    monkeypatch.setattr(redesign_module, "convert_html_to_native", failing_convert)
    rc, out, err = _run_cli(
        capsys,
        ["redesign", str(synthetic_source), "--out", str(existing), "--style", "swiss"],
    )
    assert rc == 2
    assert out == ""
    assert err.startswith("错误：")
    assert (existing / "keep.txt").read_bytes() == before_keep
    assert (existing / "deck.pptx").read_bytes() == before_deck
    assert not any(path.name.startswith(".redesign") for path in tmp_path.iterdir())


def test_redesign_preview_unavailable_fails_without_delivery(
    synthetic_source: Path,
    tmp_path: Path,
    capsys: pytest.CaptureFixture[str],
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    monkeypatch.setattr(redesign_module, "_preview_tools_available", lambda: False)
    out_dir = tmp_path / "out-no-tools"
    rc, out, err = _run_cli(
        capsys,
        [
            "redesign",
            str(synthetic_source),
            "--out",
            str(out_dir),
            "--style",
            "swiss",
            "--preview",
        ],
    )
    assert rc == 2
    assert out == ""
    assert err.startswith("错误：")
    assert "soffice" in err or "pdftoppm" in err
    assert not out_dir.exists()
    with pytest.raises(RedesignError, match="soffice|pdftoppm"):
        redesign_source(synthetic_source, out_dir, style_id="swiss", preview=True)
    assert not out_dir.exists()


def test_redesign_cli_json_report_and_rerun_replaces_managed(
    synthetic_source: Path, tmp_path: Path, capsys: pytest.CaptureFixture[str]
) -> None:
    out_dir = tmp_path / "cli-out"
    report_copy = tmp_path / "external-report.json"
    rc, out, err = _run_cli(
        capsys,
        [
            "redesign",
            str(synthetic_source),
            "--out",
            str(out_dir),
            "--style",
            "swiss",
            "--canvas",
            "wide",
            "--report",
            str(report_copy),
            "--json",
        ],
    )
    assert rc == 0, err
    assert err == ""
    payload = json.loads(out)
    assert payload["ok"] is True
    assert payload["status"] == "passed"
    assert payload["style_id"] == "swiss"
    assert payload["origin"] == "user_style"
    assert payload["quality_ok"] is True
    assert payload["review_verdict"] == "needs_human"
    assert (out_dir / "report.json").read_bytes() == report_copy.read_bytes()
    assert "城市韧性数据平台" not in out
    assert str(synthetic_source) not in out
    (out_dir / "keep.txt").write_text("keep", encoding="utf-8")
    (out_dir / "preview").mkdir()
    (out_dir / "preview" / "slide-9.png").write_bytes(b"stale")
    (out_dir / "contact-sheet.png").write_bytes(b"stale")
    rc2, out2, err2 = _run_cli(
        capsys,
        ["redesign", str(synthetic_source), "--out", str(out_dir), "--style", "editorial"],
    )
    assert rc2 == 0, err2
    assert "重设计完成" in out2
    assert "质量门通过" in out2
    assert "设计评审" in out2 and "verdict=" in out2
    assert "限制：" in out2
    assert (out_dir / "keep.txt").read_text(encoding="utf-8") == "keep"
    assert not (out_dir / "preview").exists()
    assert not (out_dir / "contact-sheet.png").exists()
    assert _parse_json(out_dir / "report.json")["design"]["render_style"] == "editorial"


def test_redesign_dense_bullet_pagination_preserves_content() -> None:
    items = tuple(f"要点 {index}：指标 {index * 7}%" for index in range(1, 31))
    dense = DeckOutline.from_dict(
        {
            "schema_version": 1,
            "title": "密集要点测试",
            "slides": [
                {"role": "cover", "title": "密集要点测试", "elements": []},
                {
                    "role": "key-points",
                    "title": "超密页面",
                    "elements": [{"kind": "bullets", "items": list(items)}],
                    "notes": "原始备注",
                },
            ],
        }
    )
    adapted, changes = redesign_module._paginate_dense_bullets(dense, 12)
    assert len(adapted.slides) == 4
    assert changes == [{"page": 2, "items": 30, "pages": 3}]
    collected: list[str] = []
    for slide in adapted.slides[1:]:
        assert slide.role == "key-points"
        assert slide.notes == "原始备注"
        assert len(slide.elements) == 1
        collected.extend(slide.elements[0].items)
    assert tuple(collected) == items
    assert adapted.slides[1].title == "超密页面"
    assert adapted.slides[2].title == "超密页面（续2）"
    assert adapted.slides[3].title == "超密页面（续3）"
    again, _ = redesign_module._paginate_dense_bullets(dense, 12)
    assert again.to_dict() == adapted.to_dict()


def test_redesign_outline_extraction_matches_content_outline(
    synthetic_source: Path, tmp_path: Path
) -> None:
    content = outline_from_pptx(synthetic_source)
    out_dir = tmp_path / "out-outline"
    redesign_source(synthetic_source, out_dir, style_id="swiss", canvas="wide")
    stored = _parse_json(out_dir / "outline.json")
    assert stored == content.outline.to_dict()
    assert "provenance" not in stored
    assert "outline" not in stored
    assert set(stored.keys()) >= {"schema_version", "title", "slides"}


def test_redesign_source_inside_out_dir_rejected(synthetic_source: Path, tmp_path: Path) -> None:
    with pytest.raises(RedesignError, match="输出目录不能包含源文件"):
        redesign_source(synthetic_source, synthetic_source.parent, style_id="swiss")


def test_redesign_report_contains_no_paths_or_private_text(
    synthetic_source: Path, tmp_path: Path
) -> None:
    out_dir = tmp_path / "redact-out"
    result = redesign_source(synthetic_source, out_dir, style_id="swiss", canvas="wide")
    report_text = (out_dir / "report.json").read_text(encoding="utf-8")
    assert str(tmp_path) not in report_text
    assert str(out_dir) not in report_text
    assert "/home/" not in report_text
    assert "file://" not in report_text
    assert "城市韧性数据平台" not in report_text
    assert "统计周期 2026 Q1-Q4" not in report_text
    for warning in result.warnings:
        assert "/home/" not in warning
    for item in result.report["limitations"]:
        assert "/home/" not in item

def test_redesign_report_tmp_symlink_preseed_attack_ignored(
    synthetic_source: Path, tmp_path: Path
) -> None:
    shared = tmp_path / "shared"
    shared.mkdir()
    victim = shared / "victim.txt"
    victim.write_bytes(b"victim-secret-content")
    victim.chmod(0o600)
    before_bytes = victim.read_bytes()
    before_mode = victim.stat().st_mode & 0o777
    report_target = shared / "report.json"
    predicted = shared / f".{report_target.name}.redesign-{os.getpid()}.tmp"
    predicted.symlink_to(victim)
    out_dir = tmp_path / "out"
    result = redesign_source(
        synthetic_source,
        out_dir,
        style_id="swiss",
        canvas="wide",
        report_path=report_target,
    )
    assert result.report_json.is_file()
    assert report_target.is_file()
    assert report_target.read_bytes() == (out_dir / "report.json").read_bytes()
    assert (report_target.stat().st_mode & 0o777) == 0o644
    assert victim.read_bytes() == before_bytes
    assert (victim.stat().st_mode & 0o777) == before_mode
    assert predicted.is_symlink()
    unexpected = [
        path.name
        for path in shared.iterdir()
        if path.name not in {"victim.txt", "report.json", predicted.name}
    ]
    assert unexpected == []


def test_redesign_report_tmp_failure_cleanup_preserves_existing_report_and_out(
    synthetic_source: Path,
    tmp_path: Path,
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    shared = tmp_path / "shared"
    shared.mkdir()
    report_target = shared / "report.json"
    report_target.write_bytes(b"old-report")
    report_target.chmod(0o600)
    out_dir = tmp_path / "out-rollback"
    real_replace = os.replace
    state = {"failed": False}

    def flaky_replace(src: Any, dst: Any, *args: Any, **kwargs: Any) -> Any:
        if not state["failed"] and Path(dst) == report_target:
            state["failed"] = True
            raise OSError("simulated report replace failure")
        return real_replace(src, dst, *args, **kwargs)

    monkeypatch.setattr(redesign_module.os, "replace", flaky_replace)
    with pytest.raises(RedesignError) as excinfo:
        redesign_source(
            synthetic_source,
            out_dir,
            style_id="swiss",
            canvas="wide",
            report_path=report_target,
        )
    assert excinfo.value.code == "redesign_output_error"
    assert state["failed"] is True
    assert report_target.read_bytes() == b"old-report"
    assert (report_target.stat().st_mode & 0o777) == 0o600
    assert not out_dir.exists()
    leftovers = [
        path.name
        for path in shared.iterdir()
        if path.name.startswith(f".{report_target.name}.redesign-")
    ]
    assert leftovers == []


def test_redesign_report_temp_creation_is_unique_under_concurrency(tmp_path: Path) -> None:
    source = tmp_path / "source-report.json"
    source.write_bytes(b'{"ok": true}\n')
    target = tmp_path / "nested-report.json"

    def create(_index: int) -> Path:
        return redesign_module._write_report_temp(source, target)

    with ThreadPoolExecutor(max_workers=4) as pool:
        paths = list(pool.map(create, range(4)))
    try:
        assert len({path.name for path in paths}) == 4
        for path in paths:
            assert path.parent == tmp_path
            assert path.is_file() and not path.is_symlink()
            assert path.read_bytes() == source.read_bytes()
            assert (path.stat().st_mode & 0o777) == 0o644
        assert not target.exists()
    finally:
        for path in paths:
            path.unlink(missing_ok=True)

@dataclass
class _MetaSlideElement(SlideElement):
    metadata: str = "element-meta"


@dataclass
class _MetaSlideSpec(SlideSpec):
    slide_meta: str = "slide-meta"


@dataclass
class _MetaDeckOutline(DeckOutline):
    deck_meta: str = "deck-meta"


def test_redesign_report_overwrite_cleans_backup_dir_no_hidden_leftovers(
    synthetic_source: Path, tmp_path: Path
) -> None:
    shared = tmp_path / "shared"
    shared.mkdir()
    report_target = shared / "report.json"
    report_target.write_bytes(b"old-report-content")
    report_target.chmod(0o600)
    out_dir = tmp_path / "out-overwrite"
    redesign_source(
        synthetic_source,
        out_dir,
        style_id="swiss",
        canvas="wide",
        report_path=report_target,
    )
    assert report_target.read_bytes() == (out_dir / "report.json").read_bytes()
    assert (report_target.stat().st_mode & 0o777) == 0o644
    hidden = [
        path.name
        for path in shared.iterdir()
        if path.name.startswith(f".{report_target.name}.redesign-")
    ]
    assert hidden == []
    assert sorted(path.name for path in shared.iterdir()) == ["report.json"]


def test_redesign_report_restore_failure_preserves_backup_dir(
    synthetic_source: Path,
    tmp_path: Path,
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    shared = tmp_path / "shared"
    shared.mkdir()
    report_target = shared / "report.json"
    report_target.write_bytes(b"old-report-preserve")
    out_dir = tmp_path / "out-restore-fail"
    real_replace = os.replace
    state = {"final_failed": False, "restore_failed": False}

    def flaky_replace(src: Any, dst: Any, *args: Any, **kwargs: Any) -> Any:
        if not state["final_failed"] and Path(dst) == report_target:
            state["final_failed"] = True
            raise OSError("simulated final report replace failure")
        src_path = Path(src)
        if (
            state["final_failed"]
            and not state["restore_failed"]
            and Path(dst) == report_target
            and src_path.name == report_target.name
            and ".redesign-bak-" in src_path.parent.name
        ):
            state["restore_failed"] = True
            raise OSError("simulated backup restore failure")
        return real_replace(src, dst, *args, **kwargs)

    monkeypatch.setattr(redesign_module.os, "replace", flaky_replace)
    with pytest.raises(RedesignError) as excinfo:
        redesign_source(
            synthetic_source,
            out_dir,
            style_id="swiss",
            canvas="wide",
            report_path=report_target,
        )
    assert excinfo.value.code == "redesign_output_error"
    assert state == {"final_failed": True, "restore_failed": True}
    assert not out_dir.exists()
    backup_dirs = [
        path
        for path in shared.iterdir()
        if path.name.startswith(f".{report_target.name}.redesign-bak-")
    ]
    assert len(backup_dirs) == 1
    assert (backup_dirs[0] / report_target.name).read_bytes() == b"old-report-preserve"


class _FakeNative:
    def __init__(self, report: Any) -> None:
        self.report = report


def test_redesign_hard_gate_missing_or_invalid_gates_blocks(
    synthetic_source: Path,
    tmp_path: Path,
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    base_gates = {
        "static_ok": True,
        "ooxml_ok": True,
        "semantic_ok": True,
        "adapter_policy_ok": True,
        "editability_ok": True,
    }
    cases: list[tuple[str, Any]] = [
        ("missing-gates", {}),
        ("non-mapping-gates", {"gates": ["static_ok"]}),
        (
            "missing-editability-gate",
            {"gates": {k: v for k, v in base_gates.items() if k != "editability_ok"}},
        ),
        ("false-editability-gate", {"gates": {**base_gates, "editability_ok": False}}),
        ("false-static-gate", {"gates": {**base_gates, "static_ok": False}}),
        ("non-mapping-report", ["bad"]),
    ]
    for label, report in cases:
        monkeypatch.setattr(
            redesign_module,
            "convert_html_to_native",
            lambda *args, _report=report, **kwargs: _FakeNative(_report),
        )
        out_dir = tmp_path / f"out-{label}"
        with pytest.raises(RedesignError) as excinfo:
            redesign_source(synthetic_source, out_dir, style_id="swiss", canvas="wide")
        assert excinfo.value.code == "quality_gate_failed", label
        assert not out_dir.exists(), label


def test_redesign_cli_hard_gate_failure_rc2_no_delivery(
    synthetic_source: Path,
    tmp_path: Path,
    capsys: pytest.CaptureFixture[str],
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    fake_report = {
        "gates": {
            "static_ok": True,
            "ooxml_ok": True,
            "semantic_ok": True,
            "adapter_policy_ok": True,
            "editability_ok": False,
        }
    }
    monkeypatch.setattr(
        redesign_module,
        "convert_html_to_native",
        lambda *args, **kwargs: _FakeNative(fake_report),
    )
    out_dir = tmp_path / "cli-gate-fail"
    rc, out, err = _run_cli(
        capsys,
        ["redesign", str(synthetic_source), "--out", str(out_dir), "--style", "swiss"],
    )
    assert rc == 2
    assert out == ""
    assert err.startswith("错误：")
    assert "editability_ok" in err or "质量门" in err
    assert not out_dir.exists()


def test_redesign_quality_ok_false_report_blocks_before_write(
    synthetic_source: Path,
    tmp_path: Path,
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    real_build = redesign_module._build_report

    def bad_build(**kwargs: Any) -> dict[str, Any]:
        report = real_build(**kwargs)
        report["quality"]["ok"] = False
        report["status"] = "failed"
        return report

    monkeypatch.setattr(redesign_module, "_build_report", bad_build)
    out_dir = tmp_path / "out-quality-false"
    with pytest.raises(RedesignError) as excinfo:
        redesign_source(synthetic_source, out_dir, style_id="swiss", canvas="wide")
    assert excinfo.value.code == "quality_gate_failed"
    assert not out_dir.exists()


def test_redesign_pagination_preserves_subclass_extra_fields() -> None:
    items = tuple(f"要点 {index}" for index in range(1, 16))
    dense = _MetaDeckOutline(
        title="字段保留测试",
        subtitle="副标题",
        author="作者",
        deck_meta="deck-extra",
        slides=(
            _MetaSlideSpec(
                role="cover",
                title="封面",
                subtitle="封面副标题",
                action_title="封面 action",
                kicker="封面 kicker",
                notes="封面备注",
                slide_meta="cover-extra",
                elements=(),
            ),
            _MetaSlideSpec(
                role="key-points",
                title="超密页面",
                subtitle="页副标题",
                action_title="页 action",
                kicker="页 kicker",
                notes="原始备注",
                slide_meta="dense-slide-extra",
                elements=(
                    _MetaSlideElement(
                        kind="bullets",
                        title="元素标题",
                        text="元素导语",
                        caption="元素说明",
                        items=items,
                        metadata="dense-element-extra",
                    ),
                ),
            ),
        ),
    )
    adapted, changes = redesign_module._paginate_dense_bullets(dense, 8)
    assert isinstance(adapted, _MetaDeckOutline)
    assert adapted.deck_meta == "deck-extra"
    assert adapted.subtitle == "副标题"
    assert adapted.author == "作者"
    assert changes == [{"page": 2, "items": 15, "pages": 2}]
    assert len(adapted.slides) == 3
    assert isinstance(adapted.slides[0], _MetaSlideSpec)
    assert adapted.slides[0].slide_meta == "cover-extra"
    collected: list[str] = []
    for density_idx, slide in enumerate(adapted.slides[1:], start=1):
        assert isinstance(slide, _MetaSlideSpec)
        assert slide.role == "key-points"
        assert slide.slide_meta == "dense-slide-extra"
        assert slide.subtitle == "页副标题"
        assert slide.action_title == "页 action"
        assert slide.kicker == "页 kicker"
        assert slide.notes == "原始备注"
        assert len(slide.elements) == 1
        element = slide.elements[0]
        assert isinstance(element, _MetaSlideElement)
        assert element.metadata == "dense-element-extra"
        assert element.title == "元素标题"
        assert element.text == "元素导语"
        assert element.caption == "元素说明"
        assert slide.title == ("超密页面" if density_idx == 1 else "超密页面（续2）")
        collected.extend(element.items)
    assert tuple(collected) == items


def test_redesign_deck_zip_is_canonical_and_time_stable(
    synthetic_source: Path, tmp_path: Path
) -> None:
    out_dir = tmp_path / "out-canonical"
    redesign_source(synthetic_source, out_dir, style_id="swiss", canvas="wide")
    with zipfile.ZipFile(out_dir / "deck.pptx") as archive:
        infos = archive.infolist()
        names = [info.filename for info in infos]
        assert names == sorted(names)
        assert "[Content_Types].xml" in names
        assert all(info.date_time == (1980, 1, 1, 0, 0, 0) for info in infos)
        assert archive.testzip() is None
    deck_sha = _sha(out_dir / "deck.pptx")
    assert _parse_json(out_dir / "conversion-report.json")["output_sha256"] == deck_sha
    assert _parse_json(out_dir / "report.json")["artifacts"]["deck"]["sha256"] == deck_sha
    assert _parse_json(out_dir / "report.json")["conversion"]["output_sha256"] == deck_sha

    payloads = {
        "[Content_Types].xml": b"<Types/>",
        "a.txt": b"alpha",
        "b.txt": b"beta",
    }

    def build_raw(path: Path, order: list[str], timestamp: tuple[int, ...]) -> None:
        with zipfile.ZipFile(path, "w", compression=zipfile.ZIP_DEFLATED) as archive:
            for name in order:
                info = zipfile.ZipInfo(name, date_time=timestamp)
                info.compress_type = zipfile.ZIP_DEFLATED
                archive.writestr(info, payloads[name])

    first = tmp_path / "first.pptx"
    second = tmp_path / "second.pptx"
    build_raw(first, ["b.txt", "[Content_Types].xml", "a.txt"], (2019, 5, 6, 7, 8, 9))
    build_raw(second, ["a.txt", "b.txt", "[Content_Types].xml"], (2026, 12, 26, 22, 10, 0))
    first_sha = redesign_module._canonicalize_pptx_zip(first)
    second_sha = redesign_module._canonicalize_pptx_zip(second)
    assert first.read_bytes() == second.read_bytes()
    assert first_sha == second_sha == _sha(first)
    with zipfile.ZipFile(first) as archive:
        assert archive.namelist() == ["[Content_Types].xml", "a.txt", "b.txt"]
        assert all(info.date_time == (1980, 1, 1, 0, 0, 0) for info in archive.infolist())
        assert archive.read("a.txt") == b"alpha"

def test_redesign_cli_argument_errors_return_rc2_without_systemexit(
    synthetic_source: Path, tmp_path: Path, capsys: pytest.CaptureFixture[str]
) -> None:
    cases: list[tuple[list[str], Path | None]] = [
        (
            [
                "redesign",
                str(synthetic_source),
                "--out",
                str(tmp_path / "bad-style"),
                "--style",
                "unknown",
            ],
            tmp_path / "bad-style",
        ),
        (
            [
                "redesign",
                str(synthetic_source),
                "--out",
                str(tmp_path / "bad-canvas"),
                "--canvas",
                "square",
            ],
            tmp_path / "bad-canvas",
        ),
        (
            [
                "redesign",
                str(synthetic_source),
                "--out",
                str(tmp_path / "bad-dpi"),
                "--dpi",
                "abc",
            ],
            tmp_path / "bad-dpi",
        ),
        (
            [
                "redesign",
                str(synthetic_source),
                "--out",
                str(tmp_path / "range-dpi"),
                "--dpi",
                "999",
            ],
            tmp_path / "range-dpi",
        ),
        (
            [
                "redesign",
                str(synthetic_source),
                "--out",
                str(tmp_path / "bad-profile"),
                "--profile",
                "unknown",
            ],
            tmp_path / "bad-profile",
        ),
        (
            ["redesign", str(synthetic_source), "--style", "swiss"],
            None,
        ),
    ]
    for argv, out_dir in cases:
        rc, out, err = _run_cli(capsys, argv)
        assert rc == 2, argv
        assert out == "", argv
        assert err.startswith("错误："), (argv, err)
        assert "usage:" not in err, (argv, err)
        if out_dir is not None:
            assert not out_dir.exists(), argv


def test_redesign_commit_failure_cleans_newly_created_parent_dirs(
    synthetic_source: Path, tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    root = tmp_path / "newparent"
    out_dir = root / "nested" / "out"
    report_target = root / "nested" / "report.json"
    real_replace = os.replace
    state = {"failed": False}

    def flaky_replace(src: Any, dst: Any, *args: Any, **kwargs: Any) -> Any:
        if not state["failed"] and Path(dst) == report_target:
            state["failed"] = True
            raise OSError("simulated report replace failure")
        return real_replace(src, dst, *args, **kwargs)

    monkeypatch.setattr(redesign_module.os, "replace", flaky_replace)
    with pytest.raises(RedesignError) as excinfo:
        redesign_source(
            synthetic_source,
            out_dir,
            style_id="swiss",
            canvas="wide",
            report_path=report_target,
        )
    assert excinfo.value.code == "redesign_output_error"
    assert state["failed"] is True
    assert not root.exists()


def test_redesign_template_read_only_protected(
    synthetic_source: Path,
    tmp_path: Path,
    capsys: pytest.CaptureFixture[str],
) -> None:
    template = tmp_path / "template.pptx"
    template.write_bytes(synthetic_source.read_bytes())
    original = template.read_bytes()
    out_dir = tmp_path / "out-report-template"
    with pytest.raises(RedesignError) as excinfo:
        redesign_source(
            synthetic_source,
            out_dir,
            style_id="swiss",
            template_path=template,
            report_path=template,
        )
    assert excinfo.value.code == "redesign_output_invalid"
    assert template.read_bytes() == original
    assert not out_dir.exists()
    out_contains = tmp_path / "out-contains-template"
    out_contains.mkdir()
    managed_template = out_contains / "deck.pptx"
    managed_template.write_bytes(original)
    with pytest.raises(RedesignError) as excinfo2:
        redesign_source(
            synthetic_source,
            out_contains,
            style_id="swiss",
            template_path=managed_template,
        )
    assert excinfo2.value.code == "redesign_output_contains_template"
    assert managed_template.read_bytes() == original
    assert not (out_contains / "deck.html").exists()
    cli_out = tmp_path / "out-cli-template-report"
    rc, out, err = _run_cli(
        capsys,
        [
            "redesign",
            str(synthetic_source),
            "--out",
            str(cli_out),
            "--style",
            "swiss",
            "--template",
            str(template),
            "--report",
            str(template),
        ],
    )
    assert rc == 2
    assert out == ""
    assert err.startswith("错误：")
    assert template.read_bytes() == original
    assert not cli_out.exists()


def test_redesign_design_review_json_is_redacted_from_paths_and_secrets(
    synthetic_source: Path,
    tmp_path: Path,
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    real_review = redesign_module.review_deck
    leaked_path = f"{tmp_path}/private/source.pptx"
    leaked_token = "sk-abcdefghijklmnop1234"

    def wrapped_review(pptx: Path, *, profile: Any = None, **kwargs: Any) -> Any:
        review = real_review(pptx, profile=profile, **kwargs)
        finding = ReviewFinding(
            severity="warning",
            dimension="content",
            rule_id="SLOP001",
            message=f"泄漏路径 {leaked_path} 与密钥 {leaked_token}",
            actionable_fix="移除 token=supersecret123456 并检查 /home/private/file.txt",
            page=1,
            evidence="Bearer abcdefghijklmnopqrstuvwxyz",
        )
        return dataclass_replace(review, findings=[*review.findings, finding])

    monkeypatch.setattr(redesign_module, "review_deck", wrapped_review)
    out_dir = tmp_path / "out-redacted-review"
    redesign_source(synthetic_source, out_dir, style_id="swiss", canvas="wide")
    review_text = (out_dir / "design-review.json").read_text(encoding="utf-8")
    assert str(tmp_path) not in review_text
    assert leaked_path not in review_text
    assert leaked_token not in review_text
    assert "supersecret123456" not in review_text
    assert "abcdefghijklmnopqrstuvwxyz" not in review_text
    assert "<redacted-path>" in review_text
    assert "<redacted-secret>" in review_text
    loaded = load_review_json(out_dir / "design-review.json")
    assert loaded.verdict in ("needs_human", "fail")
    assert loaded.appendix is not None

def test_redesign_out_backup_preserved_on_restore_failure(
    synthetic_source: Path,
    tmp_path: Path,
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    out_dir = tmp_path / "existing-out"
    out_dir.mkdir()
    old_deck = b"old-deck-bytes"
    old_html = b"old-html-bytes"
    (out_dir / "deck.pptx").write_bytes(old_deck)
    (out_dir / "deck.html").write_bytes(old_html)
    report_target = tmp_path / "external-report.json"
    real_replace = os.replace
    state = {"final_failed": False, "restore_failed": False}

    def flaky_replace(src: Any, dst: Any, *args: Any, **kwargs: Any) -> Any:
        src_path = Path(src)
        dst_path = Path(dst)
        if not state["final_failed"] and dst_path == report_target:
            state["final_failed"] = True
            raise OSError("simulated final report replace failure")
        if (
            state["final_failed"]
            and not state["restore_failed"]
            and dst_path == out_dir / "deck.pptx"
            and ".redesign-backup-" in src_path.parent.name
        ):
            state["restore_failed"] = True
            raise OSError("simulated out backup restore failure")
        return real_replace(src, dst, *args, **kwargs)

    monkeypatch.setattr(redesign_module.os, "replace", flaky_replace)
    with pytest.raises(RedesignError) as excinfo:
        redesign_source(
            synthetic_source,
            out_dir,
            style_id="swiss",
            canvas="wide",
            report_path=report_target,
        )
    assert state == {"final_failed": True, "restore_failed": True}
    backup_dirs = [
        path for path in tmp_path.iterdir() if path.name.startswith(".redesign-backup-")
    ]
    assert len(backup_dirs) == 1
    preserved = backup_dirs[0] / "deck.pptx"
    assert preserved.read_bytes() == old_deck
    assert str(backup_dirs[0]) in str(excinfo.value)
    assert not report_target.exists()


def test_redesign_success_cleans_out_and_report_backup_dirs(
    synthetic_source: Path, tmp_path: Path
) -> None:
    out_dir = tmp_path / "existing-out"
    out_dir.mkdir()
    (out_dir / "deck.pptx").write_bytes(b"old-deck")
    (out_dir / "deck.html").write_bytes(b"old-html")
    (out_dir / "report.json").write_bytes(b"old-report-package")
    (out_dir / "keep.txt").write_text("keep", encoding="utf-8")
    report_target = tmp_path / "existing-report.json"
    report_target.write_bytes(b"old-external-report")
    result = redesign_source(
        synthetic_source,
        out_dir,
        style_id="swiss",
        canvas="wide",
        report_path=report_target,
    )
    assert result.deck_pptx.read_bytes().startswith(b"PK")
    assert (out_dir / "keep.txt").read_text(encoding="utf-8") == "keep"
    assert report_target.read_bytes() == (out_dir / "report.json").read_bytes()
    hidden = [
        path.name
        for path in tmp_path.iterdir()
        if path.name.startswith(".redesign-")
        or path.name.startswith(f".{report_target.name}.redesign-")
    ]
    assert hidden == []


def test_redesign_empty_out_path_rejected_without_cwd_writes(
    synthetic_source: Path,
    tmp_path: Path,
    capsys: pytest.CaptureFixture[str],
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    cwd = tmp_path / "cwd"
    cwd.mkdir()
    monkeypatch.chdir(cwd)
    for bad in ("", "   "):
        with pytest.raises(RedesignError) as excinfo:
            redesign_source(synthetic_source, bad, style_id="swiss")
        assert excinfo.value.code == "redesign_output_invalid"
        assert list(cwd.iterdir()) == []
        rc, out, err = _run_cli(
            capsys,
            ["redesign", str(synthetic_source), "--out", bad, "--style", "swiss"],
        )
        assert rc == 2
        assert out == ""
        assert err.startswith("错误：")
        assert list(cwd.iterdir()) == []
    resolved_out, resolved_report = redesign_module._resolve_out_paths(
        synthetic_source, ".", None
    )
    assert resolved_out == Path(".")
    assert resolved_report is None
    explicit = redesign_source(synthetic_source, ".", style_id="swiss", canvas="wide")
    assert explicit.deck_pptx.is_file()
    assert (cwd / "deck.pptx").is_file()
    assert (cwd / "report.json").is_file()
    assert json.loads((cwd / "report.json").read_text(encoding="utf-8"))["status"] == "passed"


def test_redesign_write_package_files_signature_has_no_render_style_id() -> None:
    parameters = inspect.signature(redesign_module._write_package_files).parameters
    assert "render_style_id" not in parameters
