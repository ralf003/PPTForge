"""AESTH-009：模板/源稿品牌 tokens 注入（HTML / snapshot / 原生 PPTX）回归测试。"""

from __future__ import annotations

import hashlib
import json
import xml.etree.ElementTree as ET
import zipfile
from pathlib import Path
from typing import Any

import pytest
from pptx import Presentation
from pptx.util import Inches, Pt

from pptforge import cli
from pptforge.design.editability import design_source_allowed_font_families
from pptforge.design.errors import DesignValidationError
from pptforge.design.html_native import convert_html_to_native
from pptforge.design.html_template import (
    DeckOutline,
    SlideElement,
    SlideSpec,
    outline_to_snapshot,
    render_html_deck,
    resolve_brand_injection,
)
from pptforge.design.redesign import redesign_source
from pptforge.design.stylepacks import get_stylepack
from pptforge.design.template import resolve_design_source
from pptforge.design.tokens import contrast_ratio

_A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"
STYLES: tuple[str, ...] = ("editorial", "swiss", "technical")
TEMPLATE_SLOTS: dict[str, str] = {
    "lt1": "F5F1E8",
    "lt2": "FFFFFF",
    "dk1": "112233",
    "dk2": "445566",
    "accent1": "0F5C99",
    "accent2": "8A1C1C",
    "accent5": "CCCCCC",
}
SOURCE_SLOTS: dict[str, str] = {
    "lt1": "FFFFFF",
    "lt2": "F3F4F6",
    "dk1": "111111",
    "dk2": "374151",
    "accent1": "7C3AED",
    "accent2": "0F766E",
    "accent5": "9CA3AF",
}
TEMPLATE_PALETTE: dict[str, str] = {
    "background": "F5F1E8",
    "surface": "FFFFFF",
    "panel": "445566",
    "ink": "112233",
    "muted": "445566",
    "accent": "0F5C99",
    "accent_alt": "8A1C1C",
    "on_accent": "F5F1E8",
    "rule": "CCCCCC",
}
TEMPLATE_FONT = "Microsoft YaHei UI"
SOURCE_FONT = "微软雅黑"


def _sha(path: Path) -> str:
    return hashlib.sha256(path.read_bytes()).hexdigest()


def _read_json(path: Path) -> dict[str, Any]:
    payload = json.loads(path.read_text(encoding="utf-8"))
    assert isinstance(payload, dict)
    return payload


def _brand_payload(
    palette: dict[str, str], *, width_in: float = 16.0, height_in: float = 9.0
) -> dict[str, Any]:
    return {
        "palette": palette,
        "fonts": {
            "body": "Microsoft YaHei",
            "display": "Microsoft YaHei",
            "mono": "Microsoft YaHei",
            "allowed": [
                "Microsoft YaHei",
                "Microsoft YaHei UI",
                "微软雅黑",
                "微软雅黑 UI",
            ],
            "fallbacks": ["Microsoft YaHei UI"],
            "strategy": "test brand font strategy",
        },
        "canvas_width_in": width_in,
        "canvas_height_in": height_in,
    }


def _rewrite_theme(
    pptx_path: Path,
    *,
    slots: dict[str, str],
    font: str,
    theme_name: str = "Brand Theme",
) -> None:
    with zipfile.ZipFile(pptx_path) as archive:
        infos = archive.infolist()
        payload = {info.filename: archive.read(info.filename) for info in infos}
    theme_names = [
        name
        for name in payload
        if name.startswith("ppt/theme/") and name.endswith(".xml")
    ]
    assert theme_names
    root = ET.fromstring(payload[theme_names[0]])
    root.set("name", theme_name)
    ns = {"a": _A_NS}
    clr = root.find(".//a:clrScheme", ns)
    assert clr is not None
    for slot, value in slots.items():
        element = clr.find(f"a:{slot}", ns)
        assert element is not None
        for child in list(element):
            element.remove(child)
        srgb = ET.SubElement(element, f"{{{_A_NS}}}srgbClr")
        srgb.set("val", value)
    font_scheme = root.find(".//a:fontScheme", ns)
    assert font_scheme is not None
    for which in ("majorFont", "minorFont"):
        node = font_scheme.find(f"a:{which}", ns)
        assert node is not None
        for tag in ("latin", "ea", "cs"):
            element = node.find(f"a:{tag}", ns)
            if element is None:
                element = ET.SubElement(node, f"{{{_A_NS}}}{tag}")
            element.set("typeface", font)
    payload[theme_names[0]] = ET.tostring(root, xml_declaration=True, encoding="UTF-8")
    tmp = pptx_path.with_suffix(".tmp")
    with zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as archive:
        for info in infos:
            archive.writestr(info, payload[info.filename])
    tmp.replace(pptx_path)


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
) -> None:
    box = slide.shapes.add_textbox(
        Inches(left), Inches(top), Inches(width), Inches(height)
    )
    frame = box.text_frame
    frame.word_wrap = True
    for index, line in enumerate(lines):
        paragraph = frame.paragraphs[0] if index == 0 else frame.add_paragraph()
        run = paragraph.add_run()
        run.text = line
        run.font.size = Pt(size)
        run.font.bold = bold
        run.font.name = "Microsoft YaHei"


def _build_source(
    path: Path,
    *,
    width_in: float = 13.333,
    height_in: float = 7.5,
    brand: bool = False,
) -> Path:
    prs = Presentation()
    prs.slide_width = Inches(width_in)
    prs.slide_height = Inches(height_in)
    prs.core_properties.title = "城市韧性年度复盘"
    prs.core_properties.author = "测试作者"
    blank = prs.slide_layouts[6]

    cover = prs.slides.add_slide(blank)
    _add_text_lines(
        cover, ["城市韧性年度复盘"], left=0.8, top=1.2, width=8.5, height=1.0, size=36, bold=True
    )
    _add_text_lines(
        cover, ["2026 年度复盘"], left=0.8, top=2.5, width=8.5, height=0.6, size=20
    )
    cover.notes_slide.notes_text_frame.text = "封面备注"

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
    content.notes_slide.notes_text_frame.text = "口径：统计周期 2026 Q1-Q4"

    summary = prs.slides.add_slide(blank)
    _add_text_lines(
        summary, ["下一步行动"], left=0.8, top=0.6, width=8.5, height=0.8, size=32, bold=True
    )
    _add_text_lines(
        summary,
        ["扩展至 20 个业务域", "引用来源：年度审计报告"],
        left=0.8,
        top=1.8,
        width=8.5,
        height=1.8,
        size=20,
    )
    summary.notes_slide.notes_text_frame.text = "行动项待评审"

    prs.save(str(path))
    if brand:
        _rewrite_theme(path, slots=SOURCE_SLOTS, font=SOURCE_FONT, theme_name="Source Brand")
    return path


def _build_template(
    path: Path,
    *,
    width_in: float = 16.0,
    height_in: float = 9.0,
    slots: dict[str, str] | None = None,
    font: str = TEMPLATE_FONT,
    theme_name: str = "Template Brand",
) -> Path:
    prs = Presentation()
    prs.slide_width = Inches(width_in)
    prs.slide_height = Inches(height_in)
    prs.core_properties.title = "品牌模板"
    prs.save(str(path))
    _rewrite_theme(
        path,
        slots=TEMPLATE_SLOTS if slots is None else slots,
        font=font,
        theme_name=theme_name,
    )
    return path


def _sample_outline() -> DeckOutline:
    return DeckOutline(
        title="品牌注入验证",
        author="QA",
        slides=(
            SlideSpec(role="cover", title="品牌注入验证", subtitle="模板/源稿 tokens"),
            SlideSpec(
                role="content",
                title="核心发现",
                elements=(
                    SlideElement(
                        kind="bullets",
                        items=("响应时间下降 35%", "覆盖 12 个业务域", "可用性 99.95%"),
                    ),
                ),
                notes="核心口径备注",
            ),
            SlideSpec(
                role="summary",
                title="下一步行动",
                elements=(
                    SlideElement(kind="bullets", items=("扩展至 20 个业务域",)),
                    SlideElement(kind="callout", text="以数据驱动持续改进"),
                ),
                notes="总结备注",
            ),
        ),
    )


def _slide_xml(pptx_path: Path) -> str:
    with zipfile.ZipFile(pptx_path) as archive:
        chunks = [
            archive.read(name).decode("utf-8", "ignore")
            for name in archive.namelist()
            if name.startswith("ppt/slides/slide") and name.endswith(".xml")
        ]
    return "\n".join(chunks)


def _all_slide_text(pptx_path: Path) -> tuple[str, list[str]]:
    prs = Presentation(str(pptx_path))
    chunks: list[str] = []
    notes: list[str] = []
    for slide in prs.slides:
        for shape in slide.shapes:
            if shape.has_text_frame:
                chunks.append(shape.text_frame.text)
        notes.append(slide.notes_slide.notes_text_frame.text if slide.has_notes_slide else "")
    return "\n".join(chunks), notes


def test_template_brand_tokens_inject_into_html_snapshot_and_native_pptx(tmp_path: Path) -> None:
    source = _build_source(tmp_path / "source.pptx")
    template = _build_template(tmp_path / "brand_template.pptx")
    before = _sha(template)
    out_dir = tmp_path / "out-template"
    result = redesign_source(
        source, out_dir, template_path=template, style_id="swiss"
    )
    report = _read_json(out_dir / "report.json")
    assert report["design"]["origin"] == "user_template"
    assert report["design"]["render_style"] == "swiss"
    assert report["design"]["profile_id"] == "consulting"
    assert report["design"]["canvas"] == {
        "mode": "custom",
        "width_in": 16.0,
        "height_in": 9.0,
    }
    source_tokens = report["design"]["design_source"]["tokens"]
    assert source_tokens["palette"]["accent"] == TEMPLATE_SLOTS["accent1"]
    assert source_tokens["palette"]["background"] == TEMPLATE_SLOTS["lt1"]
    injection = report["design"]["brand_injection"]
    assert injection["applied"] is True
    assert injection["origin"] == "user_template"
    assert injection["palette_source"] == "brand"
    assert injection["palette"]["accent"] == "#" + TEMPLATE_SLOTS["accent1"]
    assert injection["palette"]["background"] == "#" + TEMPLATE_SLOTS["lt1"]
    assert injection["font_families"] == {
        "display": TEMPLATE_FONT,
        "body": TEMPLATE_FONT,
        "mono": TEMPLATE_FONT,
    }
    assert injection["canvas"]["applied"] is True
    assert injection["canvas"]["width_in"] == 16.0
    assert injection["canvas"]["height_in"] == 9.0
    assert report["quality"]["ok"] is True
    assert report["quality"]["editability"]["fonts"] == [TEMPLATE_FONT]
    assert result.deck_pptx.is_file()

    html = (out_dir / "deck.html").read_text(encoding="utf-8")
    for token, value in (
        ("background", TEMPLATE_SLOTS["lt1"]),
        ("surface", TEMPLATE_SLOTS["lt2"]),
        ("ink", TEMPLATE_SLOTS["dk1"]),
        ("accent", TEMPLATE_SLOTS["accent1"]),
        ("accent-alt", TEMPLATE_SLOTS["accent2"]),
    ):
        assert f"--color-{token}: #{value};" in html
    assert f'--font-display: "{TEMPLATE_FONT}"' in html
    assert f'--font-body: "{TEMPLATE_FONT}"' in html
    assert f'--font-mono: "{TEMPLATE_FONT}"' in html
    assert 'data-pptf-brand-origin="user_template"' in html
    assert 'data-pptf-brand-palette="brand"' in html
    assert 'data-pptf-canvas-width-in="16"' in html
    assert 'data-pptf-canvas-height-in="9"' in html
    assert 'data-pptf-style="swiss"' in html

    outline = DeckOutline.from_dict(_read_json(out_dir / "outline.json"))
    design_source = resolve_design_source(template_path=template)
    snapshot = outline_to_snapshot(outline, "swiss", brand_tokens=design_source)
    assert snapshot["pages"][0]["background"] == "#" + TEMPLATE_SLOTS["lt1"]
    blocks = [
        block
        for page in snapshot["pages"]
        for block in page["text_blocks"]
    ]
    assert blocks
    assert all(block["font_family"] == TEMPLATE_FONT for block in blocks)
    assert any(block["color"] == "#" + TEMPLATE_SLOTS["dk1"] for block in blocks)
    fills = [shape.get("fill") for page in snapshot["pages"] for shape in page["shapes"]]
    assert "#" + TEMPLATE_SLOTS["accent1"] in fills

    prs = Presentation(str(out_dir / "deck.pptx"))
    assert prs.slide_width == Inches(16)
    assert prs.slide_height == Inches(9)
    slide_xml = _slide_xml(out_dir / "deck.pptx")
    for value in (
        TEMPLATE_SLOTS["lt1"],
        TEMPLATE_SLOTS["dk1"],
        TEMPLATE_SLOTS["accent1"],
    ):
        assert value in slide_xml.upper()
    assert f'typeface="{TEMPLATE_FONT}"' in slide_xml
    assert slide_xml.count(f'typeface="{TEMPLATE_FONT}"') >= 3
    texts, notes = _all_slide_text(out_dir / "deck.pptx")
    assert "故障响应时间下降 35%" in texts
    assert "扩展至 20 个业务域" in texts
    assert len(notes) == len(outline.slides) and all(notes)
    assert _sha(template) == before

    report_text = (out_dir / "report.json").read_text(encoding="utf-8")
    review_text = (out_dir / "design-review.json").read_text(encoding="utf-8")
    for text in (report_text, review_text):
        assert str(tmp_path) not in text
        assert str(template) not in text
        assert template.name not in text
        assert "/home/" not in text
    assert "故障响应时间下降 35%" not in report_text


def test_template_priority_over_explicit_style_and_source_brand(tmp_path: Path) -> None:
    source = _build_source(tmp_path / "branded_source.pptx", brand=True)
    template = _build_template(tmp_path / "branded_template.pptx")
    out_dir = tmp_path / "out-template-style-source"
    redesign_source(
        source,
        out_dir,
        template_path=template,
        style_id="technical",
        canvas=None,
    )
    report = _read_json(out_dir / "report.json")
    assert report["design"]["origin"] == "user_template"
    assert report["design"]["render_style"] == "technical"
    assert report["design"]["canvas"]["width_in"] == 16.0
    injection = report["design"]["brand_injection"]
    assert injection["palette"]["accent"] == "#" + TEMPLATE_SLOTS["accent1"]
    assert injection["palette"]["accent"] != "#" + SOURCE_SLOTS["accent1"]
    technical_accent = get_stylepack("technical").tokens.palette["accent"]
    assert injection["palette"]["accent"] != "#" + technical_accent
    assert injection["font_families"]["body"] == TEMPLATE_FONT
    html = (out_dir / "deck.html").read_text(encoding="utf-8")
    assert 'data-pptf-style="technical"' in html
    assert f"--color-accent: #{TEMPLATE_SLOTS['accent1']};" in html
    assert ("#" + SOURCE_SLOTS["accent1"]) not in html
    assert 'data-pptf-role="frame"' in html
    assert "--font-display: \"Microsoft YaHei UI\"" in html
    codes = {notice["code"] for notice in report["design"]["notices"]}
    assert "DS006" in codes and "DS007" in codes

    explicit = tmp_path / "out-explicit-style"
    redesign_source(source, explicit, style_id="editorial")
    explicit_report = _read_json(explicit / "report.json")
    assert explicit_report["design"]["origin"] == "user_style"
    assert explicit_report["design"]["render_style"] == "editorial"
    assert explicit_report["design"]["canvas"] == {
        "mode": "wide",
        "width_in": 20.0,
        "height_in": 11.25,
    }
    assert explicit_report["design"]["brand_injection"]["applied"] is False
    assert explicit_report["design"]["brand_injection"]["palette_source"] == "stylepack"
    editorial_html = (explicit / "deck.html").read_text(encoding="utf-8")
    editorial_accent = get_stylepack("editorial").tokens.palette["accent"]
    assert f"--color-accent: #{editorial_accent};" in editorial_html
    assert ("#" + SOURCE_SLOTS["accent1"]) not in editorial_html
    explicit_source = resolve_design_source(
        source_deck_path=source, style_id="editorial"
    )
    snap = outline_to_snapshot(_sample_outline(), "editorial", brand_tokens=explicit_source)
    editorial_bg = get_stylepack("editorial").tokens.palette["background"]
    assert snap["pages"][0]["background"] == "#" + editorial_bg


def test_source_brand_injection_and_preset_fallback(tmp_path: Path) -> None:
    branded = _build_source(tmp_path / "branded.pptx", brand=True)
    out_dir = tmp_path / "out-source-brand"
    redesign_source(branded, out_dir)
    report = _read_json(out_dir / "report.json")
    assert report["design"]["origin"] == "source_theme"
    assert report["design"]["render_style"] == "swiss"
    assert report["design"]["canvas"] == {
        "mode": "standard",
        "width_in": 13.333,
        "height_in": 7.5,
    }
    injection = report["design"]["brand_injection"]
    assert injection["applied"] is True
    assert injection["origin"] == "source_theme"
    assert injection["palette_source"] == "brand"
    assert injection["palette"]["accent"] == "#" + SOURCE_SLOTS["accent1"]
    assert injection["palette"]["background"] == "#" + SOURCE_SLOTS["lt1"]
    assert injection["font_families"]["body"] == SOURCE_FONT
    html = (out_dir / "deck.html").read_text(encoding="utf-8")
    assert f"--color-accent: #{SOURCE_SLOTS['accent1']};" in html
    assert f"--color-background: #{SOURCE_SLOTS['lt1']};" in html
    assert f'--font-body: "{SOURCE_FONT}"' in html
    assert 'data-pptf-brand-origin="source_theme"' in html
    assert 'data-pptf-canvas-width-in="13.333"' in html
    assert any("源稿品牌主题" in item for item in report["warnings"])
    assert any("源稿品牌主题" in item and "未将" in item for item in report["limitations"])
    design_source = resolve_design_source(source_deck_path=branded)
    snapshot = outline_to_snapshot(_sample_outline(), "swiss", brand_tokens=design_source)
    assert snapshot["pages"][0]["background"] == "#" + SOURCE_SLOTS["lt1"]
    blocks = [block for page in snapshot["pages"] for block in page["text_blocks"]]
    assert all(block["font_family"] == SOURCE_FONT for block in blocks)
    assert any(block["color"] == "#" + SOURCE_SLOTS["dk1"] for block in blocks)
    prs = Presentation(str(out_dir / "deck.pptx"))
    assert prs.slide_width == Inches(13.333)
    assert prs.slide_height == Inches(7.5)
    slide_xml = _slide_xml(out_dir / "deck.pptx")
    assert SOURCE_SLOTS["accent1"] in slide_xml.upper()
    assert SOURCE_SLOTS["lt1"] in slide_xml.upper()
    assert f'typeface="{SOURCE_FONT}"' in slide_xml
    assert report["quality"]["ok"] is True

    plain = _build_source(tmp_path / "plain.pptx")
    fallback_dir = tmp_path / "out-preset"
    redesign_source(plain, fallback_dir)
    fallback_report = _read_json(fallback_dir / "report.json")
    assert fallback_report["design"]["origin"] == "preset_style"
    assert fallback_report["design"]["render_style"] == "swiss"
    assert fallback_report["design"]["brand_injection"]["applied"] is False
    assert fallback_report["design"]["brand_injection"]["palette_source"] == "stylepack"
    assert fallback_report["design"]["canvas"] == {
        "mode": "wide",
        "width_in": 20.0,
        "height_in": 11.25,
    }
    fallback_html = (fallback_dir / "deck.html").read_text(encoding="utf-8")
    assert f"--color-accent: #{get_stylepack('swiss').tokens.palette['accent']};" in fallback_html
    assert 'data-pptf-brand-origin=' not in fallback_html
    fresh = render_html_deck(_sample_outline(), "swiss")
    assert fresh.to_dict().get("brand") is None
    assert f"--color-accent: #{get_stylepack('swiss').tokens.palette['accent']};" in fresh.html


def test_brand_contrast_font_canvas_fallbacks_and_overrides(tmp_path: Path) -> None:
    low_accent_brand = {
        "palette": {
            "background": "FFFFFF",
            "surface": "FFFFFF",
            "panel": "112233",
            "ink": "112233",
            "muted": "445566",
            "accent": "FFFF00",
            "accent_alt": "FFC107",
            "on_accent": "FFFFFF",
            "rule": "CCCCCC",
        },
        "fonts": {
            "body": "Arial",
            "display": "Arial",
            "mono": "Arial",
            "allowed": ["Microsoft YaHei"],
            "fallbacks": ["Microsoft YaHei"],
            "strategy": "unsupported font test",
        },
        "canvas_width_in": 10.0,
        "canvas_height_in": 7.5,
    }
    plan = resolve_brand_injection("swiss", brand_tokens=low_accent_brand)
    assert plan.palette_source == "brand_repaired"
    assert "accent" in plan.palette_replaced
    assert plan.palette["background"] == "FFFFFF"
    assert plan.palette["accent"] != "FFFF00"
    assert any("WCAG" in item and "回退" in item for item in plan.warnings)
    assert any("Arial" in item and "回退" in item for item in plan.warnings)
    assert any("画布" in item and ("回退" in item or "未采用" in item) for item in plan.warnings)
    for check in get_stylepack("swiss").tokens.contrast["checks"]:
        fg = check["foreground"]
        bg = check["background"]
        assert contrast_ratio(plan.palette[fg], plan.palette[bg]) + 1e-9 >= float(
            check["minimum"]
        )
    assert plan.font_source == "stylepack_fallback"
    assert plan.canvas_applied is False
    assert plan.canvas_reason == "aspect_mismatch"

    partial = resolve_brand_injection(
        "swiss",
        brand_tokens={
            "palette": {"background": "F5F1E8"},
            "fonts": {"body": "Microsoft YaHei UI"},
        },
    )
    assert partial.applied is True
    assert partial.palette["background"] == "F5F1E8"
    assert partial.palette["accent"] == get_stylepack("swiss").tokens.palette["accent"]
    assert partial.font_families["body"] == TEMPLATE_FONT
    assert partial.font_families["display"] == "Archivo"
    assert partial.canvas_applied is False
    assert partial.canvas_reason == "missing"
    warnings_text = " ".join(partial.warnings)
    assert "缺少 token" in warnings_text
    assert "缺失" in warnings_text or "缺少角色" in warnings_text
    assert "画布" in warnings_text

    outline = _sample_outline()
    override_deck = render_html_deck(
        outline,
        "editorial",
        overrides={
            "palette": {"accent": "0F5C99"},
            "fonts": {
                "display": "Microsoft YaHei UI",
                "body": "Microsoft YaHei UI",
                "mono": "Microsoft YaHei UI",
            },
            "canvas": {"width_in": 16.0, "height_in": 9.0},
        },
    )
    assert override_deck.brand is not None
    assert override_deck.brand["origin"] == "overrides"
    assert override_deck.brand["palette_source"] == "overrides"
    assert override_deck.brand["font_source"] == "brand"
    assert override_deck.brand["canvas"]["applied"] is True
    assert 'data-pptf-style="editorial"' in override_deck.html
    assert "--color-accent: #0F5C99;" in override_deck.html
    assert '--font-display: "Microsoft YaHei UI"' in override_deck.html
    assert "--pptf-brand-canvas-width: 16in;" in override_deck.html
    assert 'data-pptf-role="masthead-rule"' in override_deck.html
    override_snap = outline_to_snapshot(
        outline,
        "editorial",
        overrides={"palette": {"accent": "0F5C99"}},
    )
    override_bg = get_stylepack("editorial").tokens.palette["background"]
    assert override_snap["pages"][0]["background"] == "#" + override_bg
    fills = [shape.get("fill") for page in override_snap["pages"] for shape in page["shapes"]]
    assert "#0F5C99" in fills or any(
        block["color"] == "#0F5C99"
        for page in override_snap["pages"]
        for block in page["text_blocks"]
    )

    with pytest.raises(DesignValidationError):
        render_html_deck(outline, "swiss", overrides={"palette": {"bad_token": "FFFFFF"}})
    with pytest.raises(DesignValidationError):
        render_html_deck(outline, "swiss", overrides={"palette": {"accent": "ZZZZZZ"}})
    with pytest.raises(DesignValidationError):
        render_html_deck(outline, "swiss", overrides={"canvas": {"width_in": 0}})


def test_invalid_damaged_template_rc2_no_residue_and_redaction(
    tmp_path: Path,
    capsys: pytest.CaptureFixture[str],
) -> None:
    source = _build_source(tmp_path / "source.pptx")
    missing = tmp_path / "missing_template.pptx"
    empty = tmp_path / "empty_template.pptx"
    empty.write_bytes(b"")
    corrupt = tmp_path / "corrupt_template.pptx"
    corrupt.write_text("not a pptx", encoding="utf-8")
    wrong_ext = tmp_path / "template.txt"
    wrong_ext.write_text("data", encoding="utf-8")
    damaged = tmp_path / "damaged_template.pptx"
    with zipfile.ZipFile(damaged, "w") as archive:
        archive.writestr("[Content_Types].xml", "<Types/>")
        archive.writestr("ppt/presentation.xml", "<not-valid")
    cases = [missing, empty, corrupt, wrong_ext, damaged]
    for template in cases:
        before = template.read_bytes() if template.exists() else None
        out_dir = tmp_path / f"out-{template.stem}"
        rc = cli.main(
            [
                "redesign",
                str(source),
                "--out",
                str(out_dir),
                "--template",
                str(template),
            ]
        )
        captured = capsys.readouterr()
        assert rc == 2
        assert captured.out == ""
        assert captured.err.startswith("错误：")
        assert str(template) not in captured.err
        assert str(tmp_path) not in captured.err
        assert "/home/" not in captured.err
        assert not out_dir.exists()
        if before is not None:
            assert template.read_bytes() == before
    assert not list(tmp_path.glob(".redesign-*"))

    existing = tmp_path / "existing-out"
    existing.mkdir()
    (existing / "keep.txt").write_text("keep", encoding="utf-8")
    (existing / "deck.pptx").write_bytes(b"old-deck")
    rc = cli.main(
        [
            "redesign",
            str(source),
            "--out",
            str(existing),
            "--template",
            str(corrupt),
        ]
    )
    captured = capsys.readouterr()
    assert rc == 2
    assert captured.out == "" and captured.err.startswith("错误：")
    assert (existing / "keep.txt").read_text(encoding="utf-8") == "keep"
    assert (existing / "deck.pptx").read_bytes() == b"old-deck"

    template = _build_template(tmp_path / "safe_template.pptx")
    original = template.read_bytes()
    out_template_conflict = tmp_path / "out-template-conflict"
    rc = cli.main(
        [
            "redesign",
            str(source),
            "--out",
            str(out_template_conflict),
            "--template",
            str(template),
            "--report",
            str(template),
        ]
    )
    captured = capsys.readouterr()
    assert rc == 2
    assert captured.out == "" and captured.err.startswith("错误：")
    assert template.read_bytes() == original
    assert not out_template_conflict.exists()

    contains_out = tmp_path / "contains-out"
    contains_out.mkdir()
    nested_template = contains_out / "deck.pptx"
    nested_template.write_bytes(original)
    rc = cli.main(
        [
            "redesign",
            str(source),
            "--out",
            str(contains_out),
            "--template",
            str(nested_template),
        ]
    )
    captured = capsys.readouterr()
    assert rc == 2
    assert captured.out == "" and captured.err.startswith("错误：")
    assert nested_template.read_bytes() == original
    assert not any(path.name.startswith(".redesign") for path in tmp_path.iterdir())

    with pytest.raises(ValueError):
        redesign_source(source, tmp_path / "lib-missing-out", template_path=missing)
    assert not (tmp_path / "lib-missing-out").exists()


@pytest.mark.parametrize("style_id", STYLES)
def test_three_styles_template_injection_keeps_syntax_and_native_gates(
    style_id: str, tmp_path: Path
) -> None:
    source = _build_source(tmp_path / "source.pptx")
    template = _build_template(tmp_path / "brand_template.pptx")
    out_dir = tmp_path / f"out-{style_id}"
    redesign_source(source, out_dir, template_path=template, style_id=style_id)
    report = _read_json(out_dir / "report.json")
    assert report["status"] == "passed"
    assert report["quality"]["ok"] is True
    assert report["design"]["origin"] == "user_template"
    assert report["design"]["render_style"] == style_id
    assert report["design"]["brand_injection"]["palette_source"] == "brand"
    assert report["design"]["brand_injection"]["font_source"] == "brand"
    html = (out_dir / "deck.html").read_text(encoding="utf-8")
    assert f'data-pptf-style="{style_id}"' in html
    assert f"--color-accent: #{TEMPLATE_SLOTS['accent1']};" in html
    assert f'--font-body: "{TEMPLATE_FONT}"' in html
    if style_id == "editorial":
        assert 'data-pptf-role="masthead-rule"' in html
    elif style_id == "swiss":
        assert 'data-pptf-role="grid-rule"' in html
    else:
        assert 'data-pptf-role="frame"' in html
        assert ".pptf-grid" in html and "linear-gradient" in html
    gates = report["conversion"]["gates"]
    assert gates["static_ok"] is True
    assert gates["ooxml_ok"] is True
    assert gates["semantic_ok"] is True
    assert gates["adapter_policy_ok"] is True
    assert gates["editability_ok"] is True
    slide_xml = _slide_xml(out_dir / "deck.pptx")
    assert TEMPLATE_SLOTS["accent1"] in slide_xml.upper()
    assert f'typeface="{TEMPLATE_FONT}"' in slide_xml
    prs = Presentation(str(out_dir / "deck.pptx"))
    assert prs.slide_width == Inches(16) and prs.slide_height == Inches(9)
    assert report["quality"]["editability"]["notes_page_count"] == report["outline"]["slides"]

    second_dir = tmp_path / f"out-{style_id}-repeat"
    redesign_source(source, second_dir, template_path=template, style_id=style_id)
    for name in ("deck.html", "report.json", "outline.json"):
        assert (out_dir / name).read_bytes() == (second_dir / name).read_bytes(), name


def test_brand_injection_cli_json_no_template_path_leak(
    tmp_path: Path, capsys: pytest.CaptureFixture[str]
) -> None:
    source = _build_source(tmp_path / "source.pptx")
    template = _build_template(
        tmp_path / "secret_brand_template.pptx",
        theme_name="Brand /home/10053917/private/secret",
    )
    out_dir = tmp_path / "cli-out"
    rc = cli.main(
        [
            "redesign",
            str(source),
            "--out",
            str(out_dir),
            "--template",
            str(template),
            "--style",
            "swiss",
            "--json",
        ]
    )
    captured = capsys.readouterr()
    assert rc == 0, captured.err
    assert captured.err == ""
    payload = json.loads(captured.out)
    assert payload["ok"] is True
    assert payload["origin"] == "user_template"
    assert payload["style_id"] == "swiss"
    assert payload["canvas"]["width_in"] == 16.0
    assert str(template) not in captured.out
    assert template.name not in captured.out
    assert str(source) not in captured.out
    for text in (
        (out_dir / "report.json").read_text(encoding="utf-8"),
        (out_dir / "design-review.json").read_text(encoding="utf-8"),
    ):
        assert str(template) not in text
        assert template.name not in text
        assert str(tmp_path) not in text
        assert "/home/" not in text
        assert "private/secret" not in text


def test_template_brand_fallback_reported_in_limitations_and_warnings(
    tmp_path: Path,
) -> None:
    source = _build_source(tmp_path / "source.pptx")
    bad_slots = {
        "lt1": "FFFFFF",
        "lt2": "FFFFFF",
        "dk1": "F0F0F0",
        "dk2": "E0E0E0",
        "accent1": "FFFF00",
        "accent2": "FFC107",
        "accent5": "FFFFFF",
    }
    template = _build_template(
        tmp_path / "low_contrast_template.pptx",
        width_in=10.0,
        height_in=7.5,
        slots=bad_slots,
        font="Arial",
    )
    out_dir = tmp_path / "out-fallback"
    redesign_source(source, out_dir, template_path=template)
    report = _read_json(out_dir / "report.json")
    assert report["design"]["origin"] == "user_template"
    assert report["design"]["render_style"] == "swiss"
    injection = report["design"]["brand_injection"]
    assert injection["applied"] is True
    assert injection["palette_source"] in ("brand_repaired", "safe_fallback")
    assert injection["canvas"]["applied"] is False
    assert injection["canvas"]["reason"] in ("aspect_mismatch", "too_small")
    assert report["design"]["canvas"] == {
        "mode": "wide",
        "width_in": 20.0,
        "height_in": 11.25,
    }
    warnings_text = " ".join(report["warnings"])
    limitations_text = " ".join(report["limitations"])
    assert "WCAG" in warnings_text and "回退" in warnings_text
    assert "画布" in warnings_text and ("回退" in warnings_text or "未采用" in warnings_text)
    assert "WCAG" in limitations_text and "回退" in limitations_text
    assert "画布" in limitations_text
    assert "DS004" in {
        notice["code"] for notice in report["design"]["notices"]
    } or any("字体" in item and "回退" in item for item in report["limitations"])
    assert report["quality"]["ok"] is True
    prs = Presentation(str(out_dir / "deck.pptx"))
    assert prs.slide_width == Inches(20) and prs.slide_height == Inches(11.25)
    html = (out_dir / "deck.html").read_text(encoding="utf-8")
    assert "--color-accent: #1E2BFF;" in html


def test_template_injection_api_direct_convert_passes_policy(tmp_path: Path) -> None:
    template = _build_template(tmp_path / "brand_template.pptx")
    design_source = resolve_design_source(template_path=template)
    outline = _sample_outline()
    for style_id in STYLES:
        snapshot = outline_to_snapshot(outline, style_id, brand_tokens=design_source)
        out_dir = tmp_path / f"native-{style_id}"
        result = convert_html_to_native(
            snapshot,
            out_dir,
            canvas="16x9",
            policy={
                "allowed_font_families": list(
                    design_source_allowed_font_families(design_source)
                )
            },
        )
        report = result.report
        gates = report["gates"]
        assert gates["static_ok"] is True
        assert gates["ooxml_ok"] is True
        assert gates["semantic_ok"] is True
        assert gates["adapter_policy_ok"] is True
        assert gates["editability_ok"] is True
        assert report["text_editable"] is True
        assert report["native_ratio"] == 1.0
        prs = Presentation(str(result.pptx_path))
        assert prs.slide_width == Inches(16) and prs.slide_height == Inches(9)


def test_brand_warning_redaction_in_report_and_review_appendix(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    untrusted_font = (
        "EvilFont\x00\x01\n\t/home/10053917/private/secret.pptx "
        "sk-ABCDEFGHIJKLMNOPQRSTUVWXYZ012345"
    )
    untrusted = {
        "palette": dict(TEMPLATE_PALETTE),
        "fonts": {
            "display": untrusted_font,
            "body": "Microsoft YaHei",
            "mono": "Microsoft YaHei",
            "allowed": [
                "Microsoft YaHei",
                "Microsoft YaHei UI",
                "微软雅黑",
                "微软雅黑 UI",
            ],
            "fallbacks": ["Microsoft YaHei"],
            "strategy": f"strategy {untrusted_font}",
        },
        "canvas_width_in": 16.0,
        "canvas_height_in": 9.0,
        "metadata": {"theme_name": untrusted_font},
    }
    plan = resolve_brand_injection("swiss", brand_tokens=untrusted)
    plan_warnings = " | ".join(plan.warnings)
    assert "EvilFont" in plan_warnings
    assert "<redacted-path>" in plan_warnings
    assert "<redacted-secret>" in plan_warnings
    assert "/home/" not in plan_warnings
    assert "sk-ABCDEFGHIJKLMNOPQRSTUVWXYZ012345" not in plan_warnings
    assert all(
        ord(ch) >= 32 and ord(ch) != 127
        for warning in plan.warnings
        for ch in warning
    )
    plan_dict = plan.to_dict()
    plan_json = json.dumps(plan_dict, ensure_ascii=False)
    assert "/home/" not in plan_json
    assert "sk-ABCDEFGHIJKLMNOPQRSTUVWXYZ012345" not in plan_json
    assert "\x00" not in json.dumps(plan_dict)
    assert "\\u0000" not in json.dumps(plan_dict)

    source = _build_source(tmp_path / "source.pptx")
    template = _build_template(tmp_path / "brand_template.pptx")
    import pptforge.design.redesign as redesign_module

    real_resolve = redesign_module.resolve_brand_injection

    def _untrusted_plan(
        style_id: str, *, brand_tokens: Any = None, overrides: Any = None
    ) -> Any:
        return real_resolve(style_id, brand_tokens=untrusted, overrides=overrides)

    monkeypatch.setattr(redesign_module, "resolve_brand_injection", _untrusted_plan)
    out_dir = tmp_path / "out-redaction"
    redesign_source(source, out_dir, template_path=template, style_id="swiss")
    report = _read_json(out_dir / "report.json")
    review_text = (out_dir / "design-review.json").read_text(encoding="utf-8")
    review = json.loads(review_text)
    report_text = (out_dir / "report.json").read_text(encoding="utf-8")

    def _walk_strings(value: Any) -> list[str]:
        if isinstance(value, str):
            return [value]
        if isinstance(value, list):
            result: list[str] = []
            for item in value:
                result.extend(_walk_strings(item))
            return result
        if isinstance(value, dict):
            result = []
            for item in value.values():
                result.extend(_walk_strings(item))
            return result
        return []

    for value, text in (
        (report, report_text),
        (review, review_text),
    ):
        for item in _walk_strings(value):
            assert untrusted_font not in item
            assert "/home/" not in item
            assert "sk-ABCDEFGHIJKLMNOPQRSTUVWXYZ012345" not in item
            assert all(ord(ch) >= 32 and ord(ch) != 127 for ch in item)
        assert "/home/" not in text
        assert "sk-ABCDEFGHIJKLMNOPQRSTUVWXYZ012345" not in text
        assert "\\u0000" not in text
        assert "\\u0001" not in text
    warnings_list = report["warnings"]
    limitations_list = report["limitations"]
    for target in (
        warnings_list,
        limitations_list,
        report["design"]["brand_injection"]["warnings"],
        review["appendix"]["brand_injection"]["warnings"],
    ):
        joined = " | ".join(str(item) for item in target)
        assert "<redacted-path>" in joined
        assert "<redacted-secret>" in joined
        assert all(ord(ch) >= 32 and ord(ch) != 127 for ch in joined)


def test_explicit_canvas_override_html_matches_effective_canvas(tmp_path: Path) -> None:
    source = _build_source(tmp_path / "source.pptx")
    template = _build_template(tmp_path / "brand_template.pptx")
    out_dir = tmp_path / "out-canvas-standard"
    redesign_source(
        source,
        out_dir,
        template_path=template,
        style_id="swiss",
        canvas="standard",
    )
    report = _read_json(out_dir / "report.json")
    assert report["design"]["canvas"] == {
        "mode": "standard",
        "width_in": 13.333,
        "height_in": 7.5,
    }
    injection = report["design"]["brand_injection"]
    assert injection["canvas"]["applied"] is False
    assert injection["canvas"]["reason"] == "explicit_canvas_override"
    assert injection["canvas"]["width_in"] == 16.0
    assert injection["canvas"]["height_in"] == 9.0
    assert injection["effective_canvas"] == {
        "mode": "standard",
        "width_in": 13.333,
        "height_in": 7.5,
    }
    assert any(
        "显式 --canvas" in item and "未采用模板/源稿品牌画布尺寸" in item
        for item in report["limitations"]
    )
    html = (out_dir / "deck.html").read_text(encoding="utf-8")
    assert 'data-pptf-canvas-width-in="13.333"' in html
    assert 'data-pptf-canvas-height-in="7.5"' in html
    assert "--pptf-brand-canvas-width: 13.333in;" in html
    assert "--pptf-brand-canvas-height: 7.5in;" in html
    assert 'data-pptf-canvas-width-in="16"' not in html
    assert 'data-pptf-canvas-height-in="9"' not in html
    assert "--pptf-brand-canvas-width: 16in;" not in html
    assert "--pptf-brand-canvas-height: 9in;" not in html
    assert f"--color-accent: #{TEMPLATE_SLOTS['accent1']};" in html
    assert f'--font-body: "{TEMPLATE_FONT}"' in html
    prs = Presentation(str(out_dir / "deck.pptx"))
    assert prs.slide_width == Inches(13.333)
    assert prs.slide_height == Inches(7.5)

    design_source = resolve_design_source(template_path=template)
    outline = _sample_outline()
    default_deck = render_html_deck(outline, "swiss", brand_tokens=design_source)
    assert 'data-pptf-canvas-width-in="16"' in default_deck.html
    assert 'data-pptf-canvas-height-in="9"' in default_deck.html
    effective_deck = render_html_deck(
        outline,
        "swiss",
        brand_tokens=design_source,
        canvas=(13.333, 7.5),
    )
    assert 'data-pptf-canvas-width-in="13.333"' in effective_deck.html
    assert 'data-pptf-canvas-height-in="7.5"' in effective_deck.html
    assert 'data-pptf-canvas-width-in="16"' not in effective_deck.html
    assert 'data-pptf-canvas-height-in="9"' not in effective_deck.html
    assert "--pptf-brand-canvas-width: 13.333in;" in effective_deck.html
    mapped_deck = render_html_deck(
        outline,
        "swiss",
        brand_tokens=design_source,
        canvas={"width_in": 20.0, "height_in": 11.25},
    )
    assert 'data-pptf-canvas-width-in="20"' in mapped_deck.html
    assert 'data-pptf-canvas-height-in="11.25"' in mapped_deck.html
    with pytest.raises(DesignValidationError):
        render_html_deck(outline, "swiss", brand_tokens=design_source, canvas=(0, 7.5))
    with pytest.raises(DesignValidationError):
        render_html_deck(
            outline, "swiss", brand_tokens=design_source, canvas=(16, 9, 1)
        )


def test_override_canvas_requires_safe_policy_and_brand_canvas_boundaries(
    tmp_path: Path,
) -> None:
    outline = _sample_outline()
    invalid_canvases = (
        {"width_in": 16.0, "height_in": 10.0},
        {"width_in": 13.33, "height_in": 7.498125},
        {"width_in": 10.0, "height_in": 5.625},
        {"width_in": 48.0, "height_in": 27.0},
    )
    for canvas_override in invalid_canvases:
        with pytest.raises(DesignValidationError) as exc_info:
            render_html_deck(
                outline, "swiss", overrides={"canvas": canvas_override}
            )
        assert exc_info.value.field == "overrides.canvas"
    for canvas_override in (
        {"width_in": 13.333, "height_in": 7.5},
        {"width_in": 40.0, "height_in": 22.5},
    ):
        deck = render_html_deck(outline, "swiss", overrides={"canvas": canvas_override})
        assert deck.brand is not None
        assert deck.brand["canvas"]["applied"] is True
        assert deck.brand["canvas"]["width_in"] == canvas_override["width_in"]

    palette = dict(TEMPLATE_PALETTE)
    ok_plan = resolve_brand_injection(
        "swiss", brand_tokens=_brand_payload(palette, width_in=13.333, height_in=7.5)
    )
    assert ok_plan.canvas_applied is True
    assert ok_plan.canvas_width_in == 13.333
    assert not any("画布" in item for item in ok_plan.warnings)

    small_plan = resolve_brand_injection(
        "swiss",
        brand_tokens=_brand_payload(palette, width_in=13.33, height_in=7.498125),
    )
    assert small_plan.canvas_applied is False
    assert small_plan.canvas_reason == "too_small"
    small_warnings = " | ".join(small_plan.warnings)
    assert "13.333in" in small_warnings
    assert "13.323" not in small_warnings

    template_ok = _build_template(
        tmp_path / "template_13333.pptx", width_in=13.333, height_in=7.5
    )
    plan_ok = resolve_brand_injection(
        "swiss", brand_tokens=resolve_design_source(template_path=template_ok)
    )
    assert plan_ok.canvas_applied is True
    assert plan_ok.canvas_width_in == 13.333
    assert plan_ok.canvas_height_in == 7.5

    template_small = _build_template(
        tmp_path / "template_1330.pptx", width_in=13.33, height_in=7.498125
    )
    plan_small = resolve_brand_injection(
        "swiss", brand_tokens=resolve_design_source(template_path=template_small)
    )
    assert plan_small.canvas_applied is False
    assert plan_small.canvas_reason == "too_small"
    assert any("13.333in" in item for item in plan_small.warnings)
    assert not any("13.323" in item for item in plan_small.warnings)
