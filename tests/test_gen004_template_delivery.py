"""GEN-004 模板/主题/多画布/页型/门禁与报告兼容回归。

覆盖：--template 优先级与安全回退（配色/字体/画布/母版版式）、模板错误路径
（无假产物/原模板只读/不覆盖旧交付）、四类页型（含 section Replay 路径）、
多画布（4:3 / 16:10 / 自定义 12×7）静态与视觉门、原生表格/图表、真实渲染
双分支（有/无 soffice）与无模板默认行为兼容。外部工具依赖（soffice/pdftoppm/
pdftotext）全部用环境分支断言，不 skip/skipif。
"""

from __future__ import annotations

import hashlib
import json
import re
import shutil
import xml.etree.ElementTree as ET
import zipfile
from dataclasses import replace
from pathlib import Path

from PIL import Image, ImageDraw
from pptx import Presentation
from pptx.util import Inches

from pptforge import cli
from pptforge.engine.preview import PreviewUnavailableError
from pptforge.gates.checks import run_gates
from pptforge.gates.ooxml import validate_pptx_package
from pptforge.gates.visual import limits_for
from pptforge.generate import delivery as delivery_module
from pptforge.generate import template as template_module
from pptforge.generate.delivery import (
    DELIVERY_SCHEMA_VERSION,
    build_deck_from_report,
    ingest_and_plan,
)
from pptforge.generate.template import (
    RoleLayout,
    load_delivery_template,
    render_template_deck,
    resolve_template_theme,
    template_report_payload,
)
from pptforge.models import (
    ChartSeries,
    ChartSpec,
    Deck,
    Page,
)
from pptforge.theme import DEFAULT_THEME

ROOT = Path(__file__).resolve().parents[1]
SOURCE_DIR = ROOT / "examples" / "product" / "source_docs"
MD_FIXTURE = SOURCE_DIR / "ai_ops_market_report.md"
DOCX_FIXTURE = SOURCE_DIR / "quarterly_review_2026Q3.docx"
TXT_FIXTURE = SOURCE_DIR / "manufacturing_upgrade_brief.txt"
PDF_FIXTURE = SOURCE_DIR / "data_governance_policy_note.pdf"
HAS_RENDER_TOOLS = (
    shutil.which("soffice") is not None and shutil.which("pdftoppm") is not None
)
HAS_PDFTOTEXT = shutil.which("pdftotext") is not None

_A = "http://schemas.openxmlformats.org/drawingml/2006/main"
_P = "http://schemas.openxmlformats.org/presentationml/2006/main"
_R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"

SAFE_COLORS = {
    "dk1": "0E1B2C",
    "lt1": "FFFFFF",
    "dk2": "19324F",
    "lt2": "F5F7FA",
    "accent1": "7C3AED",
    "accent2": "06B6D4",
    "accent3": "D97706",
    "accent4": "B91C1C",
    "accent5": "E7E2F8",
    "accent6": "DFF2F1",
}

_MARK_XML = (
    '<p:sp><p:nvSpPr><p:cNvPr id="900" name="TemplateBrandMark"/>'
    '<p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr>'
    '<a:xfrm><a:off x="0" y="0"/><a:ext cx="914400" cy="91440"/></a:xfrm>'
    '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>'
    '<a:solidFill><a:srgbClr val="7C3AED"/></a:solidFill>'
    '<a:ln><a:noFill/></a:ln></p:spPr></p:sp>'
)


def _sha(path: Path) -> str:
    return hashlib.sha256(path.read_bytes()).hexdigest()


def _run_cli(capsys, argv: list[str]) -> tuple[int, str, str]:
    rc = cli.main(argv)
    captured = capsys.readouterr()
    return rc, captured.out, captured.err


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


def _install_fake_preview(
    monkeypatch,
    *,
    raiser: Exception | None = None,
    page_delta: int = 0,
) -> None:
    def fake_preview(pptx, out_dir=None, *, dpi=110):
        if raiser is not None:
            raise raiser
        assert out_dir is not None
        out = Path(out_dir)
        out.mkdir(parents=True, exist_ok=True)
        count = len(Presentation(str(pptx)).slides) + page_delta
        paths = []
        for index in range(1, max(0, count) + 1):
            paths.append(_good_png(out / f"slide-{index}.png"))
        return paths

    monkeypatch.setattr(delivery_module, "preview_pptx", fake_preview)


def _read_zip_payload(path: Path) -> tuple[list[zipfile.ZipInfo], dict[str, bytes]]:
    with zipfile.ZipFile(path) as zf:
        infos = zf.infolist()
        payload = {info.filename: zf.read(info.filename) for info in infos}
    return infos, payload


def _write_zip_payload(
    path: Path, infos: list[zipfile.ZipInfo], payload: dict[str, bytes]
) -> None:
    tmp = path.with_suffix(".tmp")
    with zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as out:
        for info in infos:
            if info.filename in payload:
                out.writestr(info, payload[info.filename])
    tmp.replace(path)


def _mutate_zip(path: Path, mutator) -> None:
    infos, payload = _read_zip_payload(path)
    mutator(payload)
    _write_zip_payload(path, infos, payload)


def _theme_member(payload: dict[str, bytes]) -> str:
    names = [
        name
        for name in payload
        if name.startswith("ppt/theme/theme") and name.endswith(".xml")
    ]
    assert names
    return names[0]


def _rewrite_theme(
    pptx: Path,
    *,
    colors: dict[str, str] | None,
    major: str | None,
    minor: str | None,
) -> None:
    def mutate(payload: dict[str, bytes]) -> None:
        name = _theme_member(payload)
        root = ET.fromstring(payload[name])
        ns = {"a": _A}
        if colors:
            clr = root.find(".//a:clrScheme", ns)
            assert clr is not None
            for slot, value in colors.items():
                node = clr.find(f"a:{slot}", ns)
                assert node is not None, slot
                for child in list(node):
                    node.remove(child)
                ET.SubElement(node, f"{{{_A}}}srgbClr").set("val", value)
        if major or minor:
            font_scheme = root.find(".//a:fontScheme", ns)
            assert font_scheme is not None
            for which, value in (("majorFont", major), ("minorFont", minor)):
                if not value:
                    continue
                for script in ("latin", "ea", "cs"):
                    node = font_scheme.find(f"a:{which}/a:{script}", ns)
                    if node is not None:
                        node.set("typeface", value)
        payload[name] = ET.tostring(root, encoding="UTF-8", xml_declaration=True)

    _mutate_zip(pptx, mutate)


def _make_template(
    path: Path,
    *,
    width_in: float = 10.0,
    height_in: float = 7.5,
    colors: dict[str, str] | None = SAFE_COLORS,
    major: str | None = "Microsoft YaHei",
    minor: str | None = "Microsoft YaHei",
    rename_cover: str | None = None,
    mark: bool = False,
    old_slide_text: str | None = None,
    empty_theme: bool = False,
) -> Path:
    prs = Presentation()
    prs.slide_width = Inches(width_in)
    prs.slide_height = Inches(height_in)
    if old_slide_text is not None:
        slide = prs.slides.add_slide(prs.slide_layouts[6])
        box = slide.shapes.add_textbox(
            Inches(1), Inches(1), Inches(6), Inches(1)
        )
        box.text_frame.text = old_slide_text
    prs.save(str(path))
    if empty_theme:
        def empty(payload: dict[str, bytes]) -> None:
            name = _theme_member(payload)
            payload[name] = (
                f'<a:theme xmlns:a="{_A}" name="Empty">'
                "<a:themeElements/></a:theme>"
            ).encode()

        _mutate_zip(path, empty)
    else:
        _rewrite_theme(path, colors=colors, major=major, minor=minor)
    if rename_cover or mark:
        def mutate_layouts(payload: dict[str, bytes]) -> None:
            if rename_cover:
                for name in list(payload):
                    if (
                        name.startswith("ppt/slideLayouts/slideLayout")
                        and name.endswith(".xml")
                    ):
                        data = payload[name].decode("utf-8")
                        if 'name="Title Slide"' in data:
                            payload[name] = data.replace(
                                'name="Title Slide"',
                                f'name="{rename_cover}"',
                                1,
                            ).encode("utf-8")
            if mark:
                for name in list(payload):
                    if (
                        name.startswith("ppt/slideLayouts/slideLayout")
                        and name.endswith(".xml")
                    ):
                        data = payload[name].decode("utf-8")
                        if 'name="Title and Content"' in data:
                            payload[name] = data.replace(
                                "</p:spTree>",
                                _MARK_XML + "</p:spTree>",
                                1,
                            ).encode("utf-8")
                            break

        _mutate_zip(path, mutate_layouts)
    return path


def _make_layout_fallback_template(path: Path) -> Path:
    """所有版式重命名为无关键词且清除占位符，触发按页型版式回退。"""
    prs = Presentation()
    prs.slide_width = Inches(10)
    prs.slide_height = Inches(7.5)
    prs.save(str(path))
    _rewrite_theme(
        path,
        colors=SAFE_COLORS,
        major="Microsoft YaHei",
        minor="Microsoft YaHei",
    )

    def mutate(payload: dict[str, bytes]) -> None:
        ET.register_namespace("a", _A)
        ET.register_namespace("p", _P)
        ET.register_namespace("r", _R)
        index = 0
        for name in sorted(payload):
            if not (
                name.startswith("ppt/slideLayouts/slideLayout")
                and name.endswith(".xml")
            ):
                continue
            index += 1
            root = ET.fromstring(payload[name])
            c_sld = root.find(f"{{{_P}}}cSld")
            assert c_sld is not None
            c_sld.set("name", f"自定义版式{index}")
            sp_tree = c_sld.find(f"{{{_P}}}spTree")
            assert sp_tree is not None
            for sp in list(sp_tree.findall(f"{{{_P}}}sp")):
                sp_tree.remove(sp)
            payload[name] = ET.tostring(root, encoding="UTF-8", xml_declaration=True)

    _mutate_zip(path, mutate)
    return path


def _write_section_replay(path: Path) -> Path:
    director = {
        "title": "企业级 AIOps 市场洞察报告",
        "audience": "通用技术听众",
        "thesis": "企业级 AIOps 市场保持增长，需以告警降噪与根因定位为切入口",
        "pages": [
            {
                "topic": "封面",
                "claim": "《企业级 AIOps 市场洞察报告》核心内容概览",
                "page_role": "cover",
                "skeleton": None,
                "principles": ["判断优先"],
                "source_refs": ["section#1@line:1"],
                "note": "标题来自素材",
            },
            {
                "topic": "一、市场概况",
                "claim": "2026 年国内企业级 AIOps 市场规模预计达到 128 亿元，同比增长 32.5%。",
                "page_role": "content",
                "skeleton": "stat",
                "principles": ["指标优先"],
                "source_refs": ["paragraph#2.1@line:8"],
                "note": "来源 paragraph#2.1@line:8",
            },
            {
                "topic": "二、客户痛点",
                "claim": "二、客户痛点：告警噪音与定位慢",
                "page_role": "section",
                "skeleton": None,
                "principles": ["痛点优先"],
                "source_refs": ["section#3@line:12"],
                "note": "章节过渡备注",
            },
            {
                "topic": "三、竞争格局",
                "claim": (
                    "告警噪音高：平均每个值班人员每天处理 180 条告警，"
                    "其中 62% 为重复或低价值告警。"
                ),
                "page_role": "content",
                "skeleton": "stat",
                "principles": ["痛点优先"],
                "source_refs": ["paragraph#3.1@line:14", "paragraph#3.2@line:15"],
                "note": "来源 paragraph#3.1@line:14 等",
            },
            {
                "topic": "总结",
                "claim": "要点回顾：市场概况、客户痛点、竞争格局",
                "page_role": "summary",
                "skeleton": None,
                "principles": [],
                "source_refs": ["paragraph#2.1@line:8"],
                "note": "结论汇总",
            },
        ],
    }
    researcher = {
        "cards": [
            {
                "page": 2,
                "claim": "国内企业级 AIOps 市场规模预计达到 128 亿元",
                "support": "2026 年规模与增速见来源",
                "source_refs": ["paragraph#2.1@line:8"],
                "gap": None,
            },
            {
                "page": 4,
                "claim": "客户痛点集中在告警噪音、定位慢与知识沉淀难",
                "support": "每个值班人员每天处理 180 条告警，62% 为重复或低价值",
                "source_refs": ["paragraph#3.1@line:14", "paragraph#3.2@line:15"],
                "gap": None,
            },
        ]
    }
    path.write_text(
        json.dumps(
            {
                "responses": {
                    "Director（导演）": json.dumps(director, ensure_ascii=False),
                    "Researcher（研究专家）": json.dumps(
                        researcher, ensure_ascii=False
                    ),
                },
                "default": "",
            },
            ensure_ascii=False,
        ),
        encoding="utf-8",
    )
    return path


def _slide_xml_texts(prs: Presentation) -> list[str]:
    labels: list[str] = []
    for slide in prs.slides:
        for shape in slide.shapes:
            if shape.has_text_frame:
                labels.append(shape.text_frame.text)
    return labels


def _zip_contains_text(pptx: Path, needle: str) -> bool:
    with zipfile.ZipFile(pptx) as zf:
        for name in zf.namelist():
            if name.endswith((".xml", ".rels")):
                if needle in zf.read(name).decode("utf-8", errors="ignore"):
                    return True
    return False


def test_generate_help_lists_template_option_and_plan_stays_style_free(capsys) -> None:
    rc, out, err = _run_cli(capsys, ["generate", "--help"])
    assert rc == 0 and err == ""
    assert "--template" in out and "只读" in out
    rc2, out2, err2 = _run_cli(capsys, ["plan", "--help"])
    assert rc2 == 0 and err2 == ""
    assert "--template" not in out2


def test_template_metadata_theme_tokens_layout_inheritance_and_determinism(
    tmp_path, capsys, monkeypatch
) -> None:
    _install_fake_preview(monkeypatch)
    template = _make_template(
        tmp_path / "brand-4x3.pptx",
        width_in=10.0,
        height_in=7.5,
        major="微软雅黑",
        minor="微软雅黑",
        rename_cover="品牌封面",
        mark=True,
        old_slide_text="TEMPLATE-OLD-SLIDE-SHOULD-BE-STRIPPED",
    )
    template_sha = _sha(template)
    out1 = tmp_path / "delivery1"
    rc, out, err = _run_cli(
        capsys,
        [
            "generate",
            "--from",
            str(MD_FIXTURE),
            "--out",
            str(out1),
            "--template",
            str(template),
        ],
    )
    assert rc == 0, err
    assert err == "" and "generate 完成" in out and "模板：" in out
    report = json.loads((out1 / "report.json").read_text(encoding="utf-8"))
    assert report["schema_version"] == DELIVERY_SCHEMA_VERSION
    for key in ("source", "artifacts", "preview", "review", "quality"):
        assert key in report
    assert report["quality"]["static"]["status"] == "passed"
    assert report["quality"]["ooxml"]["status"] == "passed"
    assert report["quality"]["visual"]["status"] == "passed"
    assert report["quality"]["visual"]["roles"] == [
        "cover",
        "content",
        "content",
        "content",
        "content",
        "summary",
    ]

    tpl = report["template"]
    assert tpl["path"] == str(template)
    assert tpl["sha256"] == template_sha
    assert tpl["origin"] == "template"
    assert tpl["canvas"] == {
        "width_in": 10.0,
        "height_in": 7.5,
        "aspect": "4:3",
    }
    assert tpl["theme"]["source"] == "template"
    assert tpl["theme"]["palette_source"] == "template"
    assert tpl["theme"]["font_source"] == "template"
    assert tpl["theme"]["font_family"] == "微软雅黑"
    assert tpl["theme"]["palette"]["blue"] == SAFE_COLORS["accent1"]
    assert tpl["theme"]["palette"]["cyan"] == SAFE_COLORS["accent2"]
    assert tpl["theme"]["fallbacks"] == []
    assert tpl["layout"]["inherited"] is True
    assert tpl["layout"]["master_count"] >= 1
    assert tpl["layout"]["layout_count"] >= 11
    assert tpl["layout"]["roles"]["cover"]["layout"] == "品牌封面"
    assert tpl["layout"]["roles"]["cover"]["matched_by"] == "role"
    assert tpl["layout"]["roles"]["cover"]["fallback_code"] is None
    assert tpl["layout"]["roles"]["section"]["layout"] == "Section Header"
    assert tpl["layout"]["roles"]["content"]["layout"] == "Title and Content"
    assert tpl["layout"]["roles"]["summary"]["layout"] == "Title and Content"
    assert tpl["layout"]["fallbacks"] == []
    assert tpl["fallbacks"] == []

    prs = Presentation(str(out1 / "deck.pptx"))
    assert prs.slide_width == Inches(10.0)
    assert prs.slide_height == Inches(7.5)
    assert len(prs.slides) == 6
    slides = list(prs.slides)
    assert [slide.slide_layout.name for slide in slides][0] == "品牌封面"
    assert all(
        slide.slide_layout.name == "Title and Content" for slide in slides[1:]
    )
    assert str(prs.slides[0].background.fill.fore_color.rgb) == SAFE_COLORS["dk1"]
    assert str(prs.slides[1].background.fill.fore_color.rgb) == SAFE_COLORS["lt2"]
    assert str(slides[-1].background.fill.fore_color.rgb) == SAFE_COLORS["dk1"]
    assert not _zip_contains_text(
        out1 / "deck.pptx", "TEMPLATE-OLD-SLIDE-SHOULD-BE-STRIPPED"
    )
    assert _zip_contains_text(out1 / "deck.pptx", "TemplateBrandMark")
    assert validate_pptx_package(out1 / "deck.pptx").ok
    assert run_gates(prs).ok

    with zipfile.ZipFile(out1 / "deck.pptx") as zf:
        theme_xml = zf.read("ppt/theme/theme1.xml").decode("utf-8")
        slide2_xml = zf.read("ppt/slides/slide2.xml").decode("utf-8")
    assert SAFE_COLORS["accent1"] in theme_xml
    assert "微软雅黑" in theme_xml
    assert SAFE_COLORS["accent1"] in slide2_xml
    assert DEFAULT_THEME.palette.blue not in slide2_xml
    run_fonts = re.findall(
        r'<a:(latin|ea|cs)\b[^>]*\btypeface="([^"]+)"', slide2_xml
    )
    assert run_fonts
    assert {name for _tag, name in run_fonts} == {"微软雅黑"}

    notes = []
    table_cells = []
    for slide in prs.slides:
        notes.append(slide.notes_slide.notes_text_frame.text)
        for shape in slide.shapes:
            if shape.has_table:
                table_cells.extend(
                    cell.text
                    for row in shape.table.rows
                    for cell in row.cells
                )
    assert all(note.strip() for note in notes)
    assert "128" in table_cells and "32.5%" in table_cells

    out2 = tmp_path / "delivery2"
    rc2, _, err2 = _run_cli(
        capsys,
        [
            "generate",
            "--from",
            str(MD_FIXTURE),
            "--out",
            str(out2),
            "--template",
            str(template),
        ],
    )
    assert rc2 == 0, err2
    assert (out1 / "deck.pptx").read_bytes() == (out2 / "deck.pptx").read_bytes()
    assert (out1 / "report.json").read_bytes() == (out2 / "report.json").read_bytes()
    assert _sha(template) == template_sha


def test_template_font_policy_fallback_records_and_passes_static_gate(
    tmp_path, capsys, monkeypatch
) -> None:
    _install_fake_preview(monkeypatch)
    template = _make_template(
        tmp_path / "tpl-arial.pptx",
        width_in=10.0,
        height_in=7.5,
        colors=SAFE_COLORS,
        major="Arial",
        minor="Calibri",
    )
    out_dir = tmp_path / "delivery"
    rc, _, err = _run_cli(
        capsys,
        [
            "generate",
            "--from",
            str(MD_FIXTURE),
            "--out",
            str(out_dir),
            "--template",
            str(template),
        ],
    )
    assert rc == 0, err
    report = json.loads((out_dir / "report.json").read_text(encoding="utf-8"))
    theme_info = report["template"]["theme"]
    assert theme_info["source"] == "template"
    assert theme_info["palette_source"] == "template"
    assert theme_info["font_source"] == "default"
    assert theme_info["font_family"] == "Microsoft YaHei"
    fallbacks = theme_info["fallbacks"]
    assert any(
        note["code"] == "RD001"
        and note["detail"].startswith("font_family_fallback:")
        and "Arial" in note["detail"]
        for note in fallbacks
    )
    assert report["template"]["fallbacks"]
    prs = Presentation(str(out_dir / "deck.pptx"))
    assert run_gates(prs).ok
    with zipfile.ZipFile(out_dir / "deck.pptx") as zf:
        theme_xml = zf.read("ppt/theme/theme1.xml").decode("utf-8")
        slide2_xml = zf.read("ppt/slides/slide2.xml").decode("utf-8")
    assert "Microsoft YaHei" in theme_xml
    assert "Calibri" not in theme_xml
    run_fonts = re.findall(
        r'<a:(latin|ea|cs)\b[^>]*\btypeface="([^"]+)"', slide2_xml
    )
    assert run_fonts
    assert {name for _tag, name in run_fonts} == {"Microsoft YaHei"}
    assert {tag for tag, _name in run_fonts} == {"latin", "ea", "cs"}


def test_template_palette_contrast_fallback_is_explicit_and_readable(
    tmp_path, capsys, monkeypatch
) -> None:
    _install_fake_preview(monkeypatch)
    low_contrast = dict(SAFE_COLORS)
    low_contrast["accent1"] = "F0E6FF"
    template = _make_template(
        tmp_path / "tpl-low-contrast.pptx",
        colors=low_contrast,
        major="Microsoft YaHei",
        minor="Microsoft YaHei",
    )
    out_dir = tmp_path / "delivery"
    rc, _, err = _run_cli(
        capsys,
        [
            "generate",
            "--from",
            str(MD_FIXTURE),
            "--out",
            str(out_dir),
            "--template",
            str(template),
        ],
    )
    assert rc == 0, err
    report = json.loads((out_dir / "report.json").read_text(encoding="utf-8"))
    theme_info = report["template"]["theme"]
    assert theme_info["source"] == "template"
    assert theme_info["palette_source"] == "default"
    assert theme_info["font_source"] == "template"
    assert theme_info["palette"]["blue"] == DEFAULT_THEME.palette.blue
    assert any(
        note["code"] == "RD001"
        and note["detail"] == "palette_contrast_fallback"
        and "对比度" in note["message"]
        for note in theme_info["fallbacks"]
    )
    assert any(
        note["detail"] == "palette_contrast_fallback"
        for note in report["template"]["fallbacks"]
    )
    with zipfile.ZipFile(out_dir / "deck.pptx") as zf:
        theme_xml = zf.read("ppt/theme/theme1.xml").decode("utf-8")
    assert "F0E6FF" not in theme_xml
    assert DEFAULT_THEME.palette.blue in theme_xml
    prs = Presentation(str(out_dir / "deck.pptx"))
    assert run_gates(prs).ok
    assert report["quality"]["static"]["status"] == "passed"
    assert report["quality"]["visual"]["status"] == "passed"


def test_template_unparseable_theme_resets_to_valid_default_theme(
    tmp_path, capsys, monkeypatch
) -> None:
    _install_fake_preview(monkeypatch)
    template = _make_template(
        tmp_path / "tpl-empty-theme.pptx",
        width_in=10.0,
        height_in=7.5,
        empty_theme=True,
    )
    out_dir = tmp_path / "delivery"
    rc, _, err = _run_cli(
        capsys,
        [
            "generate",
            "--from",
            str(MD_FIXTURE),
            "--out",
            str(out_dir),
            "--template",
            str(template),
        ],
    )
    assert rc == 0, err
    report = json.loads((out_dir / "report.json").read_text(encoding="utf-8"))
    theme_info = report["template"]["theme"]
    assert theme_info["source"] == "default"
    assert theme_info["palette_source"] == "default"
    assert theme_info["font_source"] == "default"
    assert any(
        note["code"] == "RD001" and note["detail"] == "theme_xml_unavailable"
        for note in theme_info["fallbacks"]
    )
    assert report["template"]["layout"]["inherited"] is True
    with zipfile.ZipFile(out_dir / "deck.pptx") as zf:
        theme_xml = zf.read("ppt/theme/theme1.xml").decode("utf-8")
    assert "clrScheme" in theme_xml and "fontScheme" in theme_xml
    assert DEFAULT_THEME.palette.dark in theme_xml
    assert DEFAULT_THEME.palette.bg in theme_xml
    assert "Microsoft YaHei" in theme_xml
    prs = Presentation(str(out_dir / "deck.pptx"))
    assert prs.slide_width == Inches(10.0)
    assert run_gates(prs).ok


def test_template_layout_role_fallback_and_uninherited_boundary(tmp_path) -> None:
    template = _make_layout_fallback_template(tmp_path / "tpl-no-keywords.pptx")
    info = load_delivery_template(template)
    resolved = resolve_template_theme(info)
    document, research = ingest_and_plan(MD_FIXTURE)
    deck = build_deck_from_report(research, document)
    out = tmp_path / "fallback-roles.pptx"
    layout_meta = render_template_deck(deck, info, resolved.theme, out)
    assert layout_meta["inherited"] is True
    for role in ("cover", "section", "content", "summary"):
        entry = layout_meta["roles"][role]
        assert entry["matched_by"] == "fallback"
        assert entry["fallback_code"] == "RD006"
        assert entry["layout"] == "自定义版式1"
    assert layout_meta["fallbacks"]
    assert all(note["code"] == "RD006" for note in layout_meta["fallbacks"])
    prs = Presentation(str(out))
    assert all(slide.slide_layout.name == "自定义版式1" for slide in prs.slides)
    assert run_gates(prs).ok
    assert validate_pptx_package(out).ok

    # 无可用版式时显式回退默认基底，仍保留模板主题 token 与画布，不冒充继承版式
    broken_profile = replace(info.profile, layouts=[])
    broken_roles = {
        role: RoleLayout(
            role=role,
            layout=None,
            matched_by="fallback",
            reason="模板无可用版式",
            fallback_code="RD006",
        )
        for role in ("cover", "section", "content", "summary")
    }
    broken = replace(info, profile=broken_profile, role_layouts=broken_roles)
    out2 = tmp_path / "fallback-base.pptx"
    meta2 = render_template_deck(deck, broken, resolved.theme, out2)
    assert meta2["inherited"] is False
    assert any(note["code"] == "RD006" for note in meta2["fallbacks"])
    assert all(
        meta2["roles"][role]["layout"] is None
        and meta2["roles"][role]["fallback_code"] == "RD006"
        for role in ("cover", "section", "content", "summary")
    )
    payload = template_report_payload(broken, resolved, meta2)
    assert payload["layout"]["inherited"] is False
    assert payload["fallbacks"]
    prs2 = Presentation(str(out2))
    assert prs2.slide_width == Inches(10.0)
    assert prs2.slide_height == Inches(7.5)
    assert run_gates(prs2).ok
    assert validate_pptx_package(out2).ok


def test_template_error_paths_rc2_no_artifacts_and_preserve_existing(
    tmp_path, capsys, monkeypatch
) -> None:
    valid = _make_template(tmp_path / "valid.pptx")
    missing = tmp_path / "missing.pptx"
    directory = tmp_path / "template-dir.pptx"
    directory.mkdir()
    non_pptx = tmp_path / "template.txt"
    non_pptx.write_text("not a pptx", encoding="utf-8")
    corrupt = tmp_path / "corrupt.pptx"
    corrupt.write_bytes(b"not a zip package")
    not_presentation = tmp_path / "not-presentation.pptx"
    with zipfile.ZipFile(not_presentation, "w") as zf:
        zf.writestr("word/document.xml", "<w:document/>")
    symlink = tmp_path / "link-template.pptx"
    symlink.symlink_to(valid)

    external = _make_template(tmp_path / "external.pptx")
    def add_external(payload: dict[str, bytes]) -> None:
        name = "_rels/.rels"
        data = payload[name].decode("utf-8")
        rel = (
            '<Relationship Id="rId999" '
            'Type="http://schemas.openxmlformats.org/officeDocument/2006/'
            'relationships/hyperlink" Target="https://example.com" '
            'TargetMode="External"/>'
        )
        payload[name] = data.replace(
            "</Relationships>", rel + "</Relationships>", 1
        ).encode("utf-8")

    _mutate_zip(external, add_external)

    unsafe_zip = _make_template(tmp_path / "unsafe-member.pptx")
    with zipfile.ZipFile(unsafe_zip, "a") as zf:
        zf.writestr("../evil.txt", "evil")

    macro = _make_template(tmp_path / "macro.pptx")
    with zipfile.ZipFile(macro, "a") as zf:
        zf.writestr("ppt/vbaProject.bin", b"macro")

    dtd = _make_template(tmp_path / "dtd.pptx")
    def add_dtd(payload: dict[str, bytes]) -> None:
        name = _theme_member(payload)
        payload[name] = (
            '<!DOCTYPE theme [<!ENTITY xxe SYSTEM "file:///etc/passwd">]>'
            f'<a:theme xmlns:a="{_A}" name="Bad"/>'
        ).encode()

    _mutate_zip(dtd, add_dtd)

    cases = [
        (missing, "不存在"),
        (directory, "常规文件"),
        (symlink, "符号链接"),
        (non_pptx, "PPTX"),
        (corrupt, "PPTX"),
        (not_presentation, "PPTX"),
        (external, "外部关系"),
        (unsafe_zip, "包结构不安全"),
        (macro, "宏/ActiveX"),
        (dtd, "包结构不安全"),
    ]
    for bad, needle in cases:
        out_dir = tmp_path / f"out-{bad.stem}"
        out_dir.mkdir()
        (out_dir / "deck.pptx").write_bytes(b"OLD-DECK")
        (out_dir / "report.json").write_text("OLD-REPORT", encoding="utf-8")
        before = (
            _sha(bad) if bad.is_file() and not bad.is_symlink() else None
        )
        rc, stdout, stderr = _run_cli(
            capsys,
            [
                "generate",
                "--from",
                str(MD_FIXTURE),
                "--out",
                str(out_dir),
                "--template",
                str(bad),
            ],
        )
        assert rc == 2, (bad.name, stdout, stderr)
        assert stderr.startswith("错误：") and needle in stderr, (bad.name, stderr)
        assert (out_dir / "deck.pptx").read_bytes() == b"OLD-DECK"
        assert (out_dir / "report.json").read_text(encoding="utf-8") == "OLD-REPORT"
        assert sorted(path.name for path in out_dir.iterdir()) == [
            "deck.pptx",
            "report.json",
        ]
        if before is not None:
            assert _sha(bad) == before

    too_big = _make_template(tmp_path / "too-big.pptx")
    before_big = _sha(too_big)
    monkeypatch.setattr(template_module, "MAX_TEMPLATE_FILE_BYTES", 10)
    out_big = tmp_path / "out-too-big"
    rc, _, stderr = _run_cli(
        capsys,
        [
            "generate",
            "--from",
            str(MD_FIXTURE),
            "--out",
            str(out_big),
            "--template",
            str(too_big),
        ],
    )
    assert rc == 2 and stderr.startswith("错误：") and "大小上限" in stderr
    assert not out_big.exists()
    assert _sha(too_big) == before_big


def test_template_path_conflicts_rejected_read_only(tmp_path, capsys) -> None:
    out_dir = tmp_path / "delivery"
    out_dir.mkdir()
    template_in_out = _make_template(out_dir / "deck.pptx")
    before = _sha(template_in_out)
    rc, _, err = _run_cli(
        capsys,
        [
            "generate",
            "--from",
            str(MD_FIXTURE),
            "--out",
            str(out_dir),
            "--template",
            str(template_in_out),
        ],
    )
    assert rc == 2 and err.startswith("错误：") and "模板" in err
    assert "输出树" in err
    assert _sha(template_in_out) == before
    assert sorted(path.name for path in out_dir.iterdir()) == ["deck.pptx"]

    template = _make_template(tmp_path / "report-target.pptx")
    before2 = _sha(template)
    rc2, _, err2 = _run_cli(
        capsys,
        [
            "generate",
            "--from",
            str(MD_FIXTURE),
            "--out",
            str(tmp_path / "delivery2"),
            "--report",
            str(template),
            "--template",
            str(template),
        ],
    )
    assert rc2 == 2 and err2.startswith("错误：") and "--report" in err2
    assert _sha(template) == before2
    assert not (tmp_path / "delivery2").exists()


def test_template_render_failure_blocks_without_overwriting_delivery(
    tmp_path, capsys, monkeypatch
) -> None:
    _install_fake_preview(
        monkeypatch, raiser=PreviewUnavailableError("模拟缺少 soffice")
    )
    template = _make_template(tmp_path / "tpl.pptx")
    template_sha = _sha(template)
    out_dir = tmp_path / "delivery"
    out_dir.mkdir()
    (out_dir / "deck.pptx").write_bytes(b"OLD-DECK")
    (out_dir / "report.json").write_text("OLD-REPORT", encoding="utf-8")
    rc, _, err = _run_cli(
        capsys,
        [
            "generate",
            "--from",
            str(MD_FIXTURE),
            "--out",
            str(out_dir),
            "--template",
            str(template),
        ],
    )
    assert rc == 2 and err.startswith("错误：") and "渲染" in err
    assert (out_dir / "deck.pptx").read_bytes() == b"OLD-DECK"
    assert (out_dir / "report.json").read_text(encoding="utf-8") == "OLD-REPORT"
    assert sorted(path.name for path in out_dir.iterdir()) == [
        "deck.pptx",
        "report.json",
    ]
    assert _sha(template) == template_sha
    assert not any(path.name.startswith(".") for path in tmp_path.iterdir())


def test_multi_canvas_templates_keep_structure_text_notes_and_gates(
    tmp_path, capsys, monkeypatch
) -> None:
    _install_fake_preview(monkeypatch)
    cases = [
        ("4:3", 10.0, 7.5, "微软雅黑", "微软雅黑"),
        ("16:10", 13.333, 8.333, "Microsoft YaHei UI", "Microsoft YaHei UI"),
        ("custom", 12.0, 7.0, "Microsoft YaHei", "Microsoft YaHei"),
    ]
    structures = []
    for aspect_tag, width, height, major, minor in cases:
        template = _make_template(
            tmp_path / f"tpl-{aspect_tag.replace(':', 'x')}.pptx",
            width_in=width,
            height_in=height,
            major=major,
            minor=minor,
        )
        out_dir = tmp_path / f"out-{aspect_tag.replace(':', 'x')}"
        rc, _, err = _run_cli(
            capsys,
            [
                "generate",
                "--from",
                str(MD_FIXTURE),
                "--out",
                str(out_dir),
                "--template",
                str(template),
            ],
        )
        assert rc == 0, (aspect_tag, err)
        report = json.loads((out_dir / "report.json").read_text(encoding="utf-8"))
        tpl = report["template"]
        assert tpl["canvas"]["aspect"] == aspect_tag
        assert tpl["canvas"]["width_in"] == round(width, 3)
        assert tpl["canvas"]["height_in"] == round(height, 3)
        assert tpl["theme"]["palette_source"] == "template"
        assert tpl["theme"]["font_source"] == "template"
        assert tpl["theme"]["font_family"] == major
        assert report["quality"]["static"]["status"] == "passed"
        assert report["quality"]["ooxml"]["status"] == "passed"
        assert report["quality"]["visual"]["status"] == "passed"
        assert report["quality"]["visual"]["roles"] == [
            "cover",
            "content",
            "content",
            "content",
            "content",
            "summary",
        ]
        prs = Presentation(str(out_dir / "deck.pptx"))
        assert prs.slide_width == Inches(width)
        assert prs.slide_height == Inches(height)
        assert len(prs.slides) == 6
        assert run_gates(prs).ok
        assert validate_pptx_package(out_dir / "deck.pptx").ok
        slides = list(prs.slides)
        assert [slide.slide_layout.name for slide in slides][0] == "Title Slide"
        assert all(
            slide.slide_layout.name == "Title and Content"
            for slide in slides[1:]
        )
        notes = [slide.notes_slide.notes_text_frame.text for slide in prs.slides]
        assert all(note.strip() for note in notes)
        texts = _slide_xml_texts(prs)
        assert "企业级 AIOps 市场洞察报告" in "\n".join(texts)
        table_shapes = [
            shape
            for slide in prs.slides
            for shape in slide.shapes
            if shape.has_table
        ]
        assert len(table_shapes) == 1
        assert table_shapes[0].table.cell(0, 0).text == "维度"
        with zipfile.ZipFile(out_dir / "deck.pptx") as zf:
            theme_xml = zf.read("ppt/theme/theme1.xml").decode("utf-8")
            slide2_xml = zf.read("ppt/slides/slide2.xml").decode("utf-8")
        assert SAFE_COLORS["accent1"] in theme_xml
        assert SAFE_COLORS["accent1"] in slide2_xml
        assert major in theme_xml
        structures.append(
            {
                "page_count": len(prs.slides),
                "layout_names": [slide.slide_layout.name for slide in prs.slides],
                "texts": texts,
                "notes": notes,
                "table": [
                    [cell.text for cell in row.cells]
                    for row in table_shapes[0].table.rows
                ],
            }
        )

    assert all(item["page_count"] == structures[0]["page_count"] for item in structures)
    assert all(
        item["layout_names"] == structures[0]["layout_names"] for item in structures
    )
    assert all(item["texts"] == structures[0]["texts"] for item in structures)
    assert all(item["notes"] == structures[0]["notes"] for item in structures)
    assert all(item["table"] == structures[0]["table"] for item in structures)

    # 低于 16:9 的自定义 12×7 画布同样要保住 stat/track 文本容量；
    # md/txt/docx 不依赖外部工具始终完整验证，PDF 依赖 pdftotext 走环境分支。
    custom_template = tmp_path / "tpl-custom.pptx"
    for fixture in (DOCX_FIXTURE, TXT_FIXTURE):
        out_dir = tmp_path / f"custom-{fixture.stem}"
        rc, _, err = _run_cli(
            capsys,
            [
                "generate",
                "--from",
                str(fixture),
                "--out",
                str(out_dir),
                "--template",
                str(custom_template),
            ],
        )
        assert rc == 0, (fixture.name, err)
        report = json.loads((out_dir / "report.json").read_text(encoding="utf-8"))
        assert report["quality"]["static"]["status"] == "passed"
        assert report["quality"]["visual"]["status"] == "passed"
        prs = Presentation(str(out_dir / "deck.pptx"))
        assert len(prs.slides) == report["plan"]["pages"]
        notes = [slide.notes_slide.notes_text_frame.text for slide in prs.slides]
        assert all(note.strip() for note in notes)

    pdf_out = tmp_path / "custom-pdf"
    pdf_rc, _, pdf_err = _run_cli(
        capsys,
        [
            "generate",
            "--from",
            str(PDF_FIXTURE),
            "--out",
            str(pdf_out),
            "--template",
            str(custom_template),
        ],
    )
    if HAS_PDFTOTEXT:
        assert pdf_rc == 0, pdf_err
        pdf_report = json.loads(
            (pdf_out / "report.json").read_text(encoding="utf-8")
        )
        assert pdf_report["quality"]["static"]["status"] == "passed"
        assert pdf_report["quality"]["ooxml"]["status"] == "passed"
        assert pdf_report["quality"]["visual"]["status"] == "passed"
        assert pdf_report["plan"]["pages"] >= 3
        pdf_prs = Presentation(str(pdf_out / "deck.pptx"))
        assert len(pdf_prs.slides) == pdf_report["plan"]["pages"]
        pdf_notes = [
            slide.notes_slide.notes_text_frame.text for slide in pdf_prs.slides
        ]
        assert all(note.strip() for note in pdf_notes)
    else:
        assert pdf_rc == 2, (PDF_FIXTURE.name, pdf_err)
        assert pdf_err.startswith("错误：")
        assert "pdftotext" in pdf_err and "poppler-utils" in pdf_err
        assert not pdf_out.exists()
        assert not (tmp_path / "custom-pdf.pptx").exists()


def test_section_role_generation_render_gates_and_report(
    tmp_path, capsys, monkeypatch
) -> None:
    _install_fake_preview(monkeypatch)
    replay = _write_section_replay(tmp_path / "replay.json")
    template = _make_template(
        tmp_path / "tpl-brand.pptx",
        width_in=10.0,
        height_in=7.5,
        rename_cover="品牌封面",
        mark=True,
    )
    out_dir = tmp_path / "delivery"
    rc, _, err = _run_cli(
        capsys,
        [
            "generate",
            "--from",
            str(MD_FIXTURE),
            "--out",
            str(out_dir),
            "--replay",
            str(replay),
            "--template",
            str(template),
        ],
    )
    assert rc == 0, err
    report = json.loads((out_dir / "report.json").read_text(encoding="utf-8"))
    brief = json.loads((out_dir / "brief.json").read_text(encoding="utf-8"))
    assert [page["page_role"] for page in brief["pages"]] == [
        "cover",
        "content",
        "section",
        "content",
        "summary",
    ]
    assert [page["skeleton"] for page in brief["pages"]][2] is None
    assert report["quality"]["visual"]["roles"] == [
        "cover",
        "content",
        "section",
        "content",
        "summary",
    ]
    assert report["quality"]["static"]["status"] == "passed"
    assert report["quality"]["ooxml"]["status"] == "passed"
    assert report["quality"]["visual"]["status"] == "passed"
    assert report["review"]["ok"] is True
    assert report["template"]["layout"]["roles"]["section"]["layout"] == (
        "Section Header"
    )
    prs = Presentation(str(out_dir / "deck.pptx"))
    assert len(prs.slides) == 5
    assert [slide.slide_layout.name for slide in prs.slides] == [
        "品牌封面",
        "Title and Content",
        "Section Header",
        "Title and Content",
        "Title and Content",
    ]
    assert str(prs.slides[2].background.fill.fore_color.rgb) == SAFE_COLORS["dk2"]
    assert "二、客户痛点" in "\n".join(_slide_xml_texts(prs))
    section_notes = prs.slides[2].notes_slide.notes_text_frame.text
    assert "章节过渡" in section_notes
    assert limits_for("section") == (0.02, 0.70)
    assert limits_for("cover") == (0.02, 0.72)
    assert limits_for("summary") == (0.02, 0.60)
    assert limits_for("content")[0] > limits_for("cover")[0]
    assert run_gates(prs).ok


def test_template_theme_keeps_native_editable_table_and_chart(tmp_path) -> None:
    template = _make_template(tmp_path / "tpl-native.pptx")
    info = load_delivery_template(template)
    resolved = resolve_template_theme(info)
    deck = Deck(
        title="原生表格图表模板验证",
        pages=[
            Page(
                role="content",
                skeleton="table",
                title="关键指标表",
                table=[["指标", "数值"], ["市场规模", "128 亿元"]],
                note="表格口径备注",
            ),
            Page(
                role="content",
                skeleton="chart",
                title="趋势图",
                chart=ChartSpec(
                    kind="column",
                    categories=["2024", "2025", "2026E"],
                    series=[
                        ChartSeries(label="规模", values=[62, 96.6, 128]),
                        ChartSeries(label="增速", values=[22.0, 55.8, 32.5]),
                    ],
                ),
                note="图表口径备注",
            ),
        ],
    )
    assert deck.validate() == []
    out = tmp_path / "native-template.pptx"
    layout_meta = render_template_deck(deck, info, resolved.theme, out)
    assert layout_meta["inherited"] is True
    prs = Presentation(str(out))
    assert len(prs.slides) == 2
    table_shapes = [
        shape
        for slide in prs.slides
        for shape in slide.shapes
        if shape.has_table
    ]
    chart_shapes = [
        shape
        for slide in prs.slides
        for shape in slide.shapes
        if shape.has_chart
    ]
    assert len(table_shapes) == 1 and len(chart_shapes) == 1
    assert table_shapes[0].table.cell(1, 1).text == "128 亿元"
    chart = chart_shapes[0].chart
    assert len(chart.plots) == 1
    plot = chart.plots[0]
    assert [series.name for series in plot.series] == ["规模", "增速"]
    assert list(plot.series[0].values) == [62.0, 96.6, 128.0]
    assert [cat.label for cat in chart.plots[0].categories] == [
        "2024",
        "2025",
        "2026E",
    ]
    assert run_gates(prs).ok
    assert validate_pptx_package(out).ok
    with zipfile.ZipFile(out) as zf:
        names = zf.namelist()
    assert any(name.startswith("ppt/charts/") for name in names)
    assert not any(name.startswith("ppt/media/") for name in names)


def test_template_visual_gate_failure_blocks_without_overwriting(
    tmp_path, capsys, monkeypatch
) -> None:
    def blank_preview(pptx, out_dir=None, *, dpi=110):
        assert out_dir is not None
        out = Path(out_dir)
        out.mkdir(parents=True, exist_ok=True)
        count = len(Presentation(str(pptx)).slides)
        paths = []
        for index in range(1, count + 1):
            path = out / f"slide-{index}.png"
            Image.new("RGB", (640, 360), (255, 255, 255)).save(path)
            paths.append(path)
        return paths

    monkeypatch.setattr(delivery_module, "preview_pptx", blank_preview)
    template = _make_template(tmp_path / "tpl-blank-gate.pptx")
    before = _sha(template)
    out_dir = tmp_path / "delivery"
    out_dir.mkdir()
    (out_dir / "deck.pptx").write_bytes(b"OLD-DECK")
    (out_dir / "report.json").write_text("OLD-REPORT", encoding="utf-8")
    rc, _, err = _run_cli(
        capsys,
        [
            "generate",
            "--from",
            str(MD_FIXTURE),
            "--out",
            str(out_dir),
            "--template",
            str(template),
        ],
    )
    assert rc == 2 and err.startswith("错误：") and "视觉门未通过" in err
    assert (out_dir / "deck.pptx").read_bytes() == b"OLD-DECK"
    assert (out_dir / "report.json").read_text(encoding="utf-8") == "OLD-REPORT"
    assert _sha(template) == before


def test_default_generate_without_template_report_stays_compatible(
    tmp_path, capsys, monkeypatch
) -> None:
    _install_fake_preview(monkeypatch)
    out_dir = tmp_path / "delivery"
    rc, _, err = _run_cli(
        capsys, ["generate", "--from", str(MD_FIXTURE), "--out", str(out_dir)]
    )
    assert rc == 0, err
    report = json.loads((out_dir / "report.json").read_text(encoding="utf-8"))
    assert "template" not in report
    assert report["schema_version"] == DELIVERY_SCHEMA_VERSION
    assert report["quality"]["static"]["status"] == "passed"
    assert report["quality"]["ooxml"]["status"] == "passed"
    assert report["quality"]["visual"]["status"] == "passed"
    prs = Presentation(str(out_dir / "deck.pptx"))
    assert prs.slide_width == Inches(13.333)
    assert prs.slide_height == Inches(7.5)
    assert len(prs.slides) == 6


def test_template_real_render_dual_branch_visual_gates(tmp_path, capsys) -> None:
    template_43 = _make_template(
        tmp_path / "real-4x3.pptx",
        width_in=10.0,
        height_in=7.5,
        major="微软雅黑",
        minor="微软雅黑",
        rename_cover="品牌封面",
        mark=True,
    )
    before_43 = _sha(template_43)
    if HAS_RENDER_TOOLS:
        template_169 = _make_template(
            tmp_path / "real-16x9.pptx",
            width_in=13.333,
            height_in=7.5,
            major="Microsoft YaHei UI",
            minor="Microsoft YaHei UI",
            mark=True,
        )
        before_169 = _sha(template_169)
        for tag, template, aspect, ratio in (
            ("4x3", template_43, "4:3", 4 / 3),
            ("16x9", template_169, "16:9", 16 / 9),
        ):
            out_dir = tmp_path / f"real-{tag}"
            prev_dir = tmp_path / f"prev-{tag}"
            rc, _, err = _run_cli(
                capsys,
                [
                    "generate",
                    "--from",
                    str(MD_FIXTURE),
                    "--out",
                    str(out_dir),
                    "--preview",
                    "--preview-dir",
                    str(prev_dir),
                    "--template",
                    str(template),
                ],
            )
            assert rc == 0, (tag, err)
            report = json.loads((out_dir / "report.json").read_text(encoding="utf-8"))
            assert report["template"]["canvas"]["aspect"] == aspect
            assert report["quality"]["render"]["status"] == "passed"
            assert report["quality"]["visual"]["status"] == "passed"
            assert report["quality"]["static"]["status"] == "passed"
            assert report["quality"]["ooxml"]["status"] == "passed"
            assert report["quality"]["blocking"] == []
            pages = report["quality"]["visual"]["pages"]
            assert len(pages) == 6
            assert pages[0]["role"] == "cover"
            assert pages[-1]["role"] == "summary"
            for page in pages:
                if page["role"] == "content":
                    assert page["ink_ratio"] >= 0.15
                    assert page["max_empty_ratio"] <= 0.28
                assert page["issues"] == []
            pngs = sorted(prev_dir.glob("slide-*.png"))
            assert len(pngs) == 6
            with Image.open(pngs[0]) as img:
                assert abs(img.width / img.height - ratio) < 0.02
        assert _sha(template_43) == before_43
        assert _sha(template_169) == before_169
    else:
        out_dir = tmp_path / "real-missing-tools"
        rc, _, err = _run_cli(
            capsys,
            [
                "generate",
                "--from",
                str(MD_FIXTURE),
                "--out",
                str(out_dir),
                "--template",
                str(template_43),
            ],
        )
        assert rc == 2
        assert err.startswith("错误：") and "渲染" in err
        assert "soffice" in err or "pdftoppm" in err
        assert not out_dir.exists()
        assert _sha(template_43) == before_43
