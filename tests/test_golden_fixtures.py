"""SV-001/SV-002: Golden A/B fixture corpus integrity and reproducibility tests."""

from __future__ import annotations

import hashlib
import importlib.util
import re
import shutil
import subprocess
import xml.etree.ElementTree as ET
import zipfile
from pathlib import Path
from types import ModuleType

from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE
from pptx.oxml.ns import qn

from pptforge.refine.diagnose import diagnose_file
from pptforge.refine.extract import extract_deck
from pptforge.refine.plan import plan_deck

ROOT = Path(__file__).resolve().parents[1]
PRODUCT_DIR = ROOT / "examples" / "product"
DECK_NAMES = (
    "quarterly_review_ugly.pptx",
    "market_insight_ugly.pptx",
    "product_launch_ugly.pptx",
)
THEME_DECK_NAME = "theme_card_audit_ugly.pptx"
ALL_DECK_NAMES = DECK_NAMES + (THEME_DECK_NAME,)
DOC_NAMES = (
    "ai_ops_market_report.md",
    "manufacturing_upgrade_brief.txt",
    "quarterly_review_2026Q3.docx",
    "data_governance_policy_note.pdf",
)
GOLDEN_DOC = ROOT / "docs" / "design" / "product" / "golden-acceptance.md"
EXPECTED_MERGED_TEXTS = {
    "quarterly_review_ugly.pptx": ["合计 7,430（含渠道返点调整）"],
    "market_insight_ugly.pptx": ["王总监 / 陈经理（合并跟进）"],
    "product_launch_ugly.pptx": ["阶段 / 时间窗口"],
}


def _docx_members(path: Path) -> dict[str, bytes]:
    with zipfile.ZipFile(path) as zf:
        return {name: zf.read(name) for name in sorted(zf.namelist())}


def _is_merged_origin(table, row: int, column: int) -> bool:
    cell = table.cell(row, column)
    return cell.is_merge_origin and (
        cell.span_width > 1 or cell.span_height > 1
    )


def _load_generator() -> ModuleType:
    path = PRODUCT_DIR / "generate_fixtures.py"
    spec = importlib.util.spec_from_file_location("golden_generate_fixtures", path)
    assert spec is not None and spec.loader is not None
    module = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(module)
    return module


def _sha256(path: Path) -> str:
    return hashlib.sha256(path.read_bytes()).hexdigest()


def _pptx_signature(path: Path) -> list[dict]:
    prs = Presentation(str(path))
    slides: list[dict] = []
    for slide in prs.slides:
        shapes: list[dict] = []
        for shape in slide.shapes:
            item: dict = {
                "type": int(shape.shape_type),
                "name": shape.name,
            }
            if shape.has_text_frame:
                item["text"] = shape.text_frame.text
                item["fonts"] = sorted(
                    {
                        run.font.name or ""
                        for para in shape.text_frame.paragraphs
                        for run in para.runs
                    }
                )
                item["sizes"] = sorted(
                    {
                        round(run.font.size.pt, 2)
                        for para in shape.text_frame.paragraphs
                        for run in para.runs
                        if run.font.size is not None
                    }
                )
            if shape.has_table:
                table = shape.table
                item["table"] = {
                    "rows": [[cell.text for cell in row.cells] for row in table.rows],
                    "col_widths": [
                        round(col.width / 914400, 3) for col in table.columns
                    ],
                    "merged": [
                        [r, c]
                        for r in range(len(table.rows))
                        for c in range(len(table.columns))
                        if _is_merged_origin(table, r, c)
                    ],
                }
            if shape.has_chart:
                chart = shape.chart
                item["chart"] = {
                    "type": str(chart.chart_type),
                    "categories": [str(c) for c in chart.plots[0].categories],
                    "series": [
                        [str(series.name), [float(v) for v in series.values]]
                        for series in chart.series
                    ],
                }
            if shape.shape_type == MSO_SHAPE_TYPE.PICTURE:
                item["picture"] = {
                    "crop": [
                        round(shape.crop_left, 3),
                        round(shape.crop_right, 3),
                        round(shape.crop_top, 3),
                        round(shape.crop_bottom, 3),
                    ],
                    "rotation": round(float(shape.rotation or 0.0), 2),
                    "alt": shape._element.nvPicPr.cNvPr.get("descr"),
                }
            shapes.append(item)
        notes = (
            slide.notes_slide.notes_text_frame.text
            if slide.has_notes_slide
            else ""
        )
        slides.append({"shapes": shapes, "notes": notes})
    return slides


def test_generator_is_deterministic_and_matches_committed_corpus(
    tmp_path: Path,
) -> None:
    module = _load_generator()
    first = tmp_path / "first"
    second = tmp_path / "second"
    module.generate_corpus(first)
    module.generate_corpus(second)

    rel_names = sorted(
        str(path.relative_to(first))
        for path in first.rglob("*")
        if path.is_file()
    )
    assert rel_names == sorted(
        [f"ugly_decks/{name}" for name in ALL_DECK_NAMES]
        + [f"source_docs/{name}" for name in DOC_NAMES]
    )
    for rel in rel_names:
        assert _sha256(first / rel) == _sha256(second / rel), rel
        assert (PRODUCT_DIR / rel).is_file(), rel

    for name in ("ai_ops_market_report.md", "manufacturing_upgrade_brief.txt"):
        rel = f"source_docs/{name}"
        assert _sha256(PRODUCT_DIR / rel) == _sha256(first / rel), rel
    committed_pdf = PRODUCT_DIR / "source_docs" / "data_governance_policy_note.pdf"
    generated_pdf = first / "source_docs" / "data_governance_policy_note.pdf"
    assert committed_pdf.read_bytes() == generated_pdf.read_bytes()
    committed_docx = PRODUCT_DIR / "source_docs" / "quarterly_review_2026Q3.docx"
    generated_docx = first / "source_docs" / "quarterly_review_2026Q3.docx"
    assert _docx_members(committed_docx) == _docx_members(generated_docx)

    for name in ALL_DECK_NAMES:
        committed = PRODUCT_DIR / "ugly_decks" / name
        regenerated = first / "ugly_decks" / name
        assert _pptx_signature(committed) == _pptx_signature(regenerated), name
        assert _sha256(committed) == _sha256(regenerated), name


def test_ugly_decks_cover_required_pathologies() -> None:
    for name in DECK_NAMES:
        path = PRODUCT_DIR / "ugly_decks" / name
        prs = Presentation(str(path))
        assert len(prs.slides) == 6
        assert all(slide.has_notes_slide for slide in prs.slides)

        fonts: set[str] = set()
        sizes: set[float] = set()
        has_table = False
        has_chart = False
        has_picture = False
        per_slide_boxes: list[
            list[tuple[float, float, float, float, int]]
        ] = []
        for slide in prs.slides:
            slide_boxes: list[tuple[float, float, float, float, int]] = []
            for shape in slide.shapes:
                if shape.has_text_frame:
                    for para in shape.text_frame.paragraphs:
                        for run in para.runs:
                            if run.font.name:
                                fonts.add(run.font.name)
                            if run.font.size is not None:
                                sizes.add(round(run.font.size.pt, 2))
                    if shape.text_frame.text.strip() and shape.left is not None:
                        slide_boxes.append(
                            (
                                float(shape.left) / 914400,
                                float(shape.top) / 914400,
                                float(shape.width) / 914400,
                                float(shape.height) / 914400,
                                len(shape.text_frame.text),
                            )
                        )
                if shape.has_table:
                    table = shape.table
                    widths = {round(col.width / 914400, 3) for col in table.columns}
                    merged = [
                        (r, c)
                        for r in range(len(table.rows))
                        for c in range(len(table.columns))
                        if _is_merged_origin(table, r, c)
                    ]
                    has_table = has_table or (len(widths) > 1 and bool(merged))
                if shape.has_chart:
                    chart = shape.chart
                    has_chart = has_chart or (
                        len(chart.series) >= 1 and len(chart.plots[0].categories) >= 4
                    )
                if shape.shape_type == MSO_SHAPE_TYPE.PICTURE:
                    cropped = any(
                        abs(value) > 0.01
                        for value in (
                            shape.crop_left,
                            shape.crop_right,
                            shape.crop_top,
                            shape.crop_bottom,
                        )
                    )
                    has_picture = has_picture or (
                        cropped and abs(float(shape.rotation or 0.0)) > 0.0
                    )
            per_slide_boxes.append(slide_boxes)

        boxes = [box for slide_boxes in per_slide_boxes for box in slide_boxes]
        assert "Microsoft YaHei" not in fonts
        assert any(size < 13 for size in sizes)
        assert len(sizes) >= 4
        assert has_table
        assert has_chart
        assert has_picture
        assert any(
            chars >= 120 and height <= 0.9
            for _, _, _, height, chars in boxes
        )
        overlaps = []
        for slide_boxes in per_slide_boxes:
            for index, first in enumerate(slide_boxes):
                for second in slide_boxes[index + 1 :]:
                    width = min(
                        first[0] + first[2], second[0] + second[2]
                    ) - max(first[0], second[0])
                    height = min(
                        first[1] + first[3], second[1] + second[3]
                    ) - max(first[1], second[1])
                    overlaps.append(max(0.0, width) * max(0.0, height))
        assert max(overlaps, default=0.0) > 0.15

        merged_texts = []
        for slide in prs.slides:
            for shape in slide.shapes:
                if not shape.has_table:
                    continue
                table = shape.table
                for r_idx in range(len(table.rows)):
                    for c_idx in range(len(table.columns)):
                        if _is_merged_origin(table, r_idx, c_idx):
                            merged_texts.append(table.cell(r_idx, c_idx).text)
        assert merged_texts == EXPECTED_MERGED_TEXTS[name], name

        report = diagnose_file(path)
        assert report.slide_count == 6
        assert report.findings

        ir = extract_deck(path)
        assert len(ir.slides) == 6
        plan = plan_deck(path, strategy="optimize")
        assert len(plan.pages) == 6
        assert plan.pages[1].action != "layout"
        assert not any(
            "P2 " in str(note.get("message", "")) for note in plan.fallbacks
        )
        assert plan.unsupported == []
        assert plan.needs_user == []


def _collect_spec_strings(value) -> set[str]:
    if isinstance(value, str):
        return {value}
    if isinstance(value, dict):
        strings: set[str] = set()
        for item in value.values():
            strings |= _collect_spec_strings(item)
        return strings
    if isinstance(value, (list, tuple)):
        strings = set()
        for item in value:
            strings |= _collect_spec_strings(item)
        return strings
    return set()


def _theme_deck_visible_texts(prs) -> set[str]:
    texts: set[str] = set()
    for slide in prs.slides:
        for shape in slide.shapes:
            if shape.has_text_frame:
                for para in shape.text_frame.paragraphs:
                    for run in para.runs:
                        if run.text:
                            texts.add(run.text)
            if shape.has_table:
                for row in shape.table.rows:
                    for cell in row.cells:
                        for para in cell.text_frame.paragraphs:
                            for run in para.runs:
                                if run.text:
                                    texts.add(run.text)
            if shape.has_chart:
                chart = shape.chart
                if chart.has_title and chart.chart_title is not None:
                    texts.add(chart.chart_title.text_frame.text)
                plots = list(chart.plots)
                if plots:
                    texts.update(str(category) for category in plots[0].categories)
                texts.update(str(series.name) for series in chart.series)
        if slide.has_notes_slide:
            texts.add(slide.notes_slide.notes_text_frame.text)
    return texts


def test_theme_card_audit_fixture_matches_real_case_pathologies() -> None:
    path = PRODUCT_DIR / "ugly_decks" / THEME_DECK_NAME
    assert path.is_file()
    prs = Presentation(str(path))
    assert len(prs.slides) == 4

    notes = [
        slide.notes_slide.notes_text_frame.text
        for slide in prs.slides
        if slide.has_notes_slide
    ]
    assert len(notes) == 4
    assert [note.split("：", 1)[0] for note in notes] == ["P1", "P2", "P3", "P4"]

    auto_with_style: list[str] = []
    text_bearing: list[str] = []
    decorative: list[str] = []
    fonts: set[str] = set()
    sizes: set[float] = set()
    small_label_runs = 0
    table_count = 0
    chart_count = 0
    for slide in prs.slides:
        for shape in slide.shapes:
            if shape.shape_type == MSO_SHAPE_TYPE.AUTO_SHAPE:
                style = shape._element.find(qn("p:style"))
                assert style is not None, shape.name
                assert shape._element.spPr.find(qn("a:prstGeom")) is not None
                auto_with_style.append(shape.name)
                has_text = bool(
                    shape.has_text_frame and shape.text_frame.text.strip()
                )
                if has_text:
                    text_bearing.append(shape.name)
                else:
                    decorative.append(shape.name)
            if shape.has_text_frame:
                for para in shape.text_frame.paragraphs:
                    for run in para.runs:
                        if run.font.name:
                            fonts.add(run.font.name)
                        if run.font.size is not None:
                            size = round(run.font.size.pt, 2)
                            sizes.add(size)
                            if 9 <= size <= 13:
                                small_label_runs += 1
            if shape.has_table:
                table_count += 1
                for row in shape.table.rows:
                    for cell in row.cells:
                        for para in cell.text_frame.paragraphs:
                            for run in para.runs:
                                if run.font.name:
                                    fonts.add(run.font.name)
                                if run.font.size is not None:
                                    size = round(run.font.size.pt, 2)
                                    sizes.add(size)
                                    if 9 <= size <= 13:
                                        small_label_runs += 1
            if shape.has_chart:
                chart_count += 1

    assert len(auto_with_style) >= 15
    assert len(text_bearing) >= 3
    assert len(decorative) >= 5
    assert "微软雅黑" in fonts
    assert "Consolas" in fonts
    assert {9.0, 10.0, 11.0, 12.0, 13.0}.issubset(sizes)
    assert small_label_runs >= 20
    assert table_count >= 1
    assert chart_count >= 1

    with zipfile.ZipFile(path) as zf:
        slide_xml = b"".join(
            zf.read(name)
            for name in zf.namelist()
            if re.fullmatch(r"ppt/slides/slide\d+\.xml", name)
        )
        assert len(re.findall(rb"<p:style[ >]", slide_xml)) >= 15
        assert not any(name.startswith("ppt/media/") for name in zf.namelist())

    report = diagnose_file(path)
    assert report.slide_count == 4
    st002 = sum(1 for finding in report.findings if finding.code == "ST002")
    st001 = sum(1 for finding in report.findings if finding.code == "ST001")
    assert st002 >= 15
    assert st001 >= 3


def test_theme_card_audit_fixture_has_no_private_content() -> None:
    module = _load_generator()
    allowed = _collect_spec_strings(module.THEME_DECK)
    assert allowed
    path = PRODUCT_DIR / "ugly_decks" / THEME_DECK_NAME
    prs = Presentation(str(path))
    visible = _theme_deck_visible_texts(prs)
    assert visible <= allowed
    joined = "\n".join(sorted(visible))
    for marker in ("合成", "指标 A", "阶段 1", "说明文本"):
        assert marker in joined
    for text in allowed:
        assert not re.search(
            r"(/home/|/Users/|[A-Za-z]:\\\\|https?://|@)", text
        ), text
    with zipfile.ZipFile(path) as zf:
        assert not any(name.startswith("ppt/media/") for name in zf.namelist())
        for name in zf.namelist():
            if name.endswith(".rels"):
                assert b'TargetMode="External"' not in zf.read(name)


def test_source_docs_are_valid_and_reusable() -> None:
    docs = PRODUCT_DIR / "source_docs"
    md = (docs / "ai_ops_market_report.md").read_text(encoding="utf-8")
    assert "# 企业级 AIOps" in md
    assert "| 维度 |" in md
    assert "32.5%" in md
    txt = (docs / "manufacturing_upgrade_brief.txt").read_text(encoding="utf-8")
    assert "制造业务数字化升级说明" in txt
    assert "72%" in txt and "81%" in txt

    docx = docs / "quarterly_review_2026Q3.docx"
    with zipfile.ZipFile(docx) as zf:
        names = set(zf.namelist())
        assert "word/document.xml" in names
        assert "word/styles.xml" in names
        assert "[Content_Types].xml" in names
        document = zf.read("word/document.xml")
    root = ET.fromstring(document)
    ns = {"w": "http://schemas.openxmlformats.org/wordprocessingml/2006/main"}
    text = "".join(node.text or "" for node in root.findall(".//w:t", ns))
    assert "2026 年第三季度经营复盘" in text
    assert "7,430" in text
    assert root.find(".//w:tbl", ns) is not None

    pdf = docs / "data_governance_policy_note.pdf"
    raw = pdf.read_bytes()
    assert raw.startswith(b"%PDF-1.4")
    assert raw.rstrip().endswith(b"%%EOF")
    length_match = re.search(rb"/Length (\d+)", raw)
    assert length_match is not None
    stream_start = raw.index(b"stream\n") + len(b"stream\n")
    stream_end = raw.index(b"endstream", stream_start)
    assert stream_end - stream_start == int(length_match.group(1)) == 1043
    startxref = int(raw.split(b"startxref\n")[1].split(b"\n")[0])
    assert startxref == 1432
    assert raw[startxref : startxref + 5] == b"xref\n"
    pdftotext = shutil.which("pdftotext")
    if pdftotext:
        proc = subprocess.run(
            [pdftotext, str(pdf), "-"],
            capture_output=True,
            text=True,
            check=False,
        )
        assert proc.returncode == 0
        assert "Data Governance Policy Note" in proc.stdout
        assert "Access review completion" in proc.stdout
    else:
        assert b"Data Governance Policy Note" in raw


def test_golden_acceptance_doc_lists_corpus_and_gates() -> None:
    assert GOLDEN_DOC.is_file()
    text = GOLDEN_DOC.read_text(encoding="utf-8")
    for name in ALL_DECK_NAMES + DOC_NAMES:
        assert name in text, name
    for keyword in (
        "RF-022",
        "RF-023",
        "GEN-001",
        "GEN-002",
        "GEN-003",
        "check-visual",
        "validate_pptx_package",
        "人评签收",
        "尚未通过",
        "脱敏",
        "p:style",
    ):
        assert keyword in text, keyword
