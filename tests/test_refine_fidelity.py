"""RF-020 regression: table geometry/merges/style and picture crop/rotation fidelity."""

from __future__ import annotations

import hashlib
import re
import zipfile
from copy import deepcopy
from pathlib import Path

import pytest
from PIL import Image
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE_TYPE
from pptx.oxml.ns import qn
from pptx.util import Inches, Pt

from pptforge.gates.ooxml import validate_pptx_package
from pptforge.refine.extract import extract_deck
from pptforge.refine.plan import plan_deck
from pptforge.refine.transform import transform_deck


def _sha(path: Path) -> str:
    return hashlib.sha256(path.read_bytes()).hexdigest()


def _zip_bytes(path: Path, member: str) -> bytes:
    with zipfile.ZipFile(path) as zf:
        return zf.read(member)


def _replace_zip_member(path: Path, member: str, data: bytes) -> None:
    tmp = path.with_suffix(".tmp.zip")
    with zipfile.ZipFile(path) as in_zip, zipfile.ZipFile(
        tmp, "w", zipfile.ZIP_DEFLATED
    ) as out_zip:
        for info in in_zip.infolist():
            payload = data if info.filename == member else in_zip.read(info.filename)
            out_zip.writestr(info, payload)
    tmp.replace(path)


def _fidelity_source(tmp_path: Path) -> Path:
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    box = slide.shapes.add_textbox(Inches(0.8), Inches(0.5), Inches(8), Inches(0.7))
    box.name = "标题"
    run = box.text_frame.paragraphs[0].add_run()
    run.text = "表格与图片保真"
    run.font.name = "Microsoft YaHei"
    run.font.size = Pt(28)
    run.font.color.rgb = RGBColor.from_string("0B1F3A")

    table = slide.shapes.add_table(
        3, 3, Inches(0.8), Inches(1.5), Inches(6), Inches(2.4)
    ).table
    values = [
        ["列A", "列B", "列C"],
        ["行1", "合并区", "值1"],
        ["行2", "值2", "值3"],
    ]
    table.cell(1, 1).merge(table.cell(2, 2))
    for ri, row in enumerate(values):
        for ci, text in enumerate(row):
            if (ri, ci) in {(1, 2), (2, 1), (2, 2)}:
                continue
            table.cell(ri, ci).text = text
    for ci, width in enumerate((2.0, 1.0, 3.0)):
        table.columns[ci].width = Inches(width)
    for ri, height in enumerate((0.5, 0.8, 1.1)):
        table.rows[ri].height = Inches(height)
    tbl_pr = table._tbl.tblPr
    style_el = tbl_pr.find(qn("a:tableStyleId"))
    assert style_el is not None
    style_el.text = "{11111111-2222-3333-4444-555555555555}"
    tbl_pr.set("firstRow", "0")
    tbl_pr.set("bandRow", "0")
    tbl_pr.set("firstCol", "1")

    image_path = tmp_path / "photo.png"
    Image.new("RGB", (120, 80), (30, 90, 150)).save(image_path)
    picture = slide.shapes.add_picture(
        str(image_path), Inches(8), Inches(1.5), Inches(3.6), Inches(2.4)
    )
    picture.name = "裁切主图"
    picture._element.nvPicPr.cNvPr.set("descr", "裁切图片")
    picture.crop_left = 0.1
    picture.crop_right = 0.2
    picture.crop_top = 0.05
    picture.crop_bottom = 0.15
    picture.rotation = 12.0
    slide.notes_slide.notes_text_frame.text = "保真备注"
    path = tmp_path / "fidelity.pptx"
    prs.save(str(path))
    return path


def test_extract_table_and_picture_fidelity_fields(tmp_path: Path) -> None:
    src = _fidelity_source(tmp_path)
    before = _sha(src)
    ir = extract_deck(src)
    elements = {e.kind: e for e in ir.all_elements()}
    table = elements["table"]
    assert table.table_rows == [
        ["列A", "列B", "列C"],
        ["行1", "合并区", ""],
        ["行2", "", ""],
    ]
    assert table.table_col_widths_in == pytest.approx([2.0, 1.0, 3.0], abs=0.01)
    assert table.table_row_heights_in == pytest.approx([0.5, 0.8, 1.1], abs=0.01)
    assert table.table_merged_cells == [[1, 1, 2, 2]]
    assert table.table_style_id == "{11111111-2222-3333-4444-555555555555}"
    assert table.table_style_flags == {
        "firstRow": False,
        "bandRow": False,
        "firstCol": True,
        "lastCol": False,
        "bandCol": False,
        "lastRow": False,
        "rtl": False,
    }
    picture = elements["picture"]
    assert picture.name == "裁切主图"
    assert picture.alt_text == "裁切图片"
    assert picture.crop_left == pytest.approx(0.1)
    assert picture.crop_right == pytest.approx(0.2)
    assert picture.crop_top == pytest.approx(0.05)
    assert picture.crop_bottom == pytest.approx(0.15)
    assert picture.rotation_deg == pytest.approx(12.0)
    assert ir.validate() == []
    assert extract_deck(src).to_dict() == ir.to_dict()
    assert _sha(src) == before


def test_transform_preserves_table_and_picture_fidelity(tmp_path: Path) -> None:
    src = _fidelity_source(tmp_path)
    before = _sha(src)
    plan = plan_deck(src)
    assert plan.unsupported == []
    out = tmp_path / "out" / "fidelity.pptx"
    report = transform_deck(src, out, plan=plan)

    assert report.coverage == {
        "total": 3,
        "preserved": 3,
        "unsupported": 0,
        "needs_user": 0,
    }
    table_mapping = next(m for m in report.mappings if m.kind == "table")
    assert "样式引用" in table_mapping.note
    assert "合并单元格" in table_mapping.note
    assert _sha(src) == before
    assert validate_pptx_package(out).ok
    assert _zip_bytes(out, "ppt/tableStyles.xml") == _zip_bytes(
        src, "ppt/tableStyles.xml"
    )

    rebuilt = extract_deck(out)
    re_elements = {e.kind: e for e in rebuilt.all_elements()}
    table = re_elements["table"]
    assert table.table_rows == [
        ["列A", "列B", "列C"],
        ["行1", "合并区", ""],
        ["行2", "", ""],
    ]
    assert table.table_merged_cells == [[1, 1, 2, 2]]
    assert table.table_style_id == "{11111111-2222-3333-4444-555555555555}"
    assert table.table_style_flags == {
        "firstRow": False,
        "bandRow": False,
        "firstCol": True,
        "lastCol": False,
        "bandCol": False,
        "lastRow": False,
        "rtl": False,
    }
    assert sum(table.table_col_widths_in) == pytest.approx(6.0, abs=0.05)
    ratios = [
        value / sum(table.table_col_widths_in) for value in table.table_col_widths_in
    ]
    assert ratios == pytest.approx([2 / 6, 1 / 6, 3 / 6], abs=0.02)
    height_ratios = [
        value / sum(table.table_row_heights_in) for value in table.table_row_heights_in
    ]
    assert height_ratios == pytest.approx([0.5 / 2.4, 0.8 / 2.4, 1.1 / 2.4], abs=0.02)
    picture = re_elements["picture"]
    assert picture.name == "裁切主图"
    assert picture.alt_text == "裁切图片"
    assert picture.crop_left == pytest.approx(0.1, abs=0.001)
    assert picture.crop_right == pytest.approx(0.2, abs=0.001)
    assert picture.crop_top == pytest.approx(0.05, abs=0.001)
    assert picture.crop_bottom == pytest.approx(0.15, abs=0.001)
    assert picture.rotation_deg == pytest.approx(12.0, abs=0.01)
    assert rebuilt.slides[0].notes == "保真备注"

    prs = Presentation(str(out))
    table_shapes = [s for s in prs.slides[0].shapes if getattr(s, "has_table", False)]
    assert len(table_shapes) == 1
    out_table = table_shapes[0].table
    assert out_table.cell(1, 1).is_merge_origin
    assert out_table.cell(1, 1).span_height == 2
    assert out_table.cell(1, 1).span_width == 2
    assert out_table.cell(1, 1).text == "合并区"
    assert out_table.cell(2, 2).is_spanned
    out_table_shape = table_shapes[0]
    assert sum(col.width for col in out_table.columns) == out_table_shape.width
    assert sum(row.height for row in out_table.rows) == out_table_shape.height
    tbl_pr = out_table._tbl.tblPr
    style_el = tbl_pr.find(qn("a:tableStyleId"))
    assert style_el is not None
    assert style_el.text == "{11111111-2222-3333-4444-555555555555}"
    assert tbl_pr.get("firstRow") == "0"
    assert tbl_pr.get("bandRow") == "0"
    assert tbl_pr.get("firstCol") == "1"
    assert tbl_pr.get("lastCol") == "0"
    assert tbl_pr.get("bandCol") == "0"
    assert tbl_pr.get("lastRow") == "0"
    assert tbl_pr.get("rtl") == "0"
    pic_shapes = [
        s for s in prs.slides[0].shapes if s.shape_type == MSO_SHAPE_TYPE.PICTURE
    ]
    assert len(pic_shapes) == 1
    out_pic = pic_shapes[0]
    assert out_pic.name == "裁切主图"
    assert out_pic.crop_left == pytest.approx(0.1, abs=0.001)
    assert out_pic.crop_right == pytest.approx(0.2, abs=0.001)
    assert out_pic.crop_top == pytest.approx(0.05, abs=0.001)
    assert out_pic.crop_bottom == pytest.approx(0.15, abs=0.001)
    assert out_pic.rotation == pytest.approx(12.0, abs=0.01)
    assert out_pic._element.nvPicPr.cNvPr.get("descr") == "裁切图片"


def test_invalid_table_picture_ir_fields_return_problems(tmp_path: Path) -> None:
    src = _fidelity_source(tmp_path)
    bad = deepcopy(extract_deck(src))
    elements = {e.kind: e for e in bad.all_elements()}
    table = elements["table"]
    table.table_col_widths_in = [2.0, -1.0]
    table.table_row_heights_in = ["bad"]
    table.table_merged_cells = [[1, 1, 5, 2], [0, 0, 1, 1], [0, 0, 2, 2], [1, 1, 2, 2]]
    table.table_style_flags = {"firstRow": "yes"}  # type: ignore[dict-item]
    picture = elements["picture"]
    picture.crop_left = float("nan")
    picture.crop_right = "0.2"  # type: ignore[assignment]
    picture.rotation_deg = float("nan")
    problems = bad.validate()
    assert any("table_col_widths_in" in problem for problem in problems)
    assert any("table_row_heights_in" in problem for problem in problems)
    assert any("table 合并区域越界" in problem for problem in problems)
    assert any("table 合并区域退化" in problem for problem in problems)
    assert any("table 合并区域重叠" in problem for problem in problems)
    assert any("table_style_flags" in problem for problem in problems)
    assert any("crop_left" in problem for problem in problems)
    assert any("crop_right" in problem for problem in problems)
    assert any("rotation_deg" in problem for problem in problems)
    assert extract_deck(src).validate() == []


def test_table_without_tblpr_extracts_and_rebuilds(tmp_path: Path) -> None:
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    table = slide.shapes.add_table(
        2, 2, Inches(1), Inches(1), Inches(4), Inches(1.4)
    ).table
    table.cell(0, 0).text = "A"
    table.cell(0, 1).text = "B"
    table.cell(1, 0).text = "C"
    table.cell(1, 1).text = "D"
    tbl = table._tbl
    tbl_pr = tbl.tblPr
    assert tbl_pr is not None
    tbl.remove(tbl_pr)
    src = tmp_path / "no_tblpr.pptx"
    prs.save(str(src))

    ir = extract_deck(src)
    element = next(e for e in ir.all_elements() if e.kind == "table")
    assert element.table_style_id is None
    assert element.table_style_flags == {
        "firstRow": False,
        "bandRow": False,
        "firstCol": False,
        "lastCol": False,
        "bandCol": False,
        "lastRow": False,
        "rtl": False,
    }
    assert element.table_rows == [["A", "B"], ["C", "D"]]
    out = tmp_path / "out" / "no_tblpr.pptx"
    report = transform_deck(src, out)
    assert report.coverage["preserved"] == 1
    mapping = report.mappings[0]
    assert "样式引用" not in mapping.note
    assert "列宽比例" in mapping.note
    rebuilt = Presentation(str(out))
    out_tables = [s for s in rebuilt.slides[0].shapes if getattr(s, "has_table", False)]
    assert len(out_tables) == 1
    out_tbl_pr = out_tables[0].table._tbl.tblPr
    assert out_tbl_pr.find(qn("a:tableStyleId")) is None
    assert out_tbl_pr.get("firstRow") == "0"
    assert out_tbl_pr.get("bandRow") == "0"
    assert validate_pptx_package(out).ok


def test_table_style_flag_defaults_are_explicit_and_picture_negative_crop(
    tmp_path: Path,
) -> None:
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    table = slide.shapes.add_table(
        2, 2, Inches(1), Inches(1), Inches(4), Inches(1.4)
    ).table
    table.cell(0, 0).text = "A"
    tbl_pr = table._tbl.tblPr
    assert tbl_pr is not None
    tbl_pr.attrib.pop("firstRow", None)
    tbl_pr.attrib.pop("bandRow", None)
    image_path = tmp_path / "neg.png"
    Image.new("RGB", (80, 60), (20, 40, 60)).save(image_path)
    picture = slide.shapes.add_picture(
        str(image_path), Inches(6), Inches(1), Inches(2), Inches(1.5)
    )
    picture.crop_left = -0.1
    picture.crop_top = 0.05
    path = tmp_path / "flags_crop.pptx"
    prs.save(str(path))

    ir = extract_deck(path)
    elements = {e.kind: e for e in ir.all_elements()}
    assert elements["table"].table_style_flags == {
        "firstRow": False,
        "bandRow": False,
        "firstCol": False,
        "lastCol": False,
        "bandCol": False,
        "lastRow": False,
        "rtl": False,
    }
    assert elements["picture"].crop_left == pytest.approx(-0.1, abs=0.001)
    assert elements["picture"].crop_top == pytest.approx(0.05, abs=0.001)
    assert ir.validate() == []

    out = tmp_path / "out" / "flags_crop.pptx"
    report = transform_deck(path, out)
    assert report.coverage["preserved"] == 2
    rebuilt = extract_deck(out)
    re_elements = {e.kind: e for e in rebuilt.all_elements()}
    assert re_elements["table"].table_style_flags["firstRow"] is False
    assert re_elements["table"].table_style_flags["bandRow"] is False
    assert re_elements["picture"].crop_left == pytest.approx(-0.1, abs=0.001)
    assert validate_pptx_package(out).ok


def test_relaxed_crop_range_and_degenerate_merge_transform(tmp_path: Path) -> None:
    from dataclasses import replace

    from pptforge.refine.transform import _place_element

    src = _fidelity_source(tmp_path)
    ir = extract_deck(src)
    out_of_range = deepcopy(ir)
    picture = next(e for e in out_of_range.all_elements() if e.kind == "picture")
    picture.crop_left = -1.5
    picture.crop_right = 2.0
    problems = out_of_range.validate()
    assert any("crop_left" in problem for problem in problems)
    assert any("crop_right" in problem for problem in problems)

    table = next(e for e in ir.all_elements() if e.kind == "table")
    prs = Presentation()
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    status, note = _place_element(
        slide,
        replace(table, table_merged_cells=[[0, 0, 1, 1]]),
        (1.0, 1.0, 4.0, 2.0),
        {},
        {},
    )
    assert status == "needs_user"
    assert "表格重建失败" in note
    assert len(slide.shapes) == 0
    overlap_status, overlap_note = _place_element(
        slide,
        replace(table, table_merged_cells=[[0, 0, 2, 2], [1, 1, 2, 2]]),
        (1.0, 1.0, 4.0, 2.0),
        {},
        {},
    )
    assert overlap_status == "needs_user"
    assert "表格重建失败" in overlap_note
    assert len(slide.shapes) == 0

    from pptforge.refine.transform import _load_media

    picture_element = next(e for e in ir.all_elements() if e.kind == "picture")
    media = _load_media(src, {picture_element.media_part})
    media_by_sha = {asset.sha256: asset.part_name for asset in ir.media}
    bad_picture_status, bad_picture_note = _place_element(
        slide,
        replace(picture_element, alt_text=123),  # type: ignore[arg-type]
        (1.0, 1.0, 2.0, 2.0),
        media,
        media_by_sha,
    )
    assert bad_picture_status == "needs_user"
    assert "图片外观恢复失败" in bad_picture_note
    assert len(slide.shapes) == 0


def test_template_transform_inherits_source_table_styles(tmp_path: Path) -> None:
    src = _fidelity_source(tmp_path)
    template = Presentation()
    template_path = tmp_path / "template.pptx"
    template.save(str(template_path))
    template_styles = _zip_bytes(template_path, "ppt/tableStyles.xml") + b"\n"
    _replace_zip_member(template_path, "ppt/tableStyles.xml", template_styles)
    out = tmp_path / "out" / "templated.pptx"
    report = transform_deck(src, out, template=template_path)
    assert report.template_origin == "template"
    assert report.coverage["preserved"] == 3
    assert _zip_bytes(out, "ppt/tableStyles.xml") == _zip_bytes(
        src, "ppt/tableStyles.xml"
    )
    assert _zip_bytes(out, "ppt/tableStyles.xml") != template_styles
    assert validate_pptx_package(out).ok


def test_onoff_lexical_table_flags_and_missing_tablestyles_part(
    tmp_path: Path,
) -> None:
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    table = slide.shapes.add_table(
        2, 2, Inches(1), Inches(1), Inches(4), Inches(1.4)
    ).table
    table.cell(0, 0).text = "H"
    tbl_pr = table._tbl.tblPr
    assert tbl_pr is not None
    tbl_pr.set("firstRow", "on")
    tbl_pr.set("bandRow", "TRUE")
    tbl_pr.set("firstCol", "Off")
    src = tmp_path / "onoff.pptx"
    prs.save(str(src))
    ir = extract_deck(src)
    table_element = next(e for e in ir.all_elements() if e.kind == "table")
    assert table_element.table_style_flags["firstRow"] is True
    assert table_element.table_style_flags["bandRow"] is True
    assert table_element.table_style_flags["firstCol"] is False

    template = Presentation()
    template_path = tmp_path / "template_no_styles.pptx"
    template.save(str(template_path))
    with zipfile.ZipFile(template_path) as zf:
        template_infos = zf.infolist()
        template_payloads = {
            info.filename: zf.read(info.filename) for info in template_infos
        }
    del template_payloads["ppt/tableStyles.xml"]
    content_types = template_payloads["[Content_Types].xml"].decode("utf-8")
    content_types = content_types.replace(
        '<Override PartName="/ppt/tableStyles.xml" '
        'ContentType="application/vnd.openxmlformats-officedocument.'
        'presentationml.tableStyles+xml"/>',
        "",
    )
    template_payloads["[Content_Types].xml"] = content_types.encode("utf-8")
    rels_name = "ppt/_rels/presentation.xml.rels"
    rels = template_payloads[rels_name].decode("utf-8")
    rels = re.sub(
        r'<Relationship Id="[^"]+" '
        r'Type="http://schemas.openxmlformats.org/officeDocument/2006/'
        r'relationships/tableStyles" Target="tableStyles.xml"/>',
        "",
        rels,
    )
    template_payloads[rels_name] = rels.encode("utf-8")
    with zipfile.ZipFile(template_path, "w", zipfile.ZIP_DEFLATED) as out_zip:
        for info in template_infos:
            if info.filename == "ppt/tableStyles.xml":
                continue
            out_zip.writestr(info, template_payloads[info.filename])

    out = tmp_path / "out" / "injected.pptx"
    report = transform_deck(src, out, template=template_path)
    assert report.template_origin == "template"
    assert report.coverage["preserved"] == 1
    assert _zip_bytes(out, "ppt/tableStyles.xml") == _zip_bytes(
        src, "ppt/tableStyles.xml"
    )
    out_content_types = _zip_bytes(out, "[Content_Types].xml").decode("utf-8")
    assert "/ppt/tableStyles.xml" in out_content_types
    out_rels = _zip_bytes(out, rels_name).decode("utf-8")
    assert "relationships/tableStyles" in out_rels
    assert validate_pptx_package(out).ok
