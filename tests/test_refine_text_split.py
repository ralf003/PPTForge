"""RF-013 regression: opt-in paragraph/sentence text split across pages (ST005)."""

from __future__ import annotations

import hashlib
import json
from copy import deepcopy
from pathlib import Path

import pytest
from pptx import Presentation
from pptx.util import Inches, Pt

from pptforge.gates.ooxml import validate_pptx_package
from pptforge.refine import cli as refine_cli
from pptforge.refine.extract import extract_deck
from pptforge.refine.ir import SourceElement, TextParagraph, TextRun
from pptforge.refine.plan import plan_deck
from pptforge.refine.text_split import split_text_element
from pptforge.refine.transform import transform_deck

SPLIT_TEXT = "".join(f"第{i}句内容。" for i in range(1, 13))
NO_PUNCT_TEXT = "这是一段明显超出文本框容量的长文本内容" * 3


def _sha(path: Path) -> str:
    return hashlib.sha256(path.read_bytes()).hexdigest()


def _single_text_source(
    tmp_path: Path,
    *,
    text: str = SPLIT_TEXT,
    name: str = "split.pptx",
    width: float = 4.0,
    height: float = 0.8,
    size: float = 20,
    with_notes: bool = False,
) -> Path:
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    box = slide.shapes.add_textbox(Inches(1), Inches(1), Inches(width), Inches(height))
    run = box.text_frame.paragraphs[0].add_run()
    run.text = text
    run.font.name = "Microsoft YaHei"
    run.font.size = Pt(size)
    if with_notes:
        slide.notes_slide.notes_text_frame.text = "拆页备注"
    path = tmp_path / name
    prs.save(str(path))
    return path


def _multi_para_source(tmp_path: Path) -> Path:
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    box = slide.shapes.add_textbox(Inches(1), Inches(1), Inches(4.0), Inches(0.8))
    frame = box.text_frame
    for idx, text in enumerate(("第一段内容。", "第二段内容。", "第三段内容。")):
        para = frame.paragraphs[0] if idx == 0 else frame.add_paragraph()
        if idx == 1:
            para.level = 1
        run = para.add_run()
        run.text = text
        run.font.name = "Microsoft YaHei"
        run.font.size = Pt(20)
    path = tmp_path / "multi.pptx"
    prs.save(str(path))
    return path


def _heterogeneous_source(tmp_path: Path) -> Path:
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    box = slide.shapes.add_textbox(Inches(1), Inches(1), Inches(2.0), Inches(0.4))
    para = box.text_frame.paragraphs[0]
    first = para.add_run()
    first.text = "这是一段明显超出文本框容量的"
    first.font.name = "Microsoft YaHei"
    first.font.size = Pt(20)
    first.font.bold = True
    second = para.add_run()
    second.text = "长文本内容内容内容。"
    second.font.name = "Microsoft YaHei"
    second.font.size = Pt(20)
    path = tmp_path / "hetero.pptx"
    prs.save(str(path))
    return path


def test_split_text_element_sentence_fragments(tmp_path: Path) -> None:
    element = extract_deck(_single_text_source(tmp_path)).slides[0].flat_elements()[0]
    result = split_text_element(element)
    assert result.ok
    assert len(result.fragments) >= 2
    assert "".join(
        part.text for fragment in result.fragments for part in fragment
    ) == SPLIT_TEXT
    assert all(
        part.paragraph == 0 for fragment in result.fragments for part in fragment
    )
    assert split_text_element(element).fragments == result.fragments


def test_split_text_element_paragraph_boundaries(tmp_path: Path) -> None:
    element = extract_deck(_multi_para_source(tmp_path)).slides[0].flat_elements()[0]
    result = split_text_element(element)
    assert result.ok
    assert [
        [part.text for part in fragment] for fragment in result.fragments
    ] == [["第一段内容。", "第二段内容。"], ["第三段内容。"]]
    assert [[part.paragraph for part in fragment] for fragment in result.fragments] == [
        [0, 1],
        [2],
    ]


def test_split_text_element_rejects_unsafe_cases(tmp_path: Path) -> None:
    no_punct = _single_text_source(
        tmp_path,
        text=NO_PUNCT_TEXT,
        name="nopunct.pptx",
        width=2.0,
        height=0.4,
    )
    element = extract_deck(no_punct).slides[0].flat_elements()[0]
    assert "无句级边界" in split_text_element(element).reason

    hetero = extract_deck(_heterogeneous_source(tmp_path)).slides[0].flat_elements()[0]
    assert "run 格式" in split_text_element(hetero).reason

    huge_sentence = _single_text_source(
        tmp_path,
        text="这是一句明显超出单行容量的超长句子内容需要更多空间。" + "短句。",
        name="huge.pptx",
        width=2.0,
        height=0.4,
    )
    element = extract_deck(huge_sentence).slides[0].flat_elements()[0]
    assert "单句超出文本框容量" in split_text_element(element).reason

    no_geometry = SourceElement(
        id="p1:s1",
        kind="text",
        name="textbox",
        paragraphs=[TextParagraph(text="有内容。")],
    )
    assert "缺少文本框几何信息" in split_text_element(no_geometry).reason

    unmeasured = SourceElement(
        id="p1:s1",
        kind="text",
        name="textbox",
        left_in=1.0,
        top_in=1.0,
        width_in=2.0,
        height_in=0.4,
        paragraphs=[TextParagraph(text="有内容。", runs=[TextRun(text="有内容。")])],
    )
    assert "缺少字号信息" in split_text_element(unmeasured).reason


def test_plan_split_text_opt_in_and_default_compat(tmp_path: Path) -> None:
    src = _single_text_source(tmp_path)
    default_plan = plan_deck(src)
    default_page = default_plan.pages[0]
    assert default_page.action == "layout"
    assert default_page.target_pages == [1]
    assert any("仅单个内容元素超容量" in item for item in default_plan.needs_user)
    default_payload = json.loads(default_plan.to_json())
    assert "fragment_index" not in default_payload["pages"][0]["elements"][0]

    split_plan = plan_deck(src, split_text=True)
    page = split_plan.pages[0]
    assert page.action == "split"
    assert len(page.target_pages) == len(page.elements) >= 2
    assert page.target_pages == list(range(1, len(page.elements) + 1))
    assert {item.source_id for item in page.elements} == {"p1:s1"}
    assert [item.fragment_index for item in page.elements] == list(
        range(len(page.elements))
    )
    assert all(item.fragment_count == len(page.elements) for item in page.elements)
    assert all(
        item.target_page == page.target_pages[idx]
        for idx, item in enumerate(page.elements)
    )
    assert not any("仅单个内容元素超容量" in item for item in split_plan.needs_user)
    payload = json.loads(split_plan.to_json())
    first = payload["pages"][0]["elements"][0]
    assert first["fragment_index"] == 0
    assert first["fragment_count"] == len(page.elements)
    assert len(first["fragment_parts"]) >= 1
    assert split_plan.to_json() == plan_deck(src, split_text=True).to_json()


def test_plan_split_text_rejection_keeps_needs_user(tmp_path: Path) -> None:
    src = _single_text_source(
        tmp_path,
        text=NO_PUNCT_TEXT,
        name="nopunct.pptx",
        width=2.0,
        height=0.4,
    )
    plan = plan_deck(src, split_text=True)
    page = plan.pages[0]
    assert page.action == "layout"
    assert page.target_pages == [1]
    assert any(
        "仅单个内容元素超容量" in item and "无句级边界" in item
        for item in page.needs_user
    )


def test_transform_splits_single_overflow_text(tmp_path: Path) -> None:
    src = _single_text_source(tmp_path, with_notes=True)
    before = _sha(src)
    plan = plan_deck(src, split_text=True)
    expected_pages = len(plan.pages[0].target_pages)
    out = tmp_path / "out" / "split.pptx"
    report = transform_deck(src, out, plan=plan)

    assert report.slides_written == expected_pages
    assert report.coverage == {
        "total": expected_pages,
        "preserved": expected_pages,
        "unsupported": 0,
        "needs_user": 0,
    }
    assert [mapping.fragment_index for mapping in report.mappings] == list(
        range(expected_pages)
    )
    assert all(mapping.source_id == "p1:s1" for mapping in report.mappings)
    assert all(mapping.status == "preserved" for mapping in report.mappings)
    assert all("文本拆页片段" in mapping.note for mapping in report.mappings)
    assert report.notes_migrated == 1
    assert _sha(src) == before

    prs = Presentation(str(out))
    assert len(prs.slides) == expected_pages
    for slide in prs.slides:
        frames = [shape.text_frame for shape in slide.shapes if shape.has_text_frame]
        assert len(frames) == 1
        assert len(frames[0].paragraphs) == 1
    rendered = "".join(
        shape.text_frame.text.replace("\n", "")
        for slide in prs.slides
        for shape in slide.shapes
        if shape.has_text_frame
    )
    assert rendered == SPLIT_TEXT
    assert prs.slides[0].notes_slide.notes_text_frame.text == "拆页备注"
    assert not prs.slides[1].has_notes_slide
    assert validate_pptx_package(out).ok
    mapping_dict = report.to_dict()["mappings"][0]
    assert mapping_dict["fragment_index"] == 0


def test_transform_fragments_preserve_paragraph_styles(tmp_path: Path) -> None:
    src = _multi_para_source(tmp_path)
    out = tmp_path / "out" / "multi.pptx"
    report = transform_deck(src, out, split_text=True)
    assert report.slides_written == 2
    assert [m.fragment_index for m in report.mappings] == [0, 1]

    prs = Presentation(str(out))
    first_frames = [
        shape.text_frame for shape in prs.slides[0].shapes if shape.has_text_frame
    ]
    second_frames = [
        shape.text_frame for shape in prs.slides[1].shapes if shape.has_text_frame
    ]
    assert len(first_frames) == 1
    assert len(second_frames) == 1
    assert first_frames[0].text == "第一段内容。\n第二段内容。"
    assert first_frames[0].paragraphs[1].level == 1
    assert second_frames[0].text == "第三段内容。"


def test_transform_rejects_tampered_fragment_plan(tmp_path: Path) -> None:
    src = _single_text_source(tmp_path)
    plan = plan_deck(src, split_text=True)
    tampered = deepcopy(plan)
    tampered.pages[0].elements[0].fragment_parts[0]["text"] = "被篡改"
    out = tmp_path / "out" / "tampered.pptx"
    with pytest.raises(ValueError, match="文本片段与源文本不一致"):
        transform_deck(src, out, plan=tampered)
    assert not out.exists()


def test_refine_cli_split_overflow_text_flag(tmp_path: Path, capsys) -> None:
    src = _single_text_source(tmp_path)
    out_default = tmp_path / "out" / "default.pptx"
    rc = refine_cli.main(["transform", str(src), "--out", str(out_default)])
    err = capsys.readouterr().err
    assert rc == 2
    assert "仅单个内容元素超容量" in err
    assert not out_default.exists()

    plan_path = tmp_path / "out" / "plan.json"
    rc = refine_cli.main(
        ["plan", str(src), "--split-overflow-text", "--out", str(plan_path)]
    )
    assert rc == 0
    capsys.readouterr()
    data = json.loads(plan_path.read_text(encoding="utf-8"))
    assert data["pages"][0]["action"] == "split"
    assert data["pages"][0]["elements"][0]["fragment_index"] == 0

    out = tmp_path / "out" / "split.pptx"
    report_path = tmp_path / "out" / "report.json"
    rc = refine_cli.main(
        [
            "transform",
            str(src),
            "--split-overflow-text",
            "--out",
            str(out),
            "--report",
            str(report_path),
        ]
    )
    captured = capsys.readouterr()
    assert rc == 0
    assert "transform 完成" in captured.out
    assert out.is_file()
    report = json.loads(report_path.read_text(encoding="utf-8"))
    assert report["mappings"][0]["fragment_index"] == 0
    assert report["mappings"][0]["status"] == "preserved"


def test_transform_rejects_conflicting_fragment_plans(tmp_path: Path) -> None:
    from pptforge.refine.plan import PlanElement

    src = _single_text_source(tmp_path)
    plan = plan_deck(src, split_text=True)
    out = tmp_path / "out" / "conflict.pptx"

    conflict = deepcopy(plan)
    conflict.pages[0].elements.append(
        PlanElement(
            source_id="p1:s1",
            kind="text",
            action="preserve",
            target_page=1,
        )
    )
    with pytest.raises(ValueError, match="同时包含完整元素与文本片段"):
        transform_deck(src, out, plan=conflict)
    assert not out.exists()

    duplicate_pages = deepcopy(plan)
    duplicate_pages.pages[0].elements[1].target_page = (
        duplicate_pages.pages[0].elements[0].target_page
    )
    with pytest.raises(ValueError, match="目标页不连续或重复"):
        transform_deck(src, out, plan=duplicate_pages)
    assert not out.exists()


def test_transform_rejects_partial_fragment_on_heterogeneous_runs(
    tmp_path: Path,
) -> None:
    uniform_src = _single_text_source(tmp_path)
    hetero_src = _heterogeneous_source(tmp_path)
    plan = plan_deck(uniform_src, split_text=True)
    plan.source_path = str(hetero_src.resolve())
    plan.source_sha256 = _sha(hetero_src)
    hetero_text = "这是一段明显超出文本框容量的长文本内容内容内容。"
    first = plan.pages[0].elements[0]
    second = plan.pages[0].elements[1]
    first.fragment_parts = [{"paragraph": 0, "text": hetero_text[:10]}]
    second.fragment_parts = [{"paragraph": 0, "text": hetero_text[10:]}]
    plan.pages[0].elements = [first, second]
    first.fragment_count = second.fragment_count = 2
    first.fragment_index, second.fragment_index = 0, 1
    first.target_page, second.target_page = 1, 2
    plan.pages[0].target_pages = [1, 2]
    out = tmp_path / "out" / "hetero.pptx"
    with pytest.raises(ValueError, match="run 格式"):
        transform_deck(hetero_src, out, plan=plan)
    assert not out.exists()
