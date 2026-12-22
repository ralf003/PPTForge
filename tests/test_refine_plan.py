"""RF-005 regression: deterministic, reviewable Refine plans."""

from __future__ import annotations

import dataclasses
import hashlib
import json
from pathlib import Path

import pytest
from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.enum.chart import XL_CHART_TYPE
from pptx.enum.shapes import MSO_SHAPE
from pptx.util import Inches, Pt

from pptforge.refine import cli
from pptforge.refine.diagnose import DiagnoseReport, RefineFinding, diagnose_ir
from pptforge.refine.extract import extract_deck
from pptforge.refine.plan import (
    CONTENT_MODES,
    PLAN_SCHEMA_VERSION,
    RefinePlan,
    build_plan,
    plan_deck,
    write_plan_json,
)
from pptforge.refine.template import TemplateProfile, load_template_profile


def _sha(path: Path) -> str:
    return hashlib.sha256(path.read_bytes()).hexdigest()


def _add_text(slide, left, top, width, height, text, *, size=18):
    box = slide.shapes.add_textbox(Inches(left), Inches(top), Inches(width), Inches(height))
    run = box.text_frame.paragraphs[0].add_run()
    run.text = text
    run.font.name = "Microsoft YaHei"
    run.font.size = Pt(size)
    return box


def _source(tmp_path: Path) -> Path:
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    first = prs.slides.add_slide(prs.slide_layouts[6])
    _add_text(first, 1, 1, 8, 1.2, "季度复盘", size=32)
    second = prs.slides.add_slide(prs.slide_layouts[6])
    _add_text(second, 1, 1, 2.0, 0.4, "这是一段明显超出文本框容量的长文本内容" * 3, size=20)
    _add_text(second, 1, 2.0, 4, 0.8, "要点甲", size=18)
    oval = second.shapes.add_shape(
        MSO_SHAPE.OVAL, Inches(11), Inches(5.5), Inches(0.6), Inches(0.6)
    )
    oval.name = "装饰圆"
    third = prs.slides.add_slide(prs.slide_layouts[6])
    _add_text(third, 1, 1, 6, 0.8, "正常要点", size=18)
    out = tmp_path / "source.pptx"
    prs.save(str(out))
    return out


def _objects_source(tmp_path: Path) -> Path:
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    first = prs.slides.add_slide(prs.slide_layouts[6])
    table = first.shapes.add_table(2, 2, Inches(1), Inches(1), Inches(5), Inches(1.2)).table
    table.cell(0, 0).text = "指标"
    table.cell(0, 1).text = "值"
    table.cell(1, 0).text = "成功率"
    table.cell(1, 1).text = "68%"
    second = prs.slides.add_slide(prs.slide_layouts[6])
    data = CategoryChartData()
    data.categories = ["Q1", "Q2"]
    data.add_series("A", [1, 2])
    second.shapes.add_chart(
        XL_CHART_TYPE.COLUMN_CLUSTERED, Inches(1), Inches(1), Inches(6), Inches(4), data
    )
    out = tmp_path / "objects.pptx"
    prs.save(str(out))
    return out


def _single_overflow_source(tmp_path: Path) -> Path:
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    _add_text(slide, 1, 1, 2.0, 0.4, "这是一段明显超出文本框容量的长文本内容" * 3, size=20)
    out = tmp_path / "single.pptx"
    prs.save(str(out))
    return out


def test_plan_is_deterministic_and_read_only(tmp_path: Path) -> None:
    src = _source(tmp_path)
    before = _sha(src)
    plan = plan_deck(src)
    after = _sha(src)
    assert before == after
    assert isinstance(plan, RefinePlan)
    assert plan.schema_version == PLAN_SCHEMA_VERSION
    assert plan.content_mode == "verbatim"
    assert plan.template_origin == "source"
    assert plan.template_path is None
    assert plan.source_sha256 == before
    assert plan.page_limit is None
    assert len(plan.pages) == 3
    assert plan.to_json() == plan_deck(src).to_json()

    ir = extract_deck(src)
    source_ids = [element.id for element in ir.all_elements()]
    planned_ids = [item.source_id for page in plan.pages for item in page.elements]
    assert planned_ids == source_ids
    for page in plan.pages:
        for item in page.elements:
            assert item.action in ("preserve", "unsupported")
            assert item.action != "drop"


def test_plan_layout_split_and_unsupported(tmp_path: Path) -> None:
    plan = plan_deck(_source(tmp_path))
    first, second, third = plan.pages
    assert first.source_page == 1
    assert first.action == "layout"
    assert first.layout_name == "Blank"
    assert first.layout_matched_by == "name"
    assert first.skeleton is None
    assert first.target_pages == [1]
    assert first.elements[0].target_page == 1

    assert second.source_page == 2
    assert second.action == "split"
    assert second.layout_name == "Blank"
    assert second.target_pages == [2, 3]
    by_id = {item.source_id: item for item in second.elements}
    assert by_id["p2:s1"].action == "preserve"
    assert by_id["p2:s1"].target_page == 2
    assert by_id["p2:s2"].target_page == 3
    assert by_id["p2:s3"].action == "unsupported"
    assert by_id["p2:s3"].target_page is None
    assert plan.unsupported == ["p2:s3"]
    assert second.needs_user == []

    assert third.source_page == 3
    assert third.action == "layout"
    assert third.target_pages == [4]
    assert third.elements[0].target_page == 4


def test_plan_layout_fallback_to_skeleton(tmp_path: Path) -> None:
    src = _source(tmp_path)
    ir = extract_deck(src)
    report = diagnose_ir(ir)
    profile = dataclasses.replace(
        load_template_profile(src), origin="template", layouts=[]
    )
    assert isinstance(profile, TemplateProfile)
    plan = build_plan(ir, report, profile)
    assert all(page.layout_name is None for page in plan.pages)
    assert all(page.layout_matched_by == "fallback" for page in plan.pages)
    assert all(page.skeleton == "track" for page in plan.pages)
    assert plan.pages[0].action == "skeleton"
    assert plan.pages[1].action == "split"
    assert plan.pages[2].action == "skeleton"
    rd006 = [note for note in plan.fallbacks if note["code"] == "RD006"]
    assert len(rd006) == 3
    assert all("回退 PPTForge 骨架 track" in note["message"] for note in rd006)


def test_plan_skeleton_choice_for_table_and_chart(tmp_path: Path) -> None:
    src = _objects_source(tmp_path)
    ir = extract_deck(src)
    report = diagnose_ir(ir)
    profile = dataclasses.replace(
        load_template_profile(src), origin="template", layouts=[]
    )
    plan = build_plan(ir, report, profile)
    assert [page.skeleton for page in plan.pages] == ["table", "chart"]
    assert [page.action for page in plan.pages] == ["skeleton", "skeleton"]


def test_plan_single_element_overflow_needs_user(tmp_path: Path) -> None:
    plan = plan_deck(_single_overflow_source(tmp_path))
    assert len(plan.pages) == 1
    page = plan.pages[0]
    assert page.action == "layout"
    assert page.target_pages == [1]
    assert page.elements[0].action == "preserve"
    assert page.elements[0].target_page == 1
    assert any("仅单个内容元素超容量" in item for item in page.needs_user)
    assert any("仅单个内容元素超容量" in item for item in plan.needs_user)


def test_plan_overflow_without_placeable_elements_needs_user(tmp_path: Path) -> None:
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    slide.shapes.add_shape(MSO_SHAPE.OVAL, Inches(2), Inches(2), Inches(1), Inches(1))
    src = tmp_path / "oval_only.pptx"
    prs.save(str(src))
    ir = extract_deck(src)
    report = DiagnoseReport(
        source_path=ir.source_path,
        source_sha256=ir.source_sha256,
        slide_count=1,
        element_count=1,
        findings=[
            RefineFinding(
                code="RD003",
                severity="warning",
                message="overflow",
                fix="x",
                page=1,
            )
        ],
    )
    plan = build_plan(ir, report, load_template_profile(src))
    page = plan.pages[0]
    assert page.action == "layout"
    assert page.target_pages == [1]
    assert page.elements[0].action == "unsupported"
    assert any("无可放置元素" in item for item in page.needs_user)


def test_plan_page_limit_needs_user(tmp_path: Path) -> None:
    src = _source(tmp_path)
    over = plan_deck(src, page_limit=2)
    assert over.page_limit == 2
    assert any("超过目标上限 2" in item for item in over.needs_user)
    under = plan_deck(src, page_limit=5)
    assert under.page_limit == 5
    assert not any("超过目标上限" in item for item in under.needs_user)

    split_over = plan_deck(src, page_limit=3)
    assert split_over.page_limit == 3
    assert any("计划目标页数 4 超过目标上限 3" in item for item in split_over.needs_user)


def test_plan_content_modes(tmp_path: Path) -> None:
    src = _source(tmp_path)
    assert CONTENT_MODES == ("verbatim", "normalize", "rewrite")
    for mode, expected in (("normalize", "normalize"), ("rewrite", "rewrite")):
        plan = plan_deck(src, content_mode=mode)
        assert plan.content_mode == mode
        actions = {
            item.action
            for page in plan.pages
            for item in page.elements
            if item.action != "unsupported"
        }
        assert actions == {expected}
    with pytest.raises(ValueError, match="不支持的内容模式"):
        plan_deck(src, content_mode="bogus")


def test_plan_template_priority(tmp_path: Path) -> None:
    src = _source(tmp_path)
    tpl = Presentation()
    tpl.slide_width = Inches(10)
    tpl.slide_height = Inches(7.5)
    tpl_slide = tpl.slides.add_slide(tpl.slide_layouts[6])
    _add_text(tpl_slide, 1, 1, 5, 1, "模板页", size=24)
    tpl_path = tmp_path / "template.pptx"
    tpl.save(str(tpl_path))
    src_sha = _sha(src)
    plan = plan_deck(src, template=tpl_path)
    assert plan.template_origin == "template"
    assert plan.template_path == str(tpl_path.resolve())
    assert plan.source_sha256 == src_sha
    assert _sha(src) == src_sha
    assert len(plan.pages) == 3


def test_plan_json_serializable_and_write(tmp_path: Path) -> None:
    plan = plan_deck(_source(tmp_path))
    payload = json.loads(plan.to_json())
    assert payload["schema_version"] == PLAN_SCHEMA_VERSION
    assert set(payload) >= {
        "source_path",
        "source_sha256",
        "template_origin",
        "template_path",
        "content_mode",
        "page_limit",
        "findings",
        "fallbacks",
        "unsupported",
        "needs_user",
        "pages",
    }
    page = payload["pages"][1]
    assert page["action"] == "split"
    assert page["target_pages"] == [2, 3]
    assert any(item["action"] == "unsupported" for item in page["elements"])
    target = write_plan_json(plan, tmp_path / "out" / "plan.json")
    assert json.loads(target.read_text(encoding="utf-8")) == payload


def test_cli_plan_writes_out_and_stdout(tmp_path: Path, capsys) -> None:
    src = _source(tmp_path)
    before = _sha(src)
    out = tmp_path / "out" / "plan.json"
    rc = cli.main(["plan", str(src), "--out", str(out), "--page-limit", "2"])
    captured = capsys.readouterr()
    assert rc == 0
    assert "plan 完成" in captured.out
    data = json.loads(out.read_text(encoding="utf-8"))
    assert data["page_limit"] == 2
    assert data["source_sha256"] == before
    assert data == plan_deck(src, page_limit=2).to_dict()
    assert _sha(src) == before

    rc_stdout = cli.main(["plan", str(src)])
    out_json = capsys.readouterr().out
    assert rc_stdout == 0
    assert json.loads(out_json)["pages"][0]["action"] == "layout"


def test_cli_plan_error_paths(tmp_path: Path, capsys) -> None:
    missing = tmp_path / "missing.pptx"
    assert cli.main(["plan", str(missing)]) == 2
    assert "错误" in capsys.readouterr().err

    src = _source(tmp_path)
    bad_tpl = tmp_path / "missing-tpl.pptx"
    assert cli.main(["plan", str(src), "--template", str(bad_tpl)]) == 2
    assert "错误" in capsys.readouterr().err

    assert cli.main(["plan", str(src), "--page-limit", "0"]) == 2
    assert "错误" in capsys.readouterr().err

    assert cli.main(["plan", str(src), "--content-mode", "bogus"]) == 2
    assert capsys.readouterr().err
