"""RF-026 regression: opt-in sparse cover/summary semantic optimize."""

from __future__ import annotations

import hashlib
import json
import shutil
from copy import deepcopy
from pathlib import Path

import pytest
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.util import Inches, Pt

from pptforge.engine.preview import preview_pptx
from pptforge.gates.checks import run_gates
from pptforge.gates.ooxml import validate_pptx_package
from pptforge.gates.visual import run_visual_gates
from pptforge.refine.extract import extract_deck
from pptforge.refine.optimize import (
    COVER_OPTIMIZE_SKELETON,
    LAYOUT_OPTIMIZE_SKELETON,
    SPARSE_OPTIMIZE_MODE,
    SUMMARY_OPTIMIZE_SKELETON,
    build_optimized_page,
    optimized_page_model,
)
from pptforge.refine.plan import plan_deck
from pptforge.refine.transform import transform_deck

HAS_RENDER_TOOLS = (
    shutil.which("soffice") is not None and shutil.which("pdftoppm") is not None
)


def _sha(path: Path) -> str:
    return hashlib.sha256(path.read_bytes()).hexdigest()


def _text(
    slide,
    left: float,
    top: float,
    width: float,
    height: float,
    text: str,
    *,
    font: str = "Arial",
    size: float = 10,
    color: str = "1F2937",
    bold: bool = False,
) -> None:
    box = slide.shapes.add_textbox(
        Inches(left), Inches(top), Inches(width), Inches(height)
    )
    run = box.text_frame.paragraphs[0].add_run()
    run.text = text
    run.font.name = font
    run.font.size = Pt(size)
    run.font.bold = bold
    run.font.color.rgb = RGBColor.from_string(color)


def _blank_deck() -> Presentation:
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    return prs


def _sparse_source(tmp_path: Path, name: str = "sparse.pptx") -> Path:
    prs = _blank_deck()
    cover = prs.slides.add_slide(prs.slide_layouts[6])
    _text(
        cover,
        0.8,
        0.9,
        8.0,
        0.7,
        "2026 Q3 经营复盘（草稿版）",
        font="Calibri",
        size=15,
        color="7C3AED",
        bold=True,
    )
    _text(
        cover,
        0.8,
        1.6,
        8.0,
        0.4,
        "汇报人：运营部 · 内部临时稿 · 目标 12.5%",
        font="Arial",
        size=10,
        color="6B7280",
    )
    _text(
        cover,
        0.8,
        6.9,
        6.0,
        0.35,
        "2026-10-08 · 内部评审用",
        font="Arial",
        size=8,
        color="9CA3AF",
    )
    cover.notes_slide.notes_text_frame.text = "封面备注：保留元信息与数字 12.5%。"
    summary = prs.slides.add_slide(prs.slide_layouts[6])
    _text(
        summary,
        0.8,
        0.6,
        7.5,
        0.5,
        "结论（待补充）",
        font="Calibri",
        size=11,
        color="0F766E",
    )
    _text(
        summary,
        0.9,
        6.4,
        7.0,
        0.6,
        "整体达成收入目标 104.8%，但交付与门店体验仍需专项改进。",
        font="Arial",
        size=10,
        color="1F2937",
    )
    summary.notes_slide.notes_text_frame.text = "结论备注：数字 104.8% 与术语门店体验保留。"
    path = tmp_path / name
    prs.save(str(path))
    return path


def _cover_with_meta_lines(tmp_path: Path, count: int) -> Path:
    prs = _blank_deck()
    cover = prs.slides.add_slide(prs.slide_layouts[6])
    _text(cover, 0.8, 0.8, 8.0, 0.8, "封面标题", size=28, bold=True)
    for idx in range(count):
        _text(
            cover,
            0.8,
            5.6 + idx * 0.35,
            6.0,
            0.3,
            f"元信息 {idx + 1}",
            size=8,
        )
    path = tmp_path / f"cover_meta_{count}.pptx"
    prs.save(str(path))
    return path


def _summary_with_long_claim(tmp_path: Path, count: int) -> Path:
    prs = _blank_deck()
    cover = prs.slides.add_slide(prs.slide_layouts[6])
    _text(cover, 0.8, 0.8, 8.0, 0.8, "封面标题", size=28, bold=True)
    summary = prs.slides.add_slide(prs.slide_layouts[6])
    _text(summary, 0.8, 0.2, 6.0, 0.6, "结论", size=24, bold=True)
    _text(
        summary,
        0.8,
        6.0,
        8.0,
        0.5,
        "结论要点" * (count * 100),
        size=14,
    )
    path = tmp_path / f"summary_long_{count}.pptx"
    prs.save(str(path))
    return path


def _texts_by_slide(path: Path) -> list[list[str]]:
    prs = Presentation(str(path))
    result: list[list[str]] = []
    for slide in prs.slides:
        paragraphs: list[str] = []
        for shape in slide.shapes:
            if not shape.has_text_frame:
                continue
            for paragraph in shape.text_frame.paragraphs:
                text = paragraph.text
                if text.strip():
                    paragraphs.append(text)
        result.append(paragraphs)
    return result


def test_sparse_plan_is_opt_in_deterministic_and_preserves_defaults(
    tmp_path: Path,
) -> None:
    src = _sparse_source(tmp_path)
    before = _sha(src)

    default_plan = plan_deck(src)
    default_payload = json.loads(default_plan.to_json())
    assert all(page.optimized_page is None for page in default_plan.pages)
    assert all(page.action != "redesign" for page in default_plan.pages)
    assert "strategy" not in default_payload
    assert all("optimized_page" not in page for page in default_payload["pages"])

    preserve_opt_in = plan_deck(src, preserve_theme_shapes=True)
    assert preserve_opt_in.pages[0].action != "redesign"
    assert preserve_opt_in.pages[1].action != "redesign"
    assert preserve_opt_in.pages[0].optimized_page is None
    assert preserve_opt_in.pages[1].optimized_page is None

    legacy_optimize = plan_deck(src, strategy="optimize")
    assert legacy_optimize.pages[0].optimized_page is None
    assert legacy_optimize.pages[1].optimized_page is None
    assert legacy_optimize.pages[0].action != "redesign"
    assert legacy_optimize.pages[1].action != "redesign"

    plan = plan_deck(src, strategy="optimize", preserve_theme_shapes=True)
    repeat = plan_deck(src, strategy="optimize", preserve_theme_shapes=True)
    assert plan.pages[0].action == "redesign"
    assert plan.pages[0].skeleton == COVER_OPTIMIZE_SKELETON
    assert plan.pages[1].action == "redesign"
    assert plan.pages[1].skeleton == SUMMARY_OPTIMIZE_SKELETON
    cover_spec = plan.pages[0].optimized_page
    summary_spec = plan.pages[1].optimized_page
    assert cover_spec is not None and summary_spec is not None
    assert cover_spec["mode"] == SPARSE_OPTIMIZE_MODE
    assert cover_spec["title"] == "2026 Q3 经营复盘（草稿版）"
    assert cover_spec["subtitle"] == "汇报人：运营部 · 内部临时稿 · 目标 12.5%"
    assert cover_spec["items"] == [{"name": "2026-10-08 · 内部评审用", "desc": None}]
    assert cover_spec["claim"] is None
    assert summary_spec["mode"] == SPARSE_OPTIMIZE_MODE
    assert summary_spec["title"] == "结论（待补充）"
    assert summary_spec["subtitle"] is None
    assert summary_spec["items"] == [
        {
            "name": "整体达成收入目标 104.8%，但交付与门店体验仍需专项改进。",
            "desc": None,
        }
    ]
    assert cover_spec["stats"]["contrast_fixed"] == 0
    assert summary_spec["stats"]["contrast_fixed"] == 0
    assert plan.pages[0].optimized_page == repeat.pages[0].optimized_page
    assert plan.pages[1].optimized_page == repeat.pages[1].optimized_page
    assert plan.to_json() == repeat.to_json()
    assert plan.fallbacks == []
    assert plan.needs_user == []
    assert _sha(src) == before


def test_sparse_transform_preserves_all_text_numbers_notes_and_gates(
    tmp_path: Path,
) -> None:
    src = _sparse_source(tmp_path)
    before = _sha(src)
    plan = plan_deck(src, strategy="optimize", preserve_theme_shapes=True)
    out = tmp_path / "out" / "sparse_optimized.pptx"
    report = transform_deck(
        src,
        out,
        plan=plan,
        strategy="optimize",
        preserve_theme_shapes=True,
    )

    assert _sha(src) == before
    assert validate_pptx_package(out).ok
    assert report.slides_written == 2
    assert report.coverage == {
        "total": 5,
        "preserved": 5,
        "unsupported": 0,
        "needs_user": 0,
    }
    assert report.notes_migrated == 2
    assert report.fallbacks == []
    assert all(mapping.status == "preserved" for mapping in report.mappings)
    assert all("骨架重排" in mapping.note for mapping in report.mappings)
    assert any("副标题/元信息→副标题区" in m.note for m in report.mappings)
    assert any("元信息/日期→页脚元信息区" in m.note for m in report.mappings)
    assert any("结论要点→结论行" in m.note for m in report.mappings)

    rebuilt = Presentation(str(out))
    assert run_gates(rebuilt).ok, run_gates(rebuilt).issues
    assert len(rebuilt.slides) == 2

    paragraphs = _texts_by_slide(out)
    expected = [
        [
            "2026 Q3 经营复盘（草稿版）",
            "汇报人：运营部 · 内部临时稿 · 目标 12.5%",
            "2026-10-08 · 内部评审用",
        ],
        [
            "结论（待补充）",
            "整体达成收入目标 104.8%，但交付与门店体验仍需专项改进。",
        ],
    ]
    for actual, wanted in zip(paragraphs, expected, strict=True):
        assert actual == wanted
    all_text = "\n".join(text for page in paragraphs for text in page)
    for token in ("2026 Q3", "12.5%", "2026-10-08", "104.8%", "门店体验"):
        assert token in all_text

    for slide, note in zip(
        rebuilt.slides,
        [
            "封面备注：保留元信息与数字 12.5%。",
            "结论备注：数字 104.8% 与术语门店体验保留。",
        ],
        strict=True,
    ):
        assert slide.notes_slide.notes_text_frame.text == note
        for shape in slide.shapes:
            if shape.has_text_frame and shape.text_frame.text.strip():
                assert shape.text_frame.text.strip()

    rebuilt_ir = extract_deck(out, preserve_theme_shapes=True)
    for slide in rebuilt_ir.slides:
        for element in slide.elements:
            if element.kind != "text":
                continue
            for paragraph in element.paragraphs:
                for run in paragraph.runs:
                    assert run.font_name == "Microsoft YaHei"
                    if run.size_pt is not None:
                        assert run.size_pt >= 13

    quality_plan = plan_deck(
        src, strategy="optimize", preserve_theme_shapes=True
    )
    quality_out = tmp_path / "out" / "sparse_quality.pptx"
    transform_deck(
        src,
        quality_out,
        plan=quality_plan,
        strategy="optimize",
        preserve_theme_shapes=True,
    )
    assert run_gates(Presentation(str(quality_out))).ok


def test_sparse_optimize_uses_template_canvas_and_keeps_layout_inheritance(
    tmp_path: Path,
) -> None:
    src = _sparse_source(tmp_path)
    template = _blank_deck()
    template.slide_width = Inches(10)
    template_path = tmp_path / "template_43.pptx"
    template.save(str(template_path))

    plan = plan_deck(
        src,
        template=template_path,
        strategy="optimize",
        preserve_theme_shapes=True,
    )
    assert plan.pages[0].skeleton == COVER_OPTIMIZE_SKELETON
    assert plan.pages[1].skeleton == SUMMARY_OPTIMIZE_SKELETON
    out = tmp_path / "out" / "sparse_template.pptx"
    report = transform_deck(
        src,
        out,
        template=template_path,
        plan=plan,
        strategy="optimize",
        preserve_theme_shapes=True,
    )
    assert report.coverage["preserved"] == 5
    assert report.notes_migrated == 2
    assert report.fallbacks == []
    rebuilt = Presentation(str(out))
    assert rebuilt.slide_width == Inches(10)
    assert rebuilt.slide_height == Inches(7.5)
    assert run_gates(rebuilt).ok, run_gates(rebuilt).issues
    for slide in rebuilt.slides:
        assert slide.slide_layout.name == "Blank"
        for shape in slide.shapes:
            assert shape.left >= 0
            assert shape.top >= 0
            assert shape.left + shape.width <= rebuilt.slide_width + 1000
            assert shape.top + shape.height <= rebuilt.slide_height + 1000
    assert _texts_by_slide(out) == [
        [
            "2026 Q3 经营复盘（草稿版）",
            "汇报人：运营部 · 内部临时稿 · 目标 12.5%",
            "2026-10-08 · 内部评审用",
        ],
        [
            "结论（待补充）",
            "整体达成收入目标 104.8%，但交付与门店体验仍需专项改进。",
        ],
    ]


def test_sparse_multiparagraph_text_is_preserved_verbatim(tmp_path: Path) -> None:
    prs = _blank_deck()
    cover = prs.slides.add_slide(prs.slide_layouts[6])
    title_box = cover.shapes.add_textbox(
        Inches(0.8), Inches(1.0), Inches(8.0), Inches(1.2)
    )
    first = title_box.text_frame.paragraphs[0]
    run = first.add_run()
    run.text = "第一行标题"
    run.font.name = "Arial"
    run.font.size = Pt(16)
    second = title_box.text_frame.add_paragraph()
    run2 = second.add_run()
    run2.text = "第二行标题 12.5%"
    run2.font.name = "Arial"
    run2.font.size = Pt(16)
    _text(cover, 0.8, 6.8, 6.0, 0.4, "2026-10-08", size=9)
    _text(cover, 0.8, 2.8, 6.0, 0.4, "副标题", size=10)
    summary = prs.slides.add_slide(prs.slide_layouts[6])
    _text(summary, 0.8, 0.5, 6.0, 0.5, "结论", size=14)
    claim_box = summary.shapes.add_textbox(
        Inches(0.8), Inches(6.0), Inches(8.0), Inches(0.8)
    )
    claim_first = claim_box.text_frame.paragraphs[0]
    claim_run = claim_first.add_run()
    claim_run.text = "第一条结论 104.8%"
    claim_run.font.name = "Arial"
    claim_run.font.size = Pt(10)
    claim_second = claim_box.text_frame.add_paragraph()
    claim_run2 = claim_second.add_run()
    claim_run2.text = "补充说明保持原样。"
    claim_run2.font.name = "Arial"
    claim_run2.font.size = Pt(10)
    src = tmp_path / "multiparagraph.pptx"
    prs.save(str(src))

    plan = plan_deck(src, strategy="optimize", preserve_theme_shapes=True)
    assert plan.pages[0].optimized_page is not None
    assert plan.pages[0].optimized_page["title"] == "第一行标题\n第二行标题 12.5%"
    assert plan.pages[1].optimized_page is not None
    assert plan.pages[1].optimized_page["items"] == [
        {"name": "第一条结论 104.8%", "desc": "补充说明保持原样。"}
    ]
    out = tmp_path / "out" / "multiparagraph.pptx"
    report = transform_deck(
        src, out, plan=plan, strategy="optimize", preserve_theme_shapes=True
    )
    assert report.coverage["preserved"] == 5
    assert run_gates(Presentation(str(out))).ok
    paragraphs = _texts_by_slide(out)
    assert paragraphs[0] == [
        "第一行标题",
        "第二行标题 12.5%",
        "副标题",
        "2026-10-08",
    ]
    assert paragraphs[1] == [
        "结论",
        "第一条结论 104.8%",
        "补充说明保持原样。",
    ]


def test_sparse_transform_rejects_tampered_spec_without_artifact(
    tmp_path: Path,
) -> None:
    src = _sparse_source(tmp_path)
    plan = plan_deck(src, strategy="optimize", preserve_theme_shapes=True)
    tampered = deepcopy(plan)
    assert tampered.pages[0].optimized_page is not None
    tampered.pages[0].optimized_page["title"] = "篡改标题"
    out = tmp_path / "out" / "tampered.pptx"
    with pytest.raises(ValueError, match="优化规格与源内容不一致"):
        transform_deck(
            src,
            out,
            plan=tampered,
            strategy="optimize",
            preserve_theme_shapes=True,
        )
    assert not out.exists()

    summary_tampered = deepcopy(plan)
    assert summary_tampered.pages[1].optimized_page is not None
    summary_tampered.pages[1].optimized_page["items"][0]["name"] = "篡改结论"
    with pytest.raises(ValueError, match="优化规格与源内容不一致"):
        transform_deck(
            src,
            out,
            plan=summary_tampered,
            strategy="optimize",
            preserve_theme_shapes=True,
        )
    assert not out.exists()


@pytest.mark.parametrize(
    "builder,count,expected_reason",
    [
        (_cover_with_meta_lines, 4, "cover 元信息超过骨架容量"),
        (_summary_with_long_claim, 4, "summary 要点文本超出骨架容量"),
    ],
)
def test_sparse_capacity_overflow_explicitly_falls_back(
    tmp_path: Path, builder, count: int, expected_reason: str
) -> None:
    src = builder(tmp_path, count)
    plan = plan_deck(src, strategy="optimize", preserve_theme_shapes=True)
    page = plan.pages[-1]
    assert page.action != "redesign"
    assert page.optimized_page is None
    assert plan.needs_user == []
    assert any(
        item.get("code") == "OPT-001"
        and "未应用 optimize 重排" in str(item.get("message"))
        and expected_reason in str(item.get("message"))
        for item in plan.fallbacks
    ), plan.fallbacks


def test_sparse_unfittable_text_explicitly_falls_back(tmp_path: Path) -> None:
    prs = _blank_deck()
    cover = prs.slides.add_slide(prs.slide_layouts[6])
    _text(cover, 1.0, 2.0, 8.0, 1.0, "超长标题" * 400, size=14)
    path = tmp_path / "too_long_cover.pptx"
    prs.save(str(path))
    ir = extract_deck(path, preserve_theme_shapes=True)
    spec, reason = build_optimized_page(
        ir.slides[0],
        ir.slide_width_in,
        ir.slide_height_in,
        preserve_theme_shapes=True,
    )
    assert spec is None
    assert "cover 标题超出骨架容量" in reason
    plan = plan_deck(path, strategy="optimize", preserve_theme_shapes=True)
    assert plan.pages[0].action != "redesign"
    assert any(item.get("code") == "OPT-001" for item in plan.fallbacks)


def test_sparse_cover_with_shapes_keeps_preserve_layout_contract(
    tmp_path: Path,
) -> None:
    prs = _blank_deck()
    cover = prs.slides.add_slide(prs.slide_layouts[6])
    bg = cover.shapes.add_shape(
        MSO_SHAPE.RECTANGLE, Inches(0), Inches(0), Inches(13.333), Inches(7.5)
    )
    bg.fill.solid()
    bg.fill.fore_color.rgb = RGBColor.from_string("0B1F3A")
    _text(
        cover,
        1.0,
        2.0,
        8.0,
        1.0,
        "深底封面",
        font="Microsoft YaHei",
        size=24,
        color="FFFFFF",
    )
    path = tmp_path / "shaped_cover.pptx"
    prs.save(str(path))
    plan = plan_deck(path, strategy="optimize", preserve_theme_shapes=True)
    assert plan.pages[0].action == "redesign"
    spec = plan.pages[0].optimized_page
    assert spec is not None
    assert spec["skeleton"] == LAYOUT_OPTIMIZE_SKELETON


def test_summary_title_only_sparse_is_supported_and_gates_pass(
    tmp_path: Path,
) -> None:
    prs = _blank_deck()
    cover = prs.slides.add_slide(prs.slide_layouts[6])
    _text(cover, 1.0, 2.0, 8.0, 1.0, "封面", font="Microsoft YaHei", size=24)
    summary = prs.slides.add_slide(prs.slide_layouts[6])
    _text(summary, 1.0, 2.0, 8.0, 1.0, "总结论", font="Microsoft YaHei", size=22)
    src = tmp_path / "title_only_summary.pptx"
    prs.save(str(src))
    plan = plan_deck(src, strategy="optimize", preserve_theme_shapes=True)
    assert plan.pages[1].action == "redesign"
    assert plan.pages[1].skeleton == SUMMARY_OPTIMIZE_SKELETON
    assert plan.pages[1].optimized_page is not None
    assert plan.pages[1].optimized_page["items"] == []
    out = tmp_path / "out" / "title_only.pptx"
    report = transform_deck(
        src, out, plan=plan, strategy="optimize", preserve_theme_shapes=True
    )
    assert report.coverage["preserved"] == 2
    assert run_gates(Presentation(str(out))).ok


def test_optimized_page_model_validates_sparse_specs() -> None:
    cover = optimized_page_model(
        {
            "skeleton": "cover",
            "title": "封面标题",
            "subtitle": "副标题",
            "items": [{"name": "2026-10-08", "desc": None}],
            "claim": None,
        }
    )
    assert cover.role == "cover"
    assert cover.skeleton == "cover"
    assert cover.items[0].name == "2026-10-08"

    summary = optimized_page_model(
        {
            "skeleton": "summary",
            "title": "结论",
            "items": [{"name": "唯一结论文本", "desc": None}],
            "claim": None,
        }
    )
    assert summary.role == "summary"
    assert summary.skeleton == "summary"

    with pytest.raises(ValueError, match="未知优化骨架"):
        optimized_page_model({"skeleton": "grid", "title": "x", "items": []})
    with pytest.raises(ValueError, match="副标题"):
        optimized_page_model(
            {"skeleton": "cover", "title": "标题", "subtitle": " ", "items": []}
        )
    with pytest.raises(ValueError, match="条目"):
        optimized_page_model(
            {"skeleton": "summary", "title": "标题", "items": [{"name": " "}]}
        )
    with pytest.raises(ValueError, match="结论句"):
        optimized_page_model(
            {"skeleton": "summary", "title": "标题", "items": [], "claim": " "}
        )


def test_sparse_notes_use_theme_skeleton_and_static_gate_zero_issues(
    tmp_path: Path,
) -> None:
    src = _sparse_source(tmp_path)
    plan = plan_deck(src, strategy="optimize", preserve_theme_shapes=True)
    out = tmp_path / "out" / "sparse_static.pptx"
    transform_deck(
        src, out, plan=plan, strategy="optimize", preserve_theme_shapes=True
    )
    prs = Presentation(str(out))
    report = run_gates(prs)
    assert report.issues == []
    assert all(slide.has_notes_slide for slide in prs.slides)


@pytest.mark.skipif(
    not HAS_RENDER_TOOLS,
    reason="需要 soffice 与 pdftoppm 才能执行真实渲染视觉门",
)
def test_sparse_cover_summary_real_render_passes_visual_gates(
    tmp_path: Path,
) -> None:
    src = _sparse_source(tmp_path)
    plan = plan_deck(src, strategy="optimize", preserve_theme_shapes=True)
    out = tmp_path / "out" / "sparse_render.pptx"
    transform_deck(
        src, out, plan=plan, strategy="optimize", preserve_theme_shapes=True
    )
    pngs = preview_pptx(out, tmp_path / "png", dpi=110)
    visual = run_visual_gates(pngs, roles=["cover", "summary"])
    assert visual.ok, visual.issues
    assert len(visual.pages) == 2
    cover, summary = visual.pages
    assert cover.ink_ratio >= 0.02
    assert cover.max_empty_ratio <= 0.72
    assert summary.ink_ratio >= 0.02
    assert summary.max_empty_ratio <= 0.60
    assert not cover.issues
    assert not summary.issues
