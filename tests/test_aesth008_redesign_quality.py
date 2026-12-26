"""AESTH-008：redesign 分页/视觉门阻断/稀疏页布局/亮暗阈值回归（合成输入，无 skip）。"""

from __future__ import annotations

import json
from pathlib import Path
from typing import Any

import pytest
from PIL import Image, ImageDraw
from pptx import Presentation

from pptforge import cli
from pptforge.design import redesign as redesign_module
from pptforge.design.html_native import convert_html_to_native
from pptforge.design.html_template import (
    DeckOutline,
    SlideElement,
    SlideSpec,
    _wrapped_line_count,
    outline_to_snapshot,
    render_html_deck,
)
from pptforge.design.redesign import FIXED_PACKAGE_FILES, RedesignError, redesign_source
from pptforge.gates.visual import (
    MAX_EMPTY_BLOCK,
    MIN_INK_RATIO,
    ROLE_LIMITS,
    analyze,
    limits_for,
    run_visual_gates,
)


def _run_cli(capsys: Any, argv: list[str]) -> tuple[int, str, str]:
    rc = cli.main(argv)
    captured = capsys.readouterr()
    return rc, captured.out, captured.err


def _write_markdown(path: Path) -> Path:
    path.write_text(
        "# 城市韧性平台复盘\n\n"
        "## 一、核心发现\n\n"
        "- 故障响应时间下降 35%\n"
        "- 覆盖 12 个业务域\n"
        "- API 可用性达到 99.95%\n\n"
        "## 二、下一步行动\n\n"
        "- 扩展至 20 个业务域\n"
        "- 引用来源：[1] 年度审计报告\n",
        encoding="utf-8",
    )
    return path


def _write_statement_markdown(path: Path) -> Path:
    path.write_text(
        "# 洞察简报\n\n"
        "## 一、核心摘要\n\n"
        "2026 年国内企业级市场规模预计达到 128 亿元，同比增长 32.5%。\n"
        "头部客户的年度预算集中在 300 万至 1,200 万元区间，采购决策周期平均 4.5 个月。\n\n"
        "## 二、附录\n\n"
        "参考来源：内部研究口径，仅供评审使用。\n",
        encoding="utf-8",
    )
    return path


def _parse_json(path: Path) -> dict[str, Any]:
    payload = json.loads(path.read_text(encoding="utf-8"))
    assert isinstance(payload, dict)
    return payload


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
        notes.append(
            slide.notes_slide.notes_text_frame.text if slide.has_notes_slide else ""
        )
    return "\n".join(chunks), notes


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


def _blank_png(path: Path) -> Path:
    Image.new("RGB", (640, 360), (255, 255, 255)).save(path)
    return path


def _sparse_png(path: Path) -> Path:
    image = Image.new("RGB", (640, 360), (255, 255, 255))
    draw = ImageDraw.Draw(image)
    draw.rectangle([0, 160, 639, 196], fill=(20, 20, 30))
    image.save(path)
    return path


def _install_fake_preview(
    monkeypatch: pytest.MonkeyPatch, png_factory: Any
) -> None:
    import pptforge.design.render as render_module

    def fake_preview(
        pptx: Path, out_dir: Path | None = None, *, dpi: int = 110
    ) -> list[Path]:
        assert out_dir is not None
        out = Path(out_dir)
        out.mkdir(parents=True, exist_ok=True)
        count = len(Presentation(str(pptx)).slides)
        paths: list[Path] = []
        for index in range(1, count + 1):
            paths.append(png_factory(out / f"slide-{index}.png"))
        return paths

    monkeypatch.setattr(redesign_module, "_preview_tools_available", lambda: True)
    monkeypatch.setattr(render_module, "preview_pptx", fake_preview)


def test_aesth008_paginate_dense_bullets_balanced_and_lossless() -> None:
    items = tuple(f"要点 {index}" for index in range(1, 35))
    outline = DeckOutline(
        title="分页测试",
        slides=(
            SlideSpec(
                role="key-points",
                title="超密页面",
                subtitle="页副标题",
                action_title="行动标题",
                kicker="KICKER",
                notes="原始备注：必须保留",
                elements=(
                    SlideElement(kind="bullets", title="元素标题", text="导语", items=items),
                ),
            ),
        ),
    )
    adapted, changes = redesign_module._paginate_dense_bullets(outline, 24)
    assert changes == [{"page": 1, "items": 34, "pages": 2}]
    assert len(adapted.slides) == 2
    sizes = [len(slide.elements[0].items) for slide in adapted.slides]
    assert sizes == [17, 17]
    collected: list[str] = []
    for idx, slide in enumerate(adapted.slides, start=1):
        assert slide.role == "key-points"
        assert slide.notes == "原始备注：必须保留"
        assert slide.subtitle == "页副标题"
        assert slide.action_title == "行动标题"
        assert slide.kicker == "KICKER"
        assert slide.title == ("超密页面" if idx == 1 else "超密页面（续2）")
        collected.extend(slide.elements[0].items)
    assert tuple(collected) == items
    assert redesign_module._OVERLAP_RETRY_LIMITS[0] >= 24
    thirty = DeckOutline(
        title="平衡分页",
        slides=(
            SlideSpec(
                role="content",
                title="三十条",
                notes="备注",
                elements=(
                    SlideElement(kind="bullets", items=tuple(f"条目 {i}" for i in range(30))),
                ),
            ),
        ),
    )
    adapted30, changes30 = redesign_module._paginate_dense_bullets(thirty, 12)
    assert changes30 == [{"page": 1, "items": 30, "pages": 3}]
    assert [len(s.elements[0].items) for s in adapted30.slides] == [10, 10, 10]


def test_aesth008_synthetic_dense_swiss_no_pagination_no_loss(tmp_path: Path) -> None:
    items = tuple(
        f"要点 {index:02d}：响应时间下降 {20 + index % 15}% 并覆盖业务域 {index}。"
        for index in range(1, 35)
    )
    items31 = tuple(
        f"补充 {index:02d}：覆盖业务域 {index} 并保持零丢字。" for index in range(1, 32)
    )
    outline = DeckOutline(
        title="密集要点压测",
        slides=(
            SlideSpec(role="cover", title="密集要点压测"),
            SlideSpec(
                role="key-points",
                title="三十四条密集要点",
                notes="关键口径备注：34 条全部保留",
                elements=(SlideElement(kind="bullets", items=items),),
            ),
            SlideSpec(
                role="key-points",
                title="三十一条密集要点",
                notes="第二条备注",
                elements=(SlideElement(kind="bullets", items=items31),),
            ),
        ),
    )
    snapshot = outline_to_snapshot(outline, "swiss")
    assert len(snapshot["pages"]) == 3
    page_texts = [
        block["text"]
        for page in snapshot["pages"]
        for block in page["text_blocks"]
    ]
    for item in (*items, *items31):
        assert item in page_texts
    out_dir = tmp_path / "dense-out"
    result = convert_html_to_native(snapshot, out_dir, canvas="wide")
    report = result.report
    gates = report["gates"]
    assert gates["static_ok"] is True
    assert gates["ooxml_ok"] is True
    assert gates["semantic_ok"] is True
    assert gates["adapter_policy_ok"] is True
    assert gates["editability_ok"] is True
    assert report["native_ratio"] == 1.0
    assert report["text_editable"] is True
    assert report["totals"]["pages"] == 3
    texts, notes = _extract_pptx_text(result.pptx_path)
    flat = "".join(texts.split())
    for item in (*items, *items31):
        assert "".join(item.split()) in flat
    assert notes[1] == "关键口径备注：34 条全部保留"
    assert notes[2] == "第二条备注"


def test_aesth008_visual_gate_section_role_thresholds_and_blank_failure(
    tmp_path: Path,
) -> None:
    sparse = _sparse_png(tmp_path / "sparse.png")
    blank = _blank_png(tmp_path / "blank.png")
    assert ROLE_LIMITS["content"] == (MIN_INK_RATIO, MAX_EMPTY_BLOCK)
    assert ROLE_LIMITS["content"] == (0.15, 0.28)
    assert ROLE_LIMITS["section"] == (0.02, 0.70)
    assert ROLE_LIMITS["cover"] == (0.02, 0.72)
    assert ROLE_LIMITS["summary"] == (0.02, 0.60)
    assert limits_for("section") == (0.02, 0.70)
    assert limits_for(None) == (0.15, 0.28)
    section = analyze(sparse, page=1, role="section")
    content = analyze(sparse, page=1, role="content")
    assert section.ink_ratio < MIN_INK_RATIO
    assert section.issues == []
    assert any("空页" in issue for issue in content.issues)
    assert any("留白" in issue for issue in content.issues)
    blank_report = run_visual_gates(
        [blank, blank, blank], roles=["content", "section", "cover"]
    )
    assert blank_report.ok is False
    assert len(blank_report.issues) >= 3


def test_aesth008_preview_visual_failure_blocks_rc2_no_artifacts(
    tmp_path: Path,
    capsys: pytest.CaptureFixture[str],
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    source = _write_markdown(tmp_path / "brief.md")
    _install_fake_preview(monkeypatch, _blank_png)
    out_dir = tmp_path / "blocked-out"
    rc, out, err = _run_cli(
        capsys,
        [
            "redesign",
            str(source),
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
    assert "视觉" in err
    assert not out_dir.exists()
    existing = tmp_path / "existing-out"
    existing.mkdir()
    (existing / "keep.txt").write_text("keep", encoding="utf-8")
    (existing / "deck.pptx").write_bytes(b"old")
    rc2, out2, err2 = _run_cli(
        capsys,
        [
            "redesign",
            str(source),
            "--out",
            str(existing),
            "--style",
            "swiss",
            "--preview",
        ],
    )
    assert rc2 == 2
    assert out2 == ""
    assert err2.startswith("错误：")
    assert (existing / "keep.txt").read_text(encoding="utf-8") == "keep"
    assert (existing / "deck.pptx").read_bytes() == b"old"
    assert not (existing / "preview").exists()
    with pytest.raises(RedesignError) as excinfo:
        redesign_source(source, tmp_path / "lib-blocked", style_id="swiss", preview=True)
    assert excinfo.value.code == "quality_gate_failed"
    assert "视觉" in excinfo.value.message
    assert excinfo.value.issues
    assert any("空页" in issue or "留白" in issue for issue in excinfo.value.issues)
    assert not (tmp_path / "lib-blocked").exists()


def test_aesth008_preview_visual_pass_is_blocking_in_report(
    tmp_path: Path,
    capsys: pytest.CaptureFixture[str],
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    source = _write_markdown(tmp_path / "brief.md")
    _install_fake_preview(monkeypatch, _good_png)
    out_dir = tmp_path / "pass-out"
    rc, out, err = _run_cli(
        capsys,
        [
            "redesign",
            str(source),
            "--out",
            str(out_dir),
            "--style",
            "swiss",
            "--canvas",
            "wide",
            "--preview",
        ],
    )
    assert rc == 0, err
    assert err == ""
    assert "质量门通过：静态门/OOXML/语义/策略/可编辑语义门/渲染视觉门" in out
    assert "渲染视觉门通过" in out
    report = _parse_json(out_dir / "report.json")
    assert report["status"] == "passed"
    assert report["quality"]["ok"] is True
    visual = report["quality"]["visual"]
    assert visual["ok"] is True
    assert visual["blocking"] is True
    assert "visual" in report["quality"]["blocking_gates"]
    assert report["quality"]["blocking_gates"] == [
        "adapter.static",
        "adapter.ooxml",
        "adapter.semantic",
        "adapter.policy",
        "editability",
        "visual",
    ]
    assert report["warnings_summary"]["visual_issue_count"] == 0


def test_aesth008_statement_and_section_layouts_fill_sparse_pages() -> None:
    outline = DeckOutline(
        title="布局校验",
        slides=(
            SlideSpec(role="cover", title="布局校验"),
            SlideSpec(
                role="section",
                title="第二章",
                elements=(),
            ),
            SlideSpec(
                role="content",
                title="核心摘要",
                elements=(
                    SlideElement(
                        kind="text",
                        text=(
                            "2026 年国内企业级市场规模预计达到 128 亿元，同比增长 32.5%。\n"
                            "头部客户的年度预算集中在 300 万至 1,200 万元区间，"
                            "采购决策周期平均 4.5 个月。"
                        ),
                    ),
                ),
            ),
            SlideSpec(
                role="key-points",
                title="稀疏要点",
                elements=(
                    SlideElement(
                        kind="bullets",
                        items=("故障响应时间下降 35%", "覆盖 12 个业务域"),
                    ),
                ),
            ),
        ),
    )
    html = render_html_deck(outline, "swiss").html
    assert 'data-pptf-role="section-panel"' in html
    assert 'data-pptf-role="statement-panel"' in html
    assert 'data-pptf-role="point-number-block"' in html
    snapshot = outline_to_snapshot(outline, "swiss")
    page2 = snapshot["pages"][1]
    assert any(shape.get("fill") for shape in page2["shapes"])
    page3 = snapshot["pages"][2]
    assert any(shape.get("fill") for shape in page3["shapes"])
    assert page3["text_blocks"]
    body = max(page3["text_blocks"], key=lambda block: len(block["text"]))
    assert body["font_size_px"] >= 30
    rect = body["rect"]
    assert rect["x"] + rect["w"] <= 1920
    assert rect["y"] + rect["h"] <= 1080
    page4 = snapshot["pages"][3]
    assert len(page4["shapes"]) == 2
    assert all(shape.get("fill") for shape in page4["shapes"])
    sparse_texts = [block["text"] for block in page4["text_blocks"]]
    assert "故障响应时间下降 35%" in sparse_texts
    assert "覆盖 12 个业务域" in sparse_texts


def test_aesth008_three_styles_statement_gate_warnings_determinism_redaction(
    tmp_path: Path,
) -> None:
    source = _write_statement_markdown(tmp_path / "brief.md")
    before = source.read_bytes()
    outputs: dict[str, Path] = {}
    for style in ("editorial", "swiss", "technical"):
        out_dir = tmp_path / f"out-{style}"
        redesign_source(source, out_dir, style_id=style, canvas="wide")
        report = _parse_json(out_dir / "report.json")
        assert report["status"] == "passed"
        assert report["quality"]["ok"] is True
        assert report["quality"]["editability"]["native_object_ratio"] == 1.0
        assert report["conversion"]["text_editable"] is True
        assert report["quality"]["editability"]["editable_text_ratio"] == 1.0
        assert report["quality"]["editability"]["notes_page_count"] == report["outline"]["slides"]
        assert report["conversion"]["gates"]["static_ok"] is True
        assert report["conversion"]["gates"]["ooxml_ok"] is True
        assert report["conversion"]["gates"]["semantic_ok"] is True
        assert report["conversion"]["gates"]["adapter_policy_ok"] is True
        assert report["conversion"]["gates"]["editability_ok"] is True
        assert report["quality"]["visual"]["status"] == "not_run"
        assert report["quality"]["visual"]["blocking"] is False
        html_text = (out_dir / "deck.html").read_text(encoding="utf-8")
        summary = report["warnings_summary"]
        assert summary["total"] == len(report["warnings"])
        assert summary["unsupported"]["total"] == len(report["content"]["unsupported"])
        assert "by_reason" in summary["unsupported"]
        assert "design_notice_count" in summary
        assert f'data-pptf-style="{style}"' in html_text
        texts, notes = _extract_pptx_text(out_dir / "deck.pptx")
        assert "128 亿元" in texts
        assert len(notes) == report["outline"]["slides"]
        assert all(notes)
        if style == "swiss":
            assert 'data-pptf-role="statement-panel"' in html_text
        report_text = (out_dir / "report.json").read_text(encoding="utf-8")
        assert "128 亿元" not in report_text
        assert str(tmp_path) not in report_text
        assert "/home/" not in report_text
        outputs[style] = out_dir
    assert source.read_bytes() == before
    for style in ("editorial", "swiss", "technical"):
        out_dir = outputs[style]
        assert (out_dir / "design-review.json").is_file()
        review = _parse_json(out_dir / "design-review.json")
        assert "removed" not in review
    first = tmp_path / "det-a"
    second = tmp_path / "det-b"
    redesign_source(source, first, style_id="swiss", canvas="wide")
    redesign_source(source, second, style_id="swiss", canvas="wide")
    for name in FIXED_PACKAGE_FILES:
        assert (first / name).read_bytes() == (second / name).read_bytes(), name


def test_aesth008_sparse_long_bullet_wraps_without_overflow(tmp_path: Path) -> None:
    long_item = (
        "数据采集接口标准不统一，部分老旧设备需要增加网关，一线班组培训需要覆盖六个车间约二百四十人，"
        "项目进度依赖信息技术与生产部门联合排期，并需避免与年度检修窗口冲突，同时保留充分的回滚与验收缓冲。"
    )
    outline = DeckOutline(
        title="长条目换行测试",
        slides=(
            SlideSpec(role="cover", title="长条目换行测试"),
            SlideSpec(
                role="key-points",
                title="稀疏要点长条目",
                elements=(
                    SlideElement(
                        kind="bullets",
                        items=(long_item, "覆盖 12 个业务域"),
                    ),
                ),
            ),
        ),
    )
    snapshot = outline_to_snapshot(outline, "swiss")
    page = snapshot["pages"][1]
    blocks = [block for block in page["text_blocks"] if block["text"] == long_item]
    assert len(blocks) == 1
    block = blocks[0]
    rect = block["rect"]
    size = int(block["font_size_px"])
    lines = _wrapped_line_count(long_item, rect["w"], size)
    assert lines >= 2
    assert rect["h"] >= lines * size * 1.3 - 0.5
    assert rect["y"] + rect["h"] <= 964.0 + 0.5
    assert rect["y"] >= 0.0
    out_dir = tmp_path / "long-bullet-native"
    result = convert_html_to_native(snapshot, out_dir, canvas="wide")
    report = result.report
    assert report["gates"]["static_ok"] is True
    assert report["gates"]["editability_ok"] is True
    texts, _ = _extract_pptx_text(result.pptx_path)
    assert "".join(long_item.split()) in "".join(texts.split())


def test_aesth008_section_long_title_wraps_within_max_height(tmp_path: Path) -> None:
    title = (
        "三、竞争格局与关键数据以及未来三年产品演进路线图与重点投入方向"
        "和跨团队协同治理机制建设说明"
    )
    outline = DeckOutline(
        title="长章节标题测试",
        slides=(
            SlideSpec(role="cover", title="长章节标题测试"),
            SlideSpec(role="section", title=title, elements=()),
        ),
    )
    snapshot = outline_to_snapshot(outline, "swiss")
    page = snapshot["pages"][1]
    blocks = [block for block in page["text_blocks"] if block["text"] == title]
    assert len(blocks) == 1
    block = blocks[0]
    rect = block["rect"]
    size = int(block["font_size_px"])
    lines = _wrapped_line_count(title, rect["w"], size)
    assert lines >= 2
    assert rect["h"] >= lines * size * 1.05 - 0.5
    assert rect["h"] <= 260.0 + 0.5
    assert rect["x"] >= 0.0
    assert rect["x"] + rect["w"] <= 1920.0 + 0.5
    shapes = page["shapes"]
    assert shapes
    panel = shapes[0]["rect"]
    assert rect["y"] + rect["h"] <= panel["y"] + panel["h"] + 0.5
    out_dir = tmp_path / "long-title-native"
    result = convert_html_to_native(snapshot, out_dir, canvas="wide")
    report = result.report
    assert report["gates"]["static_ok"] is True
    assert report["gates"]["editability_ok"] is True
    texts, _ = _extract_pptx_text(result.pptx_path)
    assert "".join(title.split()) in "".join(texts.split())


def test_aesth008_error_unknown_style_and_canvas_no_artifacts(tmp_path: Path) -> None:
    source = _write_markdown(tmp_path / "brief.md")
    out_style = tmp_path / "bad-style"
    with pytest.raises(Exception) as style_exc:
        redesign_source(source, out_style, style_id="no-such-style")
    assert "no-such-style" not in str(style_exc.value) or "未知" in str(style_exc.value)
    assert not out_style.exists()
    out_canvas = tmp_path / "bad-canvas"
    with pytest.raises(RedesignError) as canvas_exc:
        redesign_source(source, out_canvas, style_id="swiss", canvas="square")
    assert "canvas" in str(canvas_exc.value).lower() or "画布" in str(canvas_exc.value)
    assert not out_canvas.exists()
    missing = tmp_path / "missing.md"
    out_missing = tmp_path / "missing-out"
    with pytest.raises(RedesignError):
        redesign_source(missing, out_missing, style_id="swiss")
    assert not out_missing.exists()
