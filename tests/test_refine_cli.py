"""RF-007 regression: `pptforge refine` CLI and delivery package."""

from __future__ import annotations

import hashlib
import json
import shutil
from pathlib import Path

from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE
from pptx.util import Inches, Pt

from pptforge import cli


def _sha(path: Path) -> str:
    return hashlib.sha256(path.read_bytes()).hexdigest()


def _source(tmp_path: Path) -> Path:
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    box = slide.shapes.add_textbox(Inches(1), Inches(1), Inches(6), Inches(1))
    run = box.text_frame.paragraphs[0].add_run()
    run.text = "季度复盘"
    run.font.name = "Microsoft YaHei"
    run.font.size = Pt(32)
    table = slide.shapes.add_table(2, 2, Inches(1), Inches(2.4), Inches(5), Inches(1.4)).table
    cells = {(0, 0): "指标", (0, 1): "值", (1, 0): "成功率", (1, 1): "68%"}
    for (row, col), value in cells.items():
        table.cell(row, col).text = value
    oval = slide.shapes.add_shape(
        MSO_SHAPE.OVAL, Inches(11), Inches(5.5), Inches(0.6), Inches(0.6)
    )
    oval.name = "装饰圆"
    slide.notes_slide.notes_text_frame.text = "备注"
    out = tmp_path / "source.pptx"
    prs.save(str(out))
    return out


def _template(tmp_path: Path) -> Path:
    path = tmp_path / "template.pptx"
    Presentation().save(str(path))
    return path


def test_refine_diagnose_writes_reports(tmp_path: Path, capsys) -> None:
    src = _source(tmp_path)
    before = _sha(src)
    json_path = tmp_path / "out" / "diagnose.json"
    md_path = tmp_path / "out" / "diagnose.md"
    rc = cli.main(
        [
            "refine",
            "diagnose",
            str(src),
            "--report",
            str(json_path),
            "--markdown",
            str(md_path),
        ]
    )
    captured = capsys.readouterr()
    assert rc == 0
    assert "refine diagnose 完成" in captured.out
    data = json.loads(json_path.read_text(encoding="utf-8"))
    assert data["source"]["sha256"] == before
    assert "RD002" in {finding["code"] for finding in data["findings"]}
    assert md_path.is_file()
    assert _sha(src) == before

    rc_stdout = cli.main(["refine", "diagnose", str(src)])
    out_json = capsys.readouterr().out
    assert rc_stdout == 0
    assert json.loads(out_json)["source"]["sha256"] == before


def test_refine_plan_and_error_paths(tmp_path: Path, capsys) -> None:
    src = _source(tmp_path)
    before = _sha(src)
    plan_out = tmp_path / "out" / "plan.json"
    rc = cli.main(["refine", "plan", str(src), "--out", str(plan_out)])
    captured = capsys.readouterr()
    assert rc == 0
    assert "refine plan 完成" in captured.out
    plan = json.loads(plan_out.read_text(encoding="utf-8"))
    assert plan["schema_version"] == 1
    assert len(plan["pages"]) == 1
    assert _sha(src) == before

    assert cli.main(["refine", "plan", str(tmp_path / "missing.pptx")]) == 2
    assert "错误" in capsys.readouterr().err
    assert (
        cli.main(
            [
                "refine",
                "plan",
                str(src),
                "--template",
                str(tmp_path / "missing-tpl.pptx"),
            ]
        )
        == 2
    )
    assert "错误" in capsys.readouterr().err
    assert cli.main(["refine", "plan", str(src), "--page-limit", "0"]) == 2
    assert "错误" in capsys.readouterr().err


def test_refine_transform_delivery_package(tmp_path: Path, capsys) -> None:
    src = _source(tmp_path)
    tpl = _template(tmp_path)
    before = _sha(src)
    out_dir = tmp_path / "deliver"
    rc = cli.main(
        [
            "refine",
            "transform",
            str(src),
            "--template",
            str(tpl),
            "--out-dir",
            str(out_dir),
        ]
    )
    captured = capsys.readouterr()
    assert rc == 0
    assert "refine transform 完成" in captured.out
    optimized = out_dir / "optimized.pptx"
    assert optimized.is_file()
    report = json.loads((out_dir / "report.json").read_text(encoding="utf-8"))
    content_map = json.loads((out_dir / "content-map.json").read_text(encoding="utf-8"))
    assert report["coverage"] == {"total": 3, "preserved": 2, "unsupported": 1, "needs_user": 0}
    assert content_map["source_sha256"] == before
    assert content_map["coverage"] == report["coverage"]
    assert len(content_map["mappings"]) == 3
    assert report["template_origin"] == "template"
    assert _sha(src) == before

    prs = Presentation(str(optimized))
    assert len(prs.slides) == 1
    titles = [
        shape.text_frame.text for shape in prs.slides[0].shapes if shape.has_text_frame
    ]
    assert "季度复盘" in titles
    assert any(getattr(shape, "has_table", False) for shape in prs.slides[0].shapes)
    # staging directory cleaned up
    assert not any(path.name.startswith(".refine-") for path in out_dir.iterdir())


def test_refine_transform_missing_inputs_do_not_overwrite_output(
    tmp_path: Path, capsys
) -> None:
    src = _source(tmp_path)
    out_dir = tmp_path / "deliver"
    out_dir.mkdir()
    existing = out_dir / "optimized.pptx"
    existing.write_text("OLD", encoding="utf-8")

    rc = cli.main(
        [
            "refine",
            "transform",
            str(src),
            "--out-dir",
            str(out_dir),
            "--template",
            str(tmp_path / "missing-tpl.pptx"),
        ]
    )
    assert rc == 2
    assert "错误" in capsys.readouterr().err
    assert existing.read_text(encoding="utf-8") == "OLD"
    assert not (out_dir / "report.json").exists()

    rc_missing = cli.main(
        [
            "refine",
            "transform",
            str(tmp_path / "missing.pptx"),
            "--out-dir",
            str(tmp_path / "deliver2"),
        ]
    )
    assert rc_missing == 2
    assert "错误" in capsys.readouterr().err
    assert not (tmp_path / "deliver2").exists()


def test_refine_transform_preview_requires_renderer(
    tmp_path: Path, capsys, monkeypatch
) -> None:
    src = _source(tmp_path)
    out_dir = tmp_path / "deliver"
    out_dir.mkdir()
    existing = out_dir / "optimized.pptx"
    existing.write_text("OLD", encoding="utf-8")
    monkeypatch.setattr(shutil, "which", lambda name: None)
    rc = cli.main(
        [
            "refine",
            "transform",
            str(src),
            "--out-dir",
            str(out_dir),
            "--preview",
        ]
    )
    assert rc == 2
    assert "错误" in capsys.readouterr().err
    assert existing.read_text(encoding="utf-8") == "OLD"
    assert not (out_dir / "report.json").exists()
    assert not (out_dir / "preview-after").exists()


def test_refine_transform_preview_renders_or_exits_cleanly(tmp_path: Path) -> None:
    src = _source(tmp_path)
    out_dir = tmp_path / "deliver"
    rc = cli.main(
        [
            "refine",
            "transform",
            str(src),
            "--out-dir",
            str(out_dir),
            "--preview",
        ]
    )
    renderer = (
        shutil.which("soffice") is not None
        and shutil.which("pdftoppm") is not None
    )
    if not renderer:
        assert rc == 2
        assert not (out_dir / "optimized.pptx").exists()
        assert not (out_dir / "report.json").exists()
        return
    assert rc == 0
    before_pngs = list((out_dir / "preview-before").glob("*.png"))
    after_pngs = list((out_dir / "preview-after").glob("*.png"))
    assert before_pngs and after_pngs
    assert (out_dir / "optimized.pptx").is_file()
    assert (out_dir / "report.json").is_file()
    assert (out_dir / "content-map.json").is_file()


def test_refine_transform_rejects_non_verbatim_upfront(tmp_path: Path, capsys) -> None:
    src = _source(tmp_path)
    out_dir = tmp_path / "deliver"
    rc = cli.main(
        [
            "refine",
            "transform",
            str(src),
            "--out-dir",
            str(out_dir),
            "--content-mode",
            "rewrite",
        ]
    )
    assert rc == 2
    assert "错误" in capsys.readouterr().err
    assert not out_dir.exists()


def test_refine_transform_staging_failure_returns_2(
    tmp_path: Path, capsys, monkeypatch
) -> None:
    def boom(*_args, **_kwargs):
        raise OSError("no space")

    src = _source(tmp_path)
    out_dir = tmp_path / "deliver"
    monkeypatch.setattr("tempfile.mkdtemp", boom)
    rc = cli.main(["refine", "transform", str(src), "--out-dir", str(out_dir)])
    assert rc == 2
    assert "错误" in capsys.readouterr().err


def test_refine_transform_delivery_rolls_back_on_commit_failure(
    tmp_path: Path, capsys, monkeypatch
) -> None:
    import os

    src = _source(tmp_path)
    out_dir = tmp_path / "deliver"
    out_dir.mkdir()
    existing = out_dir / "optimized.pptx"
    existing.write_text("OLD", encoding="utf-8")
    real_replace = os.replace

    def flaky(src_path, dst_path):
        if Path(dst_path).name == "report.json" and Path(dst_path).parent == out_dir:
            raise OSError("disk full")
        return real_replace(src_path, dst_path)

    monkeypatch.setattr("pptforge.cli.os.replace", flaky)
    rc = cli.main(["refine", "transform", str(src), "--out-dir", str(out_dir)])
    assert rc == 2
    assert "错误" in capsys.readouterr().err
    assert existing.read_text(encoding="utf-8") == "OLD"
    assert not (out_dir / "report.json").exists()


def test_refine_transform_preview_error_path_is_caught(
    tmp_path: Path, capsys, monkeypatch
) -> None:
    import pptforge.engine.preview as preview_module
    from pptforge.engine.preview import PreviewUnavailableError

    def raise_unavailable(*_args, **_kwargs):
        raise PreviewUnavailableError("无渲染")

    src = _source(tmp_path)
    out_dir = tmp_path / "deliver"
    monkeypatch.setattr(shutil, "which", lambda name: "/bin/true")
    monkeypatch.setattr(preview_module, "preview_pptx", raise_unavailable)
    rc = cli.main(
        ["refine", "transform", str(src), "--out-dir", str(out_dir), "--preview"]
    )
    assert rc == 2
    assert "错误" in capsys.readouterr().err
    assert not (out_dir / "optimized.pptx").exists()


def test_refine_diagnose_report_write_failure_rolls_back(
    tmp_path: Path, capsys, monkeypatch
) -> None:
    import os

    src = _source(tmp_path)
    out_dir = tmp_path / "out"
    out_dir.mkdir()
    report_path = out_dir / "d.json"
    markdown_path = out_dir / "d.md"
    report_path.write_text("OLD", encoding="utf-8")
    real_replace = os.replace

    def flaky(src_path, dst_path):
        if Path(dst_path) == markdown_path:
            raise OSError("disk full")
        return real_replace(src_path, dst_path)

    monkeypatch.setattr("pptforge.cli.os.replace", flaky)
    rc = cli.main(
        [
            "refine",
            "diagnose",
            str(src),
            "--report",
            str(report_path),
            "--markdown",
            str(markdown_path),
        ]
    )
    assert rc == 2
    assert "错误" in capsys.readouterr().err
    assert report_path.read_text(encoding="utf-8") == "OLD"
    assert not markdown_path.exists()


def test_refine_transform_prunes_stale_preview_when_not_requested(
    tmp_path: Path,
) -> None:
    src = _source(tmp_path)
    out_dir = tmp_path / "deliver"
    stale = out_dir / "preview-before"
    stale.mkdir(parents=True)
    (stale / "old.png").write_bytes(b"x")
    rc = cli.main(["refine", "transform", str(src), "--out-dir", str(out_dir)])
    assert rc == 0
    assert not (out_dir / "preview-before").exists()
    assert not (out_dir / "preview-after").exists()


def test_refine_transform_preview_runtime_error_returns_2(
    tmp_path: Path, capsys, monkeypatch
) -> None:
    import pptforge.engine.preview as preview_module

    def boom(*_args, **_kwargs):
        raise RuntimeError("render failed")

    src = _source(tmp_path)
    out_dir = tmp_path / "deliver"
    monkeypatch.setattr(shutil, "which", lambda name: "/bin/true")
    monkeypatch.setattr(preview_module, "preview_pptx", boom)
    rc = cli.main(
        ["refine", "transform", str(src), "--out-dir", str(out_dir), "--preview"]
    )
    assert rc == 2
    assert "错误" in capsys.readouterr().err
    assert not (out_dir / "optimized.pptx").exists()

