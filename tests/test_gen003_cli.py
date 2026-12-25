"""GEN-003 CLI/交付回归：plan、generate、交付包、门禁、原子写与 Replay 离线路径。"""

from __future__ import annotations

import hashlib
import json
import os
import shutil
import zipfile
from pathlib import Path

import pytest
from PIL import Image, ImageDraw
from pptx import Presentation

from pptforge import cli
from pptforge.engine.preview import PreviewUnavailableError
from pptforge.gates.checks import GateReport
from pptforge.generate import delivery as delivery_module
from pptforge.generate.delivery import (
    DELIVERY_FILES,
    DeliveryError,
    build_deck_from_report,
    generate_delivery,
    ingest_and_plan,
)
from pptforge.io.ingest import ingest_document
from pptforge.models import Deck, Page

ROOT = Path(__file__).resolve().parents[1]
SOURCE_DIR = ROOT / "examples" / "product" / "source_docs"
MD_FIXTURE = SOURCE_DIR / "ai_ops_market_report.md"
DOCX_FIXTURE = SOURCE_DIR / "quarterly_review_2026Q3.docx"
TXT_FIXTURE = SOURCE_DIR / "manufacturing_upgrade_brief.txt"
HAS_RENDER_TOOLS = (
    shutil.which("soffice") is not None and shutil.which("pdftoppm") is not None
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


def _blank_png(path: Path) -> Path:
    Image.new("RGB", (640, 360), (255, 255, 255)).save(path)
    return path


def _install_fake_preview(
    monkeypatch,
    *,
    blank: bool = False,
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
            path = out / f"slide-{index}.png"
            if blank:
                _blank_png(path)
            else:
                _good_png(path)
            paths.append(path)
        return paths

    monkeypatch.setattr(delivery_module, "preview_pptx", fake_preview)


def _write_replay(path: Path, *, tamper: bool = False) -> Path:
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
                "claim": (
                    "告警噪音高：平均每个值班人员每天处理 180 条告警，"
                    "其中 62% 为重复或低价值告警。"
                ),
                "page_role": "content",
                "skeleton": "stat",
                "principles": ["痛点优先"],
                "source_refs": [
                    "paragraph#3.1@line:14",
                    "paragraph#3.2@line:15",
                ],
                "note": "来源 paragraph#3.1@line:14 等",
            },
            {
                "topic": "总结",
                "claim": "要点回顾：市场概况、客户痛点",
                "page_role": "summary",
                "skeleton": None,
                "principles": [],
                "source_refs": ["paragraph#2.1@line:8"],
                "note": "结论汇总",
            },
        ],
    }
    if tamper:
        director["thesis"] = "企业级 AIOps 市场保持 9999% 增长"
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
                "page": 3,
                "claim": "客户痛点集中在告警噪音、定位慢与知识沉淀难",
                "support": "每个值班人员每天处理 180 条告警，62% 为重复或低价值",
                "source_refs": [
                    "paragraph#3.1@line:14",
                    "paragraph#3.2@line:15",
                ],
                "gap": None,
            },
        ]
    }
    payload = {
        "responses": {
            "Director（导演）": json.dumps(director, ensure_ascii=False),
            "Researcher（研究专家）": json.dumps(researcher, ensure_ascii=False),
        },
        "default": "",
    }
    path.write_text(json.dumps(payload, ensure_ascii=False, indent=2), encoding="utf-8")
    return path


# ---- help 与参数错误 ----


def test_help_lists_plan_and_generate_options(capsys) -> None:
    rc, out, err = _run_cli(capsys, ["--help"])
    assert rc == 0 and err == ""
    assert "plan" in out and "generate" in out

    rc, out, err = _run_cli(capsys, ["plan", "--help"])
    assert rc == 0 and err == ""
    for flag in (
        "--from",
        "--out",
        "--report",
        "--topic",
        "--audience",
        "--max-pages",
        "--protected-term",
        "--replay",
    ):
        assert flag in out

    rc, out, err = _run_cli(capsys, ["generate", "--help"])
    assert rc == 0 and err == ""
    for flag in (
        "--from",
        "--out",
        "--report",
        "--preview",
        "--preview-dir",
        "--replay",
        "--dpi",
        "--topic",
        "--audience",
        "--max-pages",
        "--protected-term",
    ):
        assert flag in out


@pytest.mark.parametrize(
    "argv",
    [
        ["plan"],
        ["plan", "--from", "x", "--max-pages", "abc"],
        ["plan", "--from", "x", "--bogus"],
        ["generate", "--from", "x"],
        ["generate", "--from", "x", "--out", "o", "--dpi", "0"],
    ],
)
def test_invalid_args_return_2_with_chinese_stderr(
    argv, tmp_path, capsys, monkeypatch
) -> None:
    if "--dpi" in argv:
        _install_fake_preview(monkeypatch)
    rc, out, err = _run_cli(capsys, argv)
    assert rc == 2
    assert err.startswith("错误：")
    assert out == ""
    assert not (tmp_path / "o").exists()


# ---- plan CLI ----


def test_plan_stdout_contains_brief_evidence_and_provenance(capsys) -> None:
    before = _sha(MD_FIXTURE)
    rc, out, err = _run_cli(capsys, ["plan", "--from", str(MD_FIXTURE)])
    assert rc == 0, err
    assert err == ""
    payload = json.loads(out)
    assert payload["mode"] == "rules"
    assert payload["brief"]["title"] == "企业级 AIOps 市场洞察报告"
    roles = [page["page_role"] for page in payload["brief"]["pages"]]
    assert roles[0] == "cover" and roles[-1] == "summary"
    assert "content" in roles
    assert payload["cards"]
    assert payload["provenance"]["entries"]
    assert payload["protected_fields"]
    assert all(card["claim"] for card in payload["cards"])
    assert _sha(MD_FIXTURE) == before


def test_plan_writes_brief_and_report_atomically_and_is_deterministic(
    tmp_path, capsys
) -> None:
    brief_path = tmp_path / "brief.json"
    report_path = tmp_path / "plan-report.json"
    rc, out, err = _run_cli(
        capsys,
        [
            "plan",
            "--from",
            str(MD_FIXTURE),
            "--topic",
            "自定义 AIOps 主题",
            "--audience",
            "管理层",
            "--max-pages",
            "5",
            "--protected-term",
            "AIOps",
            "--out",
            str(brief_path),
            "--report",
            str(report_path),
        ],
    )
    assert rc == 0, err
    assert "plan 完成" in out
    brief = json.loads(brief_path.read_text(encoding="utf-8"))
    report = json.loads(report_path.read_text(encoding="utf-8"))
    assert brief["title"] == "自定义 AIOps 主题"
    assert brief["audience"] == "管理层"
    assert len(brief["pages"]) <= 5
    assert brief == report["brief"]
    assert report["mode"] == "rules"
    assert report["protected_fields"]

    first_brief = brief_path.read_bytes()
    first_report = report_path.read_bytes()
    rc2, _, err2 = _run_cli(
        capsys,
        [
            "plan",
            "--from",
            str(MD_FIXTURE),
            "--topic",
            "自定义 AIOps 主题",
            "--audience",
            "管理层",
            "--max-pages",
            "5",
            "--protected-term",
            "AIOps",
            "--out",
            str(brief_path),
            "--report",
            str(report_path),
        ],
    )
    assert rc2 == 0 and err2 == ""
    assert brief_path.read_bytes() == first_brief
    assert report_path.read_bytes() == first_report


@pytest.mark.parametrize(
    "args",
    [
        ["--max-pages", "2"],
        ["--audience", " "],
        ["--topic", " "],
        ["--max-attempts", "0"],
    ],
)
def test_plan_invalid_planning_options_return_2_without_outputs(
    args, tmp_path, capsys
) -> None:
    out = tmp_path / "brief.json"
    report = tmp_path / "report.json"
    rc, _, err = _run_cli(
        capsys,
        ["plan", "--from", str(MD_FIXTURE), *args, "--out", str(out), "--report", str(report)],
    )
    assert rc == 2
    assert err.startswith("错误：")
    assert not out.exists() and not report.exists()


def test_plan_missing_empty_and_corrupt_inputs_return_2_no_fake_artifacts(
    tmp_path, capsys
) -> None:
    out = tmp_path / "brief.json"
    out.write_text("OLD", encoding="utf-8")
    report = tmp_path / "report.json"
    empty = tmp_path / "empty.md"
    empty.write_text("", encoding="utf-8")
    corrupt = tmp_path / "bad.docx"
    corrupt.write_bytes(b"not a zip")
    directory = tmp_path / "dir"
    directory.mkdir()

    for bad in (tmp_path / "missing.md", empty, corrupt, directory):
        rc, stdout, err = _run_cli(
            capsys,
            ["plan", "--from", str(bad), "--out", str(out), "--report", str(report)],
        )
        assert rc == 2, bad
        assert stdout == ""
        assert err.startswith("错误：")
        assert out.read_text(encoding="utf-8") == "OLD"
        assert not report.exists()


def test_plan_rejects_output_same_as_source_or_directory(tmp_path, capsys) -> None:
    source = tmp_path / "doc.md"
    source.write_text("# 标题\n\n正文内容至少两句话。第二句。\n", encoding="utf-8")
    before = source.read_bytes()
    rc, _, err = _run_cli(capsys, ["plan", "--from", str(source), "--out", str(source)])
    assert rc == 2 and err.startswith("错误：")
    assert source.read_bytes() == before
    directory = tmp_path / "dir"
    directory.mkdir()
    rc, _, err = _run_cli(capsys, ["plan", "--from", str(source), "--report", str(directory)])
    assert rc == 2 and err.startswith("错误：")


def test_plan_replay_backend_offline_and_invalid_replay(tmp_path, capsys) -> None:
    replay = _write_replay(tmp_path / "replay.json")
    out = tmp_path / "brief.json"
    report = tmp_path / "report.json"
    rc, stdout, err = _run_cli(
        capsys,
        [
            "plan",
            "--from",
            str(MD_FIXTURE),
            "--replay",
            str(replay),
            "--out",
            str(out),
            "--report",
            str(report),
        ],
    )
    assert rc == 0, err
    assert "plan 完成" in stdout
    payload = json.loads(report.read_text(encoding="utf-8"))
    assert payload["mode"] == "backend"
    assert payload["backend"] == "ReplayBackend"
    assert payload["attempts"] == 1
    assert payload["brief"]["generation_mode"] == "backend"
    assert [card["claim"] for card in payload["cards"]] == [
        "国内企业级 AIOps 市场规模预计达到 128 亿元",
        "客户痛点集中在告警噪音、定位慢与知识沉淀难",
    ]

    tampered = _write_replay(tmp_path / "tampered.json", tamper=True)
    bad_out = tmp_path / "tampered-report.json"
    rc2, _, err2 = _run_cli(
        capsys,
        [
            "plan",
            "--from",
            str(MD_FIXTURE),
            "--replay",
            str(tampered),
            "--max-attempts",
            "1",
            "--out",
            str(bad_out),
        ],
    )
    assert rc2 == 2
    assert err2.startswith("错误：")
    assert not bad_out.exists()

    bad_json = tmp_path / "bad.json"
    bad_json.write_text("{not-json", encoding="utf-8")
    rc3, _, err3 = _run_cli(
        capsys, ["plan", "--from", str(MD_FIXTURE), "--replay", str(bad_json)]
    )
    assert rc3 == 2 and err3.startswith("错误：")


def test_plan_does_not_require_render_tools(tmp_path, capsys, monkeypatch) -> None:
    def fail_preview(*_args, **_kwargs):
        raise AssertionError("plan 不应触发渲染")

    monkeypatch.setattr(delivery_module, "preview_pptx", fail_preview)
    rc, out, err = _run_cli(capsys, ["plan", "--from", str(MD_FIXTURE)])
    assert rc == 0 and err == ""
    assert json.loads(out)["brief"]["title"]


# ---- generate：真实交付与交付包 schema ----


def test_generate_delivery_pack_schema_with_fake_render(tmp_path, capsys, monkeypatch) -> None:
    _install_fake_preview(monkeypatch)
    source = tmp_path / "doc.md"
    source.write_text(
        "# 季度复盘\n\n## 一、进展\n\n收入增长 18%，客户满意度 96%。交付周期缩短 30%。\n\n"
        "## 二、风险\n\n数据口径仍待审计，预计投入约 120 万元。\n",
        encoding="utf-8",
    )
    before = _sha(source)
    out_dir = tmp_path / "delivery"
    preview_dir = tmp_path / "previews"
    report_copy = tmp_path / "report-copy.json"
    rc, out, err = _run_cli(
        capsys,
        [
            "generate",
            "--from",
            str(source),
            "--out",
            str(out_dir),
            "--preview-dir",
            str(preview_dir),
            "--report",
            str(report_copy),
        ],
    )
    assert rc == 0, err
    assert "generate 完成" in out
    assert _sha(source) == before
    assert sorted(path.name for path in out_dir.iterdir()) == sorted(DELIVERY_FILES)
    assert not any(path.name.startswith(".") for path in out_dir.iterdir())

    brief = json.loads((out_dir / "brief.json").read_text(encoding="utf-8"))
    evidence = json.loads((out_dir / "evidence.json").read_text(encoding="utf-8"))
    report = json.loads((out_dir / "report.json").read_text(encoding="utf-8"))
    assert report_copy.read_bytes() == (out_dir / "report.json").read_bytes()
    assert report["schema_version"] == 1
    assert report["command"] == "generate"
    assert report["status"] == "passed"
    assert report["source"]["sha256"] == before
    assert report["source"]["format"] == "md"
    assert report["plan"]["mode"] == "rules"
    assert report["plan"]["pages"] == len(brief["pages"])
    assert report["plan"]["cards"] == len(evidence["cards"])
    assert evidence["schema_version"] == 1
    assert evidence["provenance"]["entries"]
    assert evidence["protected_fields"]
    assert report["artifacts"]["deck"]["path"] == "deck.pptx"
    assert report["artifacts"]["deck"]["sha256"] == _sha(out_dir / "deck.pptx")
    assert report["artifacts"]["brief"]["sha256"] == _sha(out_dir / "brief.json")
    assert report["artifacts"]["evidence"]["sha256"] == _sha(out_dir / "evidence.json")
    assert report["artifacts"]["report"] == {"path": "report.json"}
    assert report["artifacts"]["preview"] is None
    assert report["quality"]["ok"] is True
    assert report["quality"]["static"] == {"status": "passed", "issues": []}
    assert report["quality"]["ooxml"] == {"status": "passed", "issues": []}
    assert report["quality"]["render"]["status"] == "passed"
    assert report["quality"]["render"]["toolchain"] == "LibreOffice→PDF→PNG"
    assert report["quality"]["render"]["pages"] >= 3
    assert report["quality"]["visual"]["status"] == "passed"
    assert report["quality"]["visual"]["issues"] == []
    assert len(report["quality"]["visual"]["pages"]) == report["quality"]["render"]["pages"]
    assert report["review"]["ok"] is True
    assert report["preview"]["rendered"] is True
    assert report["preview"]["files"] == [
        f"slide-{index}.png" for index in range(1, report["quality"]["render"]["pages"] + 1)
    ]
    assert report["preview"]["delivery_dir"] is None
    assert report["preview"]["external_dir"] == str(preview_dir)
    assert sorted(path.name for path in preview_dir.iterdir()) == report["preview"]["files"]

    prs = Presentation(str(out_dir / "deck.pptx"))
    assert len(prs.slides) == report["quality"]["render"]["pages"]
    text = "\n".join(
        shape.text_frame.text
        for slide in prs.slides
        for shape in slide.shapes
        if shape.has_text_frame
    )
    assert brief["title"] in text
    notes = [
        slide.notes_slide.notes_text_frame.text
        for slide in prs.slides
        if slide.has_notes_slide
    ]
    assert all(note.strip() for note in notes)


def test_generate_preview_flag_embeds_pngs_in_pack(tmp_path, capsys, monkeypatch) -> None:
    _install_fake_preview(monkeypatch)
    out_dir = tmp_path / "delivery"
    rc, _, err = _run_cli(
        capsys,
        ["generate", "--from", str(MD_FIXTURE), "--out", str(out_dir), "--preview"],
    )
    assert rc == 0, err
    report = json.loads((out_dir / "report.json").read_text(encoding="utf-8"))
    assert report["artifacts"]["preview"]["path"] == "preview"
    assert report["preview"]["delivery_dir"] == "preview"
    assert report["preview"]["external_dir"] is None
    files = report["preview"]["files"]
    assert files
    assert all((out_dir / "preview" / name).is_file() for name in files)
    assert not any(path.name.startswith(".") for path in out_dir.iterdir())


def test_generate_is_byte_deterministic(tmp_path, capsys, monkeypatch) -> None:
    _install_fake_preview(monkeypatch)
    out_a = tmp_path / "a"
    out_b = tmp_path / "b"
    for out in (out_a, out_b):
        rc, _, err = _run_cli(
            capsys,
            ["generate", "--from", str(MD_FIXTURE), "--out", str(out)],
        )
        assert rc == 0, err
    for name in DELIVERY_FILES:
        assert (out_a / name).read_bytes() == (out_b / name).read_bytes(), name
    with zipfile.ZipFile(out_a / "deck.pptx") as archive:
        assert all(
            info.date_time == (1980, 1, 1, 0, 0, 0) for info in archive.infolist()
        )


def test_generate_real_render_fixture_end_to_end(tmp_path, capsys, monkeypatch) -> None:
    out_dir = tmp_path / "real-delivery"
    preview_dir = tmp_path / "real-previews"
    if not HAS_RENDER_TOOLS:
        rc, _, err = _run_cli(
            capsys,
            [
                "generate",
                "--from",
                str(MD_FIXTURE),
                "--out",
                str(out_dir),
                "--preview-dir",
                str(preview_dir),
            ],
        )
        assert rc == 2
        assert err.startswith("错误：")
        assert not out_dir.exists() and not preview_dir.exists()
        return
    rc, out, err = _run_cli(
        capsys,
        [
            "generate",
            "--from",
            str(MD_FIXTURE),
            "--out",
            str(out_dir),
            "--preview-dir",
            str(preview_dir),
        ],
    )
    assert rc == 0, err
    assert "质量门通过" in out
    report = json.loads((out_dir / "report.json").read_text(encoding="utf-8"))
    assert report["quality"]["ok"] is True
    assert report["quality"]["static"]["status"] == "passed"
    assert report["quality"]["ooxml"]["status"] == "passed"
    assert report["quality"]["render"]["status"] == "passed"
    assert report["quality"]["visual"]["status"] == "passed"
    assert len(report["quality"]["visual"]["pages"]) == 6
    content_pages = [
        page for page in report["quality"]["visual"]["pages"] if page["role"] == "content"
    ]
    assert content_pages
    for page in content_pages:
        assert page["ink_ratio"] >= 0.15
        assert page["max_empty_ratio"] <= 0.28
        assert page["issues"] == []
    pngs = sorted(preview_dir.glob("slide-*.png"))
    assert len(pngs) == 6
    for png in pngs:
        with Image.open(png) as img:
            assert img.width > 100 and img.height > 100


# ---- generate：错误路径、门禁阻断与原子回滚 ----


@pytest.mark.parametrize(
    "case",
    ["missing", "empty", "corrupt", "out_is_file", "preview_inside_out"],
)
def test_generate_input_and_destination_errors_return_2_no_artifacts(
    case, tmp_path, capsys, monkeypatch
) -> None:
    _install_fake_preview(monkeypatch)
    source = MD_FIXTURE
    out_dir = tmp_path / "out"
    preview_dir = tmp_path / "preview"
    extra: list[str] = []
    if case == "missing":
        source = tmp_path / "missing.md"
    elif case == "empty":
        source = tmp_path / "empty.md"
        source.write_text("", encoding="utf-8")
    elif case == "corrupt":
        source = tmp_path / "bad.docx"
        source.write_bytes(b"not a zip")
    elif case == "out_is_file":
        out_dir.write_text("OLD", encoding="utf-8")
    elif case == "preview_inside_out":
        preview_dir = out_dir / "preview"
    rc, stdout, err = _run_cli(
        capsys,
        [
            "generate",
            "--from",
            str(source),
            "--out",
            str(out_dir),
            *extra,
            "--preview-dir",
            str(preview_dir),
        ],
    )
    assert rc == 2
    assert stdout == ""
    assert err.startswith("错误：")
    if case == "out_is_file":
        assert out_dir.read_text(encoding="utf-8") == "OLD"
        assert not preview_dir.exists()
    else:
        assert not out_dir.exists()
        assert not preview_dir.exists()


def test_generate_static_gate_failure_blocks_and_preserves_existing(
    tmp_path, capsys, monkeypatch
) -> None:
    _install_fake_preview(monkeypatch)
    out_dir = tmp_path / "delivery"
    out_dir.mkdir()
    old_deck = out_dir / "deck.pptx"
    old_deck.write_text("OLD-DECK", encoding="utf-8")
    old_report = out_dir / "report.json"
    old_report.write_text("OLD-REPORT", encoding="utf-8")
    monkeypatch.setattr(
        delivery_module,
        "run_gates",
        lambda _prs: GateReport(["[ST004] 模拟静态门失败"]),
    )
    preview_dir = tmp_path / "previews"
    rc, _, err = _run_cli(
        capsys,
        [
            "generate",
            "--from",
            str(MD_FIXTURE),
            "--out",
            str(out_dir),
            "--preview-dir",
            str(preview_dir),
        ],
    )
    assert rc == 2
    assert err.startswith("错误：") and "静态门未通过" in err
    assert old_deck.read_text(encoding="utf-8") == "OLD-DECK"
    assert old_report.read_text(encoding="utf-8") == "OLD-REPORT"
    assert not (out_dir / "brief.json").exists()
    assert not preview_dir.exists()
    assert not any(path.name.startswith(".") for path in out_dir.iterdir())


def test_generate_ooxml_failure_blocks_without_artifacts(
    tmp_path, capsys, monkeypatch
) -> None:
    _install_fake_preview(monkeypatch)
    monkeypatch.setattr(
        delivery_module,
        "validate_pptx_package",
        lambda _path: GateReport(["[OOXML003] 模拟包校验失败"]),
    )
    out_dir = tmp_path / "delivery"
    rc, _, err = _run_cli(
        capsys, ["generate", "--from", str(MD_FIXTURE), "--out", str(out_dir)]
    )
    assert rc == 2
    assert err.startswith("错误：") and "OOXML" in err
    assert not out_dir.exists()


def test_generate_visual_gate_failure_blocks_without_artifacts(
    tmp_path, capsys, monkeypatch
) -> None:
    _install_fake_preview(monkeypatch, blank=True)
    out_dir = tmp_path / "delivery"
    preview_dir = tmp_path / "previews"
    rc, _, err = _run_cli(
        capsys,
        [
            "generate",
            "--from",
            str(MD_FIXTURE),
            "--out",
            str(out_dir),
            "--preview-dir",
            str(preview_dir),
        ],
    )
    assert rc == 2
    assert err.startswith("错误：") and "视觉门未通过" in err
    assert not out_dir.exists()
    assert not preview_dir.exists()


def test_generate_preview_unavailable_and_render_failure_block(
    tmp_path, capsys, monkeypatch
) -> None:
    out_dir = tmp_path / "delivery"
    _install_fake_preview(
        monkeypatch, raiser=PreviewUnavailableError("未找到 LibreOffice/soffice")
    )
    rc, _, err = _run_cli(
        capsys, ["generate", "--from", str(MD_FIXTURE), "--out", str(out_dir)]
    )
    assert rc == 2
    assert err.startswith("错误：") and "渲染" in err and "不可用" in err
    assert not out_dir.exists()

    _install_fake_preview(monkeypatch, raiser=PreviewUnavailableError("soffice 转换失败：boom"))
    rc2, _, err2 = _run_cli(
        capsys, ["generate", "--from", str(MD_FIXTURE), "--out", str(out_dir)]
    )
    assert rc2 == 2
    assert err2.startswith("错误：") and "boom" in err2
    assert not out_dir.exists()


def test_generate_render_page_count_mismatch_blocks(
    tmp_path, capsys, monkeypatch
) -> None:
    _install_fake_preview(monkeypatch, page_delta=-1)
    out_dir = tmp_path / "delivery"
    rc, _, err = _run_cli(
        capsys, ["generate", "--from", str(MD_FIXTURE), "--out", str(out_dir)]
    )
    assert rc == 2
    assert err.startswith("错误：") and "渲染页数" in err
    assert not out_dir.exists()


def test_generate_table_skeleton_without_table_data_blocks_no_silent_downgrade(
    tmp_path, capsys
) -> None:
    replay = _write_replay(tmp_path / "replay.json")
    payload = json.loads(replay.read_text(encoding="utf-8"))
    director = json.loads(payload["responses"]["Director（导演）"])
    director["pages"][1]["skeleton"] = "table"
    payload["responses"]["Director（导演）"] = json.dumps(
        director, ensure_ascii=False
    )
    replay.write_text(json.dumps(payload, ensure_ascii=False), encoding="utf-8")
    out_dir = tmp_path / "delivery"
    rc, _, err = _run_cli(
        capsys,
        [
            "generate",
            "--from",
            str(MD_FIXTURE),
            "--replay",
            str(replay),
            "--out",
            str(out_dir),
        ],
    )
    assert rc == 2
    assert err.startswith("错误：") and "table" in err
    assert not out_dir.exists()


def test_generate_commit_failure_rolls_back_delivery_and_preview(
    tmp_path, capsys, monkeypatch
) -> None:
    _install_fake_preview(monkeypatch)
    out_dir = tmp_path / "delivery"
    out_dir.mkdir()
    old_deck = out_dir / "deck.pptx"
    old_deck.write_text("OLD-DECK", encoding="utf-8")
    old_report = out_dir / "report.json"
    old_report.write_text("OLD-REPORT", encoding="utf-8")
    preview_dir = tmp_path / "previews"
    preview_dir.mkdir()
    old_png = preview_dir / "slide-1.png"
    old_png.write_bytes(b"OLD-PNG")
    real_replace = os.replace

    def flaky(src_path, dst_path):
        if (
            Path(dst_path).name == "slide-1.png"
            and Path(dst_path).parent == preview_dir
            and Path(src_path).parent.name.startswith(".previews.staging-")
        ):
            raise OSError("disk full")
        return real_replace(src_path, dst_path)

    monkeypatch.setattr(delivery_module.os, "replace", flaky)
    rc, _, err = _run_cli(
        capsys,
        [
            "generate",
            "--from",
            str(MD_FIXTURE),
            "--out",
            str(out_dir),
            "--preview-dir",
            str(preview_dir),
        ],
    )
    assert rc == 2
    assert err.startswith("错误：") and "提交失败" in err
    assert old_deck.read_text(encoding="utf-8") == "OLD-DECK"
    assert old_report.read_text(encoding="utf-8") == "OLD-REPORT"
    assert old_png.read_bytes() == b"OLD-PNG"
    assert not (out_dir / "brief.json").exists()
    assert not (out_dir / "evidence.json").exists()
    assert not any(
        path.name.startswith(".")
        for path in [*out_dir.iterdir(), *preview_dir.iterdir()]
    )


def test_generate_rerun_prunes_old_preview_when_flag_removed(
    tmp_path, capsys, monkeypatch
) -> None:
    _install_fake_preview(monkeypatch)
    out_dir = tmp_path / "delivery"
    rc, _, err = _run_cli(
        capsys,
        ["generate", "--from", str(MD_FIXTURE), "--out", str(out_dir), "--preview"],
    )
    assert rc == 0, err
    assert (out_dir / "preview").is_dir()
    rc2, _, err2 = _run_cli(
        capsys, ["generate", "--from", str(MD_FIXTURE), "--out", str(out_dir)]
    )
    assert rc2 == 0, err2
    assert not (out_dir / "preview").exists()
    report = json.loads((out_dir / "report.json").read_text(encoding="utf-8"))
    assert report["preview"]["delivery_dir"] is None
    assert not any(path.name.startswith(".") for path in out_dir.iterdir())


def test_generate_replay_backend_offline_pack(tmp_path, capsys, monkeypatch) -> None:
    _install_fake_preview(monkeypatch)
    replay = _write_replay(tmp_path / "replay.json")
    out_dir = tmp_path / "delivery"
    rc, _, err = _run_cli(
        capsys,
        [
            "generate",
            "--from",
            str(MD_FIXTURE),
            "--replay",
            str(replay),
            "--out",
            str(out_dir),
        ],
    )
    assert rc == 0, err
    report = json.loads((out_dir / "report.json").read_text(encoding="utf-8"))
    assert report["plan"]["mode"] == "backend"
    assert report["plan"]["backend"] == "ReplayBackend"
    assert report["plan"]["attempts"] == 1
    evidence = json.loads((out_dir / "evidence.json").read_text(encoding="utf-8"))
    assert evidence["mode"] == "backend"
    assert [card["claim"] for card in evidence["cards"]] == [
        "国内企业级 AIOps 市场规模预计达到 128 亿元",
        "客户痛点集中在告警噪音、定位慢与知识沉淀难",
    ]
    brief = json.loads((out_dir / "brief.json").read_text(encoding="utf-8"))
    assert brief["generation_mode"] == "backend"


def test_generate_brief_mismatch_rejected(tmp_path) -> None:
    doc = ingest_document(MD_FIXTURE)
    _, report = ingest_and_plan(MD_FIXTURE)
    report.brief.source_sha256 = "0" * 64
    with pytest.raises(ValueError, match="sha256"):
        build_deck_from_report(report, doc)


def test_generate_direct_api_rejects_bad_dpi(tmp_path) -> None:
    with pytest.raises(ValueError, match="dpi"):
        generate_delivery(MD_FIXTURE, tmp_path / "out", dpi=0)
    assert not (tmp_path / "out").exists()


def test_generate_review_critical_blocks(monkeypatch, tmp_path) -> None:
    from pptforge.roles.reviewer import Finding, Reviewer, Verdict

    class _CriticalReviewer(Reviewer):
        def __init__(self) -> None:
            super().__init__(None)

        def review(self, deck: Deck) -> Verdict:
            verdict = super().review(deck)
            verdict.findings.append(
                Finding("RV001", "critical", "P1 / note", "模拟 critical", "补 note")
            )
            return verdict

    monkeypatch.setattr(delivery_module, "Reviewer", _CriticalReviewer)
    with pytest.raises(DeliveryError, match="评审未通过"):
        generate_delivery(MD_FIXTURE, tmp_path / "out")
    assert not (tmp_path / "out").exists()


def test_generate_table_document_uses_source_rows(tmp_path) -> None:
    doc = ingest_document(DOCX_FIXTURE)
    _, report = ingest_and_plan(DOCX_FIXTURE)
    deck = build_deck_from_report(report, doc)
    table_pages = [page for page in deck.pages if page.skeleton == "table"]
    assert table_pages
    assert table_pages[0].table == [
        ["区域", "收入（万元）", "同比", "负责人"],
        ["华东", "4,280", "+18.2%", "张敏"],
        ["华南", "3,150", "+9.4%", "李强"],
        ["合计", "7,430", "+14.0%", "运营部"],
    ]
    assert "来源引用" in (table_pages[0].note or "")
    assert all(page.note for page in deck.pages)


def test_generate_native_editable_deck_and_notes(tmp_path, monkeypatch) -> None:
    _install_fake_preview(monkeypatch)
    out_dir = tmp_path / "delivery"
    generate_delivery(MD_FIXTURE, out_dir, preview=True)
    prs = Presentation(str(out_dir / "deck.pptx"))
    assert len(prs.slides) == 6
    titles = [
        shape.text_frame.text
        for shape in prs.slides[1].shapes
        if shape.has_text_frame and shape.text_frame.text.strip()
    ]
    assert any("市场概况" in text for text in titles)
    assert any(getattr(shape, "has_table", False) for shape in prs.slides[3].shapes)
    assert all(
        slide.notes_slide.notes_text_frame.text.strip() for slide in prs.slides
    )


def test_other_fixture_formats_plan_end_to_end(capsys) -> None:
    for fixture in (TXT_FIXTURE, DOCX_FIXTURE):
        rc, out, err = _run_cli(capsys, ["plan", "--from", str(fixture)])
        assert rc == 0, f"{fixture.name}: {err}"
        payload = json.loads(out)
        assert payload["brief"]["pages"]
        assert payload["cards"]


def test_pages_helper_keeps_claim_and_source_refs_in_note() -> None:
    doc = ingest_document(MD_FIXTURE)
    _, report = ingest_and_plan(MD_FIXTURE)
    deck = build_deck_from_report(report, doc)
    assert deck.pages[0].role == "cover"
    assert deck.pages[-1].role == "summary"
    content_pages = [page for page in deck.pages if page.role == "content"]
    assert content_pages
    for page in content_pages:
        assert page.skeleton in {"stat", "track", "topology", "table"}
        assert page.note and "来源引用" in page.note
        assert page.title
        assert page.claim
    summary = deck.pages[-1]
    assert summary.title
    assert summary.items
    assert "论点链主线" in (summary.note or "")


def test_summary_handles_many_content_pages_without_overlap(
    tmp_path, capsys, monkeypatch
) -> None:
    _install_fake_preview(monkeypatch)
    sections = "\n\n".join(
        f"## 第{idx}节\n\n指标{idx} 达到 {10 + idx}%，关键结论用于总结。"
        for idx in range(1, 7)
    )
    source = tmp_path / "many.md"
    source.write_text(f"# 多章节素材\n\n{sections}\n", encoding="utf-8")
    out_dir = tmp_path / "delivery"
    rc, _, err = _run_cli(
        capsys,
        [
            "generate",
            "--from",
            str(source),
            "--max-pages",
            "8",
            "--out",
            str(out_dir),
        ],
    )
    assert rc == 0, err
    prs = Presentation(str(out_dir / "deck.pptx"))
    assert len(prs.slides) == 8


def test_generate_accepts_native_fixture_with_preview_embedded(
    tmp_path, capsys, monkeypatch
) -> None:
    _install_fake_preview(monkeypatch)
    out_dir = tmp_path / "delivery"
    rc, _, err = _run_cli(
        capsys,
        ["generate", "--from", str(TXT_FIXTURE), "--out", str(out_dir), "--preview"],
    )
    assert rc == 0, err
    report = json.loads((out_dir / "report.json").read_text(encoding="utf-8"))
    assert report["source"]["format"] == "txt"
    assert report["quality"]["visual"]["status"] == "passed"
    assert report["preview"]["files"]


def test_deck_validation_error_from_bad_items():
    page = Page(role="content", skeleton="table", title="表", note="备注")
    deck = Deck(title="t", pages=[page])
    assert deck.validate()
    assert page.table is None


# ---- GEN-003 review hardening：源包含、目标类型、路径冲突清理、安全备份 ----


def _mini_doc(path: Path) -> Path:
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(
        "# 素材\n\n## 一、背景\n\n内容增长 10%，风险仍待审计。\n", encoding="utf-8"
    )
    return path


def test_generate_rejects_source_inside_out_or_preview_tree(
    tmp_path, capsys, monkeypatch
) -> None:
    _install_fake_preview(monkeypatch)
    out_dir = tmp_path / "delivery"
    out_dir.mkdir()
    source = _mini_doc(out_dir / "source.md")
    before = source.read_bytes()
    rc, _, err = _run_cli(
        capsys,
        ["generate", "--from", str(source), "--out", str(out_dir)],
    )
    assert rc == 2
    assert err.startswith("错误：") and "源文档" in err
    assert source.read_bytes() == before
    assert sorted(path.name for path in out_dir.iterdir()) == ["source.md"]
    assert not any(path.name.startswith(".") for path in tmp_path.iterdir())

    out2 = tmp_path / "delivery2"
    out2.mkdir()
    nested = _mini_doc(out2 / "preview" / "source.md")
    before_nested = nested.read_bytes()
    rc2, _, err2 = _run_cli(
        capsys,
        ["generate", "--from", str(nested), "--out", str(out2)],
    )
    assert rc2 == 2
    assert err2.startswith("错误：") and "源文档" in err2
    assert nested.read_bytes() == before_nested
    assert not (out2 / "deck.pptx").exists()
    assert not any(path.name.startswith(".") for path in out2.iterdir())

    preview_dir = tmp_path / "previews"
    preview_dir.mkdir()
    in_preview = _mini_doc(preview_dir / "source.md")
    before_preview = in_preview.read_bytes()
    out3 = tmp_path / "delivery3"
    rc3, _, err3 = _run_cli(
        capsys,
        [
            "generate",
            "--from",
            str(in_preview),
            "--out",
            str(out3),
            "--preview-dir",
            str(preview_dir),
        ],
    )
    assert rc3 == 2
    assert err3.startswith("错误：") and "源文档" in err3
    assert in_preview.read_bytes() == before_preview
    assert not out3.exists()
    assert sorted(path.name for path in preview_dir.iterdir()) == ["source.md"]


def test_generate_rejects_source_inside_out_via_relative_path(
    tmp_path, capsys, monkeypatch
) -> None:
    _install_fake_preview(monkeypatch)
    monkeypatch.chdir(tmp_path)
    out_dir = Path("delivery")
    out_dir.mkdir()
    source = _mini_doc(out_dir / "source.md")
    before = source.read_bytes()
    rc, _, err = _run_cli(
        capsys,
        ["generate", "--from", "delivery/source.md", "--out", "delivery"],
    )
    assert rc == 2
    assert err.startswith("错误：") and "源文档" in err
    assert source.read_bytes() == before
    assert sorted(path.name for path in out_dir.iterdir()) == ["source.md"]


def test_generate_rejects_source_symlink_cases_inside_out(
    tmp_path, capsys, monkeypatch
) -> None:
    _install_fake_preview(monkeypatch)
    out_dir = tmp_path / "delivery"
    out_dir.mkdir()
    real = _mini_doc(out_dir / "real.md")
    before_real = real.read_bytes()
    link = tmp_path / "source-link.md"
    link.symlink_to(real)
    rc, _, err = _run_cli(
        capsys, ["generate", "--from", str(link), "--out", str(out_dir)]
    )
    assert rc == 2
    assert err.startswith("错误：") and "源文档" in err
    assert real.read_bytes() == before_real
    assert sorted(path.name for path in out_dir.iterdir()) == ["real.md"]

    outside = tmp_path / "outside"
    outside_source = _mini_doc(outside / "source.md")
    before_outside = outside_source.read_bytes()
    out2 = tmp_path / "delivery2"
    out2.mkdir()
    (out2 / "linked").symlink_to(outside, target_is_directory=True)
    via_symlink = out2 / "linked" / "source.md"
    rc2, _, err2 = _run_cli(
        capsys, ["generate", "--from", str(via_symlink), "--out", str(out2)]
    )
    assert rc2 == 2
    assert err2.startswith("错误：") and "源文档" in err2
    assert outside_source.read_bytes() == before_outside
    assert sorted(path.name for path in out2.iterdir()) == ["linked"]
    assert sorted(path.name for path in outside.iterdir()) == ["source.md"]


def test_generate_rejects_directory_and_symlink_delivery_targets(
    tmp_path, capsys, monkeypatch
) -> None:
    _install_fake_preview(monkeypatch)
    out_dir = tmp_path / "delivery"
    out_dir.mkdir()
    deck_dir = out_dir / "deck.pptx"
    deck_dir.mkdir()
    marker = deck_dir / "keep.txt"
    marker.write_text("KEEP", encoding="utf-8")
    rc, _, err = _run_cli(
        capsys, ["generate", "--from", str(MD_FIXTURE), "--out", str(out_dir)]
    )
    assert rc == 2
    assert err.startswith("错误：") and "deck.pptx" in err
    assert marker.read_text(encoding="utf-8") == "KEEP"
    assert sorted(path.name for path in out_dir.iterdir()) == ["deck.pptx"]
    assert marker.parent == deck_dir
    assert not any(path.name.startswith(".") for path in tmp_path.iterdir())

    out2 = tmp_path / "delivery2"
    out2.mkdir()
    external = tmp_path / "external.txt"
    external.write_text("EXT", encoding="utf-8")
    link = out2 / "brief.json"
    link.symlink_to(external)
    rc2, _, err2 = _run_cli(
        capsys, ["generate", "--from", str(MD_FIXTURE), "--out", str(out2)]
    )
    assert rc2 == 2
    assert err2.startswith("错误：") and "brief.json" in err2
    assert external.read_text(encoding="utf-8") == "EXT"
    assert link.is_symlink()
    assert sorted(path.name for path in out2.iterdir()) == ["brief.json"]


def test_generate_rejects_directory_preview_targets_and_keeps_user_content(
    tmp_path, capsys, monkeypatch
) -> None:
    _install_fake_preview(monkeypatch)
    out_dir = tmp_path / "delivery"
    preview_dir = tmp_path / "previews"
    preview_dir.mkdir()
    target_dir = preview_dir / "slide-1.png"
    target_dir.mkdir()
    marker = target_dir / "keep.txt"
    marker.write_text("KEEP", encoding="utf-8")
    rc, _, err = _run_cli(
        capsys,
        [
            "generate",
            "--from",
            str(MD_FIXTURE),
            "--out",
            str(out_dir),
            "--preview-dir",
            str(preview_dir),
        ],
    )
    assert rc == 2
    assert err.startswith("错误：") and "slide-1.png" in err
    assert marker.read_text(encoding="utf-8") == "KEEP"
    assert not out_dir.exists()
    assert sorted(path.name for path in preview_dir.iterdir()) == ["slide-1.png"]
    assert not any(path.name.startswith(".") for path in tmp_path.iterdir())

    out2 = tmp_path / "delivery2"
    out2.mkdir()
    (out2 / "preview").write_text("USER-PREVIEW", encoding="utf-8")
    rc2, _, err2 = _run_cli(
        capsys,
        ["generate", "--from", str(MD_FIXTURE), "--out", str(out2), "--preview"],
    )
    assert rc2 == 2
    assert err2.startswith("错误：") and "preview" in err2
    assert (out2 / "preview").read_text(encoding="utf-8") == "USER-PREVIEW"
    assert not (out2 / "deck.pptx").exists()

    out3 = tmp_path / "delivery3"
    out3.mkdir()
    managed = out3 / "preview"
    managed.mkdir()
    user_file = managed / "notes.txt"
    user_file.write_text("USER-NOTES", encoding="utf-8")
    rc3, _, err3 = _run_cli(
        capsys,
        ["generate", "--from", str(MD_FIXTURE), "--out", str(out3), "--preview"],
    )
    assert rc3 == 2
    assert err3.startswith("错误：") and "preview" in err3
    assert user_file.read_text(encoding="utf-8") == "USER-NOTES"
    assert not (out3 / "deck.pptx").exists()
    assert not any(path.name.startswith(".") for path in out3.iterdir())


def test_generate_rejects_symlink_output_dirs_and_report_target_types(
    tmp_path, capsys, monkeypatch
) -> None:
    _install_fake_preview(monkeypatch)
    real_out = tmp_path / "real-out"
    real_out.mkdir()
    link_out = tmp_path / "link-out"
    link_out.symlink_to(real_out, target_is_directory=True)
    rc, _, err = _run_cli(
        capsys, ["generate", "--from", str(MD_FIXTURE), "--out", str(link_out)]
    )
    assert rc == 2
    assert err.startswith("错误：")
    assert list(real_out.iterdir()) == []

    report_dir = tmp_path / "report-target"
    report_dir.mkdir()
    marker = report_dir / "keep.txt"
    marker.write_text("KEEP", encoding="utf-8")
    out_dir = tmp_path / "delivery"
    rc2, _, err2 = _run_cli(
        capsys,
        [
            "generate",
            "--from",
            str(MD_FIXTURE),
            "--out",
            str(out_dir),
            "--report",
            str(report_dir),
        ],
    )
    assert rc2 == 2
    assert err2.startswith("错误：")
    assert marker.read_text(encoding="utf-8") == "KEEP"
    assert not out_dir.exists()


def test_generate_rejects_report_ancestor_without_leaving_parent_dirs(
    tmp_path, capsys, monkeypatch
) -> None:
    _install_fake_preview(monkeypatch)
    parent = tmp_path / "new" / "root"
    out_dir = parent / "delivery"
    rc, _, err = _run_cli(
        capsys,
        [
            "generate",
            "--from",
            str(MD_FIXTURE),
            "--out",
            str(out_dir),
            "--report",
            str(parent),
        ],
    )
    assert rc == 2
    assert err.startswith("错误：") and "--report" in err
    assert not (tmp_path / "new").exists()

    parent2 = tmp_path / "new2" / "root"
    preview_dir = parent2 / "previews"
    out2 = tmp_path / "delivery2"
    rc2, _, err2 = _run_cli(
        capsys,
        [
            "generate",
            "--from",
            str(MD_FIXTURE),
            "--out",
            str(out2),
            "--preview-dir",
            str(preview_dir),
            "--report",
            str(parent2),
        ],
    )
    assert rc2 == 2
    assert err2.startswith("错误：") and "--report" in err2
    assert not (tmp_path / "new2").exists()
    assert not out2.exists()


def test_generate_cleanup_created_parent_dirs_on_prepare_failure(
    tmp_path, capsys, monkeypatch
) -> None:
    _install_fake_preview(monkeypatch)
    out_dir = tmp_path / "new" / "delivery"
    preview_dir = tmp_path / "new2" / "previews"
    report_path = tmp_path / "report-copy.json"

    def fail_report_prepare(*_args, **_kwargs):
        raise ValueError("模拟报告暂存失败")

    monkeypatch.setattr(delivery_module, "_prepare_file_target", fail_report_prepare)
    rc, _, err = _run_cli(
        capsys,
        [
            "generate",
            "--from",
            str(MD_FIXTURE),
            "--out",
            str(out_dir),
            "--preview-dir",
            str(preview_dir),
            "--report",
            str(report_path),
        ],
    )
    assert rc == 2
    assert err.startswith("错误：") and "模拟报告暂存失败" in err
    assert not (tmp_path / "new").exists()
    assert not (tmp_path / "new2").exists()
    assert not report_path.exists()
    assert not any(path.name.startswith(".") for path in tmp_path.iterdir())


def test_generate_cleanup_created_parent_dirs_on_preview_oserror(
    tmp_path, capsys, monkeypatch
) -> None:
    _install_fake_preview(monkeypatch)
    blocked = tmp_path / "blocked"
    blocked.write_text("FILE", encoding="utf-8")
    out_dir = tmp_path / "new" / "delivery"
    preview_dir = blocked / "previews"
    rc, _, err = _run_cli(
        capsys,
        [
            "generate",
            "--from",
            str(MD_FIXTURE),
            "--out",
            str(out_dir),
            "--preview-dir",
            str(preview_dir),
        ],
    )
    assert rc == 2
    assert err.startswith("错误：")
    assert blocked.read_text(encoding="utf-8") == "FILE"
    assert not (tmp_path / "new").exists()
    assert not any(path.name.startswith(".") for path in tmp_path.iterdir())


def test_report_backup_never_unlinks_preexisting_like_paths(
    tmp_path, capsys, monkeypatch
) -> None:
    _install_fake_preview(monkeypatch)
    report_path = tmp_path / "report-copy.json"
    report_path.write_text("OLD-REPORT", encoding="utf-8")
    legacy_file = tmp_path / f".{report_path.name}.backup-{os.getpid()}"
    legacy_file.write_text("LEGACY-FILE", encoding="utf-8")
    out_dir = tmp_path / "delivery"
    rc, _, err = _run_cli(
        capsys,
        [
            "generate",
            "--from",
            str(MD_FIXTURE),
            "--out",
            str(out_dir),
            "--report",
            str(report_path),
        ],
    )
    assert rc == 0, err
    assert legacy_file.read_text(encoding="utf-8") == "LEGACY-FILE"
    assert report_path.read_bytes() == (out_dir / "report.json").read_bytes()
    leftovers = [
        path.name
        for path in tmp_path.iterdir()
        if path.name.startswith(".")
        and path.name != legacy_file.name
    ]
    assert leftovers == []


def test_report_backup_ignores_preexisting_like_directory(
    tmp_path, capsys, monkeypatch
) -> None:
    _install_fake_preview(monkeypatch)
    report_path = tmp_path / "report-copy.json"
    report_path.write_text("OLD-REPORT", encoding="utf-8")
    legacy_dir = tmp_path / f".{report_path.name}.backup-{os.getpid()}"
    legacy_dir.mkdir()
    marker = legacy_dir / "keep.txt"
    marker.write_text("KEEP", encoding="utf-8")
    out_dir = tmp_path / "delivery"
    rc, _, err = _run_cli(
        capsys,
        [
            "generate",
            "--from",
            str(MD_FIXTURE),
            "--out",
            str(out_dir),
            "--report",
            str(report_path),
        ],
    )
    assert rc == 0, err
    assert marker.read_text(encoding="utf-8") == "KEEP"
    assert report_path.read_bytes() == (out_dir / "report.json").read_bytes()
    assert legacy_dir.is_dir()


def test_report_rollback_restores_old_file_and_cleans_safe_backup(
    tmp_path, capsys, monkeypatch
) -> None:
    _install_fake_preview(monkeypatch)
    report_path = tmp_path / "report-copy.json"
    report_path.write_text("OLD-REPORT", encoding="utf-8")
    out_dir = tmp_path / "delivery"
    out_dir.mkdir()
    old_deck = out_dir / "deck.pptx"
    old_deck.write_text("OLD-DECK", encoding="utf-8")
    real_replace = os.replace

    def flaky(src_path, dst_path):
        if (
            Path(dst_path) == report_path
            and Path(src_path).name.startswith(f".{report_path.name}.staging-")
        ):
            raise OSError("disk full")
        return real_replace(src_path, dst_path)

    monkeypatch.setattr(delivery_module.os, "replace", flaky)
    rc, _, err = _run_cli(
        capsys,
        [
            "generate",
            "--from",
            str(MD_FIXTURE),
            "--out",
            str(out_dir),
            "--report",
            str(report_path),
        ],
    )
    assert rc == 2
    assert err.startswith("错误：") and "提交失败" in err
    assert report_path.read_text(encoding="utf-8") == "OLD-REPORT"
    assert old_deck.read_text(encoding="utf-8") == "OLD-DECK"
    assert not (out_dir / "brief.json").exists()
    leftovers = [
        path.name
        for path in tmp_path.iterdir()
        if path.name.startswith(".") and path.name not in {"delivery"}
    ]
    assert leftovers == []


# ---- 第二轮 review 加固：不完整回滚备份保留 / skeleton None / 帮助契约 ----


def test_generate_partial_rollback_preserves_backup_after_outer_cleanup(
    tmp_path, capsys, monkeypatch
) -> None:
    _install_fake_preview(monkeypatch)
    out_dir = tmp_path / "delivery"
    out_dir.mkdir()
    old_files = {
        "deck.pptx": "OLD-DECK",
        "brief.json": "OLD-BRIEF",
        "evidence.json": "OLD-EVIDENCE",
        "report.json": "OLD-REPORT",
    }
    for name, text in old_files.items():
        (out_dir / name).write_text(text, encoding="utf-8")
    real_replace = os.replace

    def flaky(src_path, dst_path):
        src = Path(src_path)
        dst = Path(dst_path)
        if src.parent.name.startswith(".delivery.backup-"):
            raise OSError("restore denied")
        if (
            dst == out_dir / "report.json"
            and src.parent.name.startswith(".delivery.staging-")
        ):
            raise OSError("disk full")
        return real_replace(src_path, dst_path)

    monkeypatch.setattr(delivery_module.os, "replace", flaky)
    rc, _, err = _run_cli(
        capsys,
        ["generate", "--from", str(MD_FIXTURE), "--out", str(out_dir)],
    )
    assert rc == 2
    assert err.startswith("错误：") and "备份保留在" in err
    backups = [
        path for path in tmp_path.iterdir() if path.name.startswith(".delivery.backup-")
    ]
    assert len(backups) == 1
    backup = backups[0]
    assert backup.is_dir()
    assert str(backup) in err
    for name, text in old_files.items():
        assert (backup / name).read_text(encoding="utf-8") == text
    assert not any(
        path.name.startswith(".delivery.staging-") for path in tmp_path.iterdir()
    )


def test_generate_complete_rollback_cleans_backup_and_restores_old_files(
    tmp_path, capsys, monkeypatch
) -> None:
    _install_fake_preview(monkeypatch)
    out_dir = tmp_path / "delivery"
    out_dir.mkdir()
    old_files = {
        "deck.pptx": "OLD-DECK",
        "brief.json": "OLD-BRIEF",
        "evidence.json": "OLD-EVIDENCE",
        "report.json": "OLD-REPORT",
    }
    for name, text in old_files.items():
        (out_dir / name).write_text(text, encoding="utf-8")
    real_replace = os.replace

    def flaky(src_path, dst_path):
        src = Path(src_path)
        dst = Path(dst_path)
        if (
            dst == out_dir / "report.json"
            and src.parent.name.startswith(".delivery.staging-")
        ):
            raise OSError("disk full")
        return real_replace(src_path, dst_path)

    monkeypatch.setattr(delivery_module.os, "replace", flaky)
    rc, _, err = _run_cli(
        capsys,
        ["generate", "--from", str(MD_FIXTURE), "--out", str(out_dir)],
    )
    assert rc == 2
    assert err.startswith("错误：") and "提交失败" in err
    for name, text in old_files.items():
        assert (out_dir / name).read_text(encoding="utf-8") == text
    assert not any(path.name.startswith(".") for path in tmp_path.iterdir())


def test_generate_success_replaces_existing_and_cleans_backup_dirs(
    tmp_path, capsys, monkeypatch
) -> None:
    _install_fake_preview(monkeypatch)
    out_dir = tmp_path / "delivery"
    out_dir.mkdir()
    (out_dir / "deck.pptx").write_text("OLD-DECK", encoding="utf-8")
    (out_dir / "report.json").write_text("OLD-REPORT", encoding="utf-8")
    rc, _, err = _run_cli(
        capsys, ["generate", "--from", str(MD_FIXTURE), "--out", str(out_dir)]
    )
    assert rc == 0, err
    assert (out_dir / "deck.pptx").read_bytes() != b"OLD-DECK"
    assert (out_dir / "report.json").read_bytes() != b"OLD-REPORT"
    assert not any(path.name.startswith(".") for path in tmp_path.iterdir())


def test_content_page_null_skeleton_defaults_to_track_and_renders(tmp_path) -> None:
    from dataclasses import replace

    from pptforge.engine.renderer import Renderer
    from pptforge.generate.pages import _design_content_page

    doc = ingest_document(MD_FIXTURE)
    _, report = ingest_and_plan(MD_FIXTURE)
    assert report.brief is not None
    page_no, plan = next(
        (idx, item)
        for idx, item in enumerate(report.brief.pages, start=1)
        if item.page_role == "content"
    )
    entry_pages = {
        entry.claim: entry.page for entry in report.provenance.entries
    }
    cards = [card for card in report.cards if entry_pages.get(card.claim) == page_no]
    assert cards
    null_plan = replace(plan, skeleton=None)
    page = _design_content_page(
        null_plan,
        cards,
        doc,
        deck_title=report.brief.title,
        page_no=page_no,
        protected_terms=(),
    )
    assert page.skeleton == "track"
    assert page.validate() == []
    deck = Deck(title=report.brief.title, pages=[page])
    assert deck.validate() == []
    output = Renderer().save(deck, tmp_path / "track-default.pptx")
    assert output.exists() and output.stat().st_size > 0

    explicit = _design_content_page(
        plan,
        cards,
        doc,
        deck_title=report.brief.title,
        page_no=page_no,
        protected_terms=(),
    )
    assert explicit.skeleton == plan.skeleton
    assert explicit.validate() == []


def test_generate_help_and_behavior_document_strict_source_ancestor_rule(
    tmp_path, capsys, monkeypatch
) -> None:
    rc, out, err = _run_cli(capsys, ["generate", "--help"])
    assert rc == 0 and err == ""
    assert "祖先目录" in out
    assert "包含源文档" in out

    _install_fake_preview(monkeypatch)
    monkeypatch.chdir(tmp_path)
    source = _mini_doc(tmp_path / "report.md")
    before = source.read_bytes()
    rc2, _, err2 = _run_cli(
        capsys,
        ["generate", "--from", "report.md", "--out", "."],
    )
    assert rc2 == 2
    assert err2.startswith("错误：") and "祖先目录" in err2
    assert source.read_bytes() == before
    assert sorted(path.name for path in tmp_path.iterdir()) == ["report.md"]
