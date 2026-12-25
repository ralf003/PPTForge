"""GEN-005 live 端点评测入口回归测试（确定性/离线：不访问网络、不使用真实凭据）。"""

from __future__ import annotations

import importlib.util
import json
import re
import sys
from pathlib import Path
from typing import Any

import pytest
from PIL import Image, ImageDraw

from pptforge.generate import delivery as delivery_module
from pptforge.io.ingest import DocumentContent, Paragraph, Section
from pptforge.roles.llm import extract_json
from pptforge.roles.planning import PlanningBackendError, build_deck_brief, plan_document

ROOT = Path(__file__).resolve().parents[1]
EVAL_SCRIPT = ROOT / "docs" / "evals" / "run_live_eval.py"
MD_FIXTURE = ROOT / "examples" / "product" / "source_docs" / "ai_ops_market_report.md"


def _load_eval_module():
    spec = importlib.util.spec_from_file_location("gen005_run_live_eval", EVAL_SCRIPT)
    assert spec is not None and spec.loader is not None
    module = importlib.util.module_from_spec(spec)
    sys.modules[spec.name] = module
    spec.loader.exec_module(module)
    return module


def _doc() -> DocumentContent:
    return DocumentContent(
        format="md",
        source_path="replay.md",
        sha256="a" * 64,
        sections=[
            Section(title="制造升级", level=1, locator="line:1"),
            Section(
                title="一、目标",
                level=2,
                locator="line:3",
                paragraphs=[
                    Paragraph(text="OEE 从 72% 提升至 81% 以上，详见 [1]。", locator="line:5")
                ],
            ),
            Section(
                title="二、风险",
                level=2,
                locator="line:7",
                paragraphs=[
                    Paragraph(text="数据口径仍待审计，预计投入约 120 万元。", locator="line:9")
                ],
            ),
        ],
    )


def _brief_payload() -> dict[str, Any]:
    return {
        "title": "制造升级",
        "audience": "管理层",
        "thesis": "OEE 从 72% 提升至 81% 以上是升级主线",
        "pages": [
            {
                "topic": "封面",
                "claim": "制造升级核心概览",
                "page_role": "cover",
                "skeleton": None,
                "principles": ["判断优先"],
                "source_refs": ["section#1@line:1"],
                "note": "标题来自素材",
            },
            {
                "topic": "一、目标",
                "claim": "OEE 从 72% 提升至 81% 以上",
                "page_role": "content",
                "skeleton": "stat",
                "principles": ["指标优先"],
                "source_refs": ["paragraph#2.1@line:5"],
                "note": "来源 paragraph#2.1@line:5",
            },
            {
                "topic": "二、风险",
                "claim": "数据口径仍待审计",
                "page_role": "content",
                "skeleton": "track",
                "principles": [],
                "source_refs": ["paragraph#3.1@line:9"],
                "note": "来源 paragraph#3.1@line:9，存在缺口",
            },
            {
                "topic": "总结",
                "claim": "目标与风险需并行管理",
                "page_role": "summary",
                "skeleton": None,
                "principles": [],
                "source_refs": ["paragraph#2.1@line:5"],
                "note": "结论汇总",
            },
        ],
    }


def _research_payload() -> dict[str, Any]:
    return {
        "cards": [
            {
                "page": 2,
                "claim": "OEE 从 72% 提升至 81% 以上",
                "support": "提升目标明确，详见 [1]",
                "source_refs": ["paragraph#2.1@line:5"],
                "gap": None,
            },
            {
                "page": 3,
                "claim": "数据口径仍待审计",
                "support": "投入预计约 120 万元",
                "source_refs": ["paragraph#3.1@line:9"],
                "gap": "口径待审计",
            },
        ]
    }


def _md_replay_payloads() -> tuple[dict[str, Any], dict[str, Any], str]:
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
                "source_refs": ["paragraph#3.1@line:14", "paragraph#3.2@line:15"],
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
                "source_refs": ["paragraph#3.1@line:14", "paragraph#3.2@line:15"],
                "gap": None,
            },
        ]
    }
    return (
        director,
        researcher,
        json.dumps(director, ensure_ascii=False),
    )


class _ScriptedBackend:
    def __init__(self, responses: list[str]) -> None:
        self._responses = list(responses)
        self.prompts: list[str] = []

    def complete(self, prompt: str) -> str:
        self.prompts.append(prompt)
        if not self._responses:
            raise AssertionError("脚本响应已耗尽")
        return self._responses.pop(0)


class _RetryThenValidBackend:
    def __init__(self, director: str, researcher: str, partial_research: str) -> None:
        self._director = director
        self._researcher = researcher
        self._partial_research = partial_research

    def complete(self, prompt: str) -> str:
        if "Director（导演）" in prompt:
            if "尝试 1/" in prompt:
                return "not-json"
            return self._director
        if "Researcher（研究专家）" in prompt:
            if "尝试 1/" in prompt:
                return self._partial_research
            return self._researcher
        return ""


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


def _install_fake_preview(monkeypatch) -> None:
    def fake_preview(pptx, out_dir=None, *, dpi=110):
        from pptx import Presentation

        assert out_dir is not None
        out = Path(out_dir)
        out.mkdir(parents=True, exist_ok=True)
        count = len(Presentation(str(pptx)).slides)
        paths = []
        for index in range(1, count + 1):
            path = out / f"slide-{index}.png"
            _good_png(path)
            paths.append(path)
        return paths

    monkeypatch.setattr(delivery_module, "preview_pptx", fake_preview)


def test_missing_credentials_explicit_blocked_external(monkeypatch, tmp_path, capsys) -> None:
    mod = _load_eval_module()
    for name in mod.REQUIRED_ENV:
        monkeypatch.delenv(name, raising=False)
    with pytest.raises(mod.CredentialsMissingError) as excinfo:
        mod.require_credentials({})
    message = str(excinfo.value)
    assert "blocked_external" in message
    for name in mod.REQUIRED_ENV:
        assert name in message
    out_dir = tmp_path / "blocked-out"
    rc = mod.main(["--out-dir", str(out_dir)])
    captured = capsys.readouterr()
    assert rc == 3
    assert "blocked_external" in captured.err
    assert not out_dir.exists()

    partial = {
        "PPTFORGE_LLM_BASE_URL": "https://example.invalid/v1",
        "PPTFORGE_LLM_MODEL": "model-x",
    }
    with pytest.raises(mod.CredentialsMissingError, match="PPTFORGE_LLM_API_KEY"):
        mod.require_credentials(partial)

    creds = mod.require_credentials(
        {
            "PPTFORGE_LLM_BASE_URL": "https://example.invalid/v1/",
            "PPTFORGE_LLM_API_KEY": "sk-test-secret-123456",
            "PPTFORGE_LLM_MODEL": "model-x",
        }
    )
    assert "sk-test-secret-123456" not in repr(creds)
    assert "sk-test-secret-123456" not in str(creds)
    assert creds.model == "model-x"


def test_redaction_and_endpoint_sanitization() -> None:
    mod = _load_eval_module()
    secret = "sk-live-secret-abcdef123456"
    raw = f"Authorization: Bearer {secret}\napi_key={secret}\nother=sk-other-abcdef123456"
    redacted = mod.redact_secrets(raw, [secret])
    assert secret not in redacted
    assert "sk-other-abcdef123456" not in redacted
    assert "[REDACTED]" in redacted

    endpoint = mod.sanitize_endpoint(
        f"https://user:pass@api.example.com:8443/v1?api_key={secret}#frag", [secret]
    )
    assert endpoint == "https://api.example.com:8443/v1"
    assert secret not in endpoint
    assert mod.sanitize_endpoint("not a url") == "[REDACTED]"

    error = mod.sanitize_error(RuntimeError(f"boom {secret}"), [secret], limit=32)
    assert secret not in error
    assert len(error) <= 32
    payload = mod.sanitize_payload({"nested": [f"token={secret}"], "count": 2}, [secret])
    assert secret not in json.dumps(payload, ensure_ascii=False)
    assert payload["count"] == 2


def test_recording_backend_retries_and_schema_stability_offline() -> None:
    mod = _load_eval_module()
    doc = _doc()
    bad_research = json.dumps(
        {"cards": [_research_payload()["cards"][0]]}, ensure_ascii=False
    )
    scripted = _ScriptedBackend(
        [
            "not-json",
            json.dumps(_brief_payload(), ensure_ascii=False),
            bad_research,
            json.dumps(_research_payload(), ensure_ascii=False),
        ]
    )
    backend = mod.RecordingBackend(scripted, secrets=("sk-test-secret",))
    report = plan_document(doc, backend=backend, max_attempts=2)
    assert report.validate() == []
    assert report.mode == "backend"
    assert report.backend == "RecordingBackend"
    assert report.attempts == 2
    assert report.to_json(indent=2)
    assert len(scripted.prompts) == 4
    assert "<validation_error>" in scripted.prompts[1]
    assert "<validation_error>" in scripted.prompts[3]

    summary = mod.summarize_calls(backend.calls)
    assert summary["total_calls"] == 4
    assert summary["director_calls"] == 2
    assert summary["researcher_calls"] == 2
    assert summary["json_failed_calls"] == 1
    assert summary["schema_retries"] is True
    assert summary["validation_feedback_count"] == 2
    director = summary["by_stage"]["director"]
    assert director["schema_retried"] is True
    assert director["call_details"][0]["json_ok"] is False
    assert director["call_details"][1]["validation_feedback_present"] is True
    researcher = summary["by_stage"]["researcher"]
    assert researcher["call_details"][0]["json_ok"] is True
    assert researcher["call_details"][1]["validation_feedback_present"] is True
    assert "缺少第3页" in researcher["call_details"][1]["validation_feedback"]
    rendered = mod.render_markdown(
        {
            "status": "completed",
            "baseline_commit": "test",
            "started_at": "t0",
            "finished_at": "t1",
            "elapsed_ms": 1,
            "endpoint": "https://example.invalid/v1",
            "model": "fake-model",
            "aggregate": {},
            "environment": {},
            "results": [
                {
                    "name": doc.source_path,
                    "source": {"path": "replay.md", "format": "md", "sha256": "a" * 64},
                    "plan": {
                        "status": "passed",
                        "schema": {"valid": True},
                        "calls": summary,
                    },
                    "generate": {"status": "failed", "rc": 2},
                }
            ],
        }
    )
    assert "GEN-005 live LLM 端点评测报告" in rendered
    assert "fake-model" in rendered


def test_fake_backend_exhaustion_closes_without_fallback() -> None:
    mod = _load_eval_module()
    doc = _doc()
    payload = _brief_payload()
    pages = payload["pages"]
    assert isinstance(pages, list)
    bad_pages = [dict(page) for page in pages]
    bad_pages[1]["claim"] = "OEE 从 73% 提升至 81% 以上"
    bad = json.dumps({**payload, "pages": bad_pages}, ensure_ascii=False)
    scripted = _ScriptedBackend([bad, bad])
    backend = mod.RecordingBackend(scripted, secrets=("sk-test-secret",))
    with pytest.raises(PlanningBackendError, match="Director 文档规划失败") as excinfo:
        build_deck_brief(doc, backend=backend, max_attempts=2)
    assert "受保护字段" in str(excinfo.value)
    assert len(scripted.prompts) == 2
    summary = mod.summarize_calls(backend.calls)
    assert summary["director_calls"] == 2
    assert summary["by_stage"]["director"]["schema_retried"] is True
    assert summary["by_stage"]["director"]["call_details"][1][
        "validation_feedback_present"
    ] is True
    assert "受保护字段" in summary["by_stage"]["director"]["call_details"][1][
        "validation_feedback"
    ]


def test_diagnostic_constraint_only_touches_director_prompt() -> None:
    mod = _load_eval_module()

    class _CaptureBackend:
        def __init__(self) -> None:
            self.prompts: list[str] = []

        def complete(self, prompt: str) -> str:
            self.prompts.append(prompt)
            return "{}"

    inner = _CaptureBackend()
    backend = mod.ConstrainedSkeletonPromptBackend(inner)
    assert backend.complete("你是 PPTForge 的 Director（导演）") == "{}"
    assert mod.DIAGNOSTIC_SKELETON_CONSTRAINT in inner.prompts[0]
    assert backend.complete("你是 PPTForge 的 Researcher（研究专家）") == "{}"
    assert mod.DIAGNOSTIC_SKELETON_CONSTRAINT not in inner.prompts[1]
    assert (
        mod._failed_stage(
            "ValueError",
            "第3页（目标）冻结为 table 骨架，但来源引用中没有可用表格数据，拒绝静默降级",
        )
        == "page_build"
    )


def test_committed_live_eval_report_and_readme_are_redacted() -> None:
    report = (ROOT / "docs" / "evals" / "live-eval-2026-12-25.md").read_text(
        encoding="utf-8"
    )
    readme = (ROOT / "docs" / "evals" / "README.md").read_text(encoding="utf-8")
    for marker in (
        "e9f2abff9af5c573c0b64378725a3beaab3f98ba",
        "https://api.deepseek.com/v1",
        "deepseek-flash",
        "ai_ops_market_report.md",
        "manufacturing_upgrade_brief.txt",
        "quarterly_review_2026Q3.docx",
        "data_governance_policy_note.pdf",
        "completed_with_failures",
        "blocked_external",
    ):
        assert marker in report
    for marker in ("run_live_eval.py", "blocked_external", "SSL_CERT_FILE"):
        assert marker in readme
    combined = report + "\n" + readme
    assert re.search(r"sk-[A-Za-z0-9._-]{8,}", combined) is None
    assert re.search(r"(?i)authorization\s*:\s*bearer\s+\S+", combined) is None
    assert "PPTFORGE_LLM_API_KEY=" not in combined


def test_offline_eval_summary_report_and_parsing(tmp_path, monkeypatch) -> None:
    mod = _load_eval_module()
    _install_fake_preview(monkeypatch)
    _director, researcher, director_text = _md_replay_payloads()
    research_text = json.dumps(researcher, ensure_ascii=False)
    partial_research = json.dumps({"cards": [researcher["cards"][0]]}, ensure_ascii=False)
    secret = "sk-offline-secret-abcdef123456"
    out_root = tmp_path / "eval-out"

    summary = mod.run_eval(
        sources=[MD_FIXTURE],
        out_root=out_root,
        backend_factory=lambda: _RetryThenValidBackend(
            director_text, research_text, partial_research
        ),
        secrets=(secret,),
        endpoint="https://api.example.com/v1?api_key=sk-query-secret-123456",
        model="fake-model",
        max_attempts=2,
        baseline_commit="test-base",
        command="python docs/evals/run_live_eval.py --out-dir <eval-out>",
    )
    json_text = json.dumps(summary, ensure_ascii=False, indent=2)
    assert secret not in json_text
    assert "sk-query-secret-123456" not in json_text
    assert "test-base" in json_text
    assert summary["kind"] == "gen005_live_eval"
    assert summary["status"] == "completed"
    assert summary["endpoint"] == "https://api.example.com/v1"
    assert summary["model"] == "fake-model"
    assert summary["prompt_variant"] == "production"
    result = summary["results"][0]
    assert result["source"]["path"] == "examples/product/source_docs/ai_ops_market_report.md"
    assert result["plan"]["status"] == "passed"
    assert result["plan"]["schema"]["valid"] is True
    assert result["plan"]["schema"]["json_serializable"] is True
    assert result["plan"]["attempts_reported"] == 2
    assert result["plan"]["stage_status"] == {"director": "passed", "researcher": "passed"}
    assert result["plan"]["calls"]["director_calls"] == 2
    assert result["plan"]["calls"]["researcher_calls"] == 2
    assert result["plan"]["calls"]["validation_feedback_count"] == 2
    assert result["plan"]["brief"]["pages_count"] == 4
    assert result["plan"]["brief"]["content_pages"] == 2
    assert result["plan"]["cards"]["count"] == 2
    assert result["plan"]["protected_fields"]["count"] > 0
    assert result["plan"]["provenance"]["entries_count"] >= 2
    assert result["plan"]["gaps"]["count"] >= 0
    assert result["generate"]["status"] == "passed"
    assert result["generate"]["rc"] == 0
    assert result["generate"]["plan"]["mode"] == "backend"
    assert result["generate"]["calls"]["director_calls"] == 2
    assert result["generate"]["calls"]["researcher_calls"] == 2
    assert result["generate"]["quality"]["ok"] is True
    assert result["generate"]["quality"]["static"]["status"] == "passed"
    assert result["generate"]["quality"]["ooxml"]["status"] == "passed"
    assert result["generate"]["quality"]["render"]["status"] == "passed"
    assert result["generate"]["quality"]["visual"]["status"] == "passed"
    assert result["generate"]["checks"]["all_passed"] is True
    assert result["generate"]["preview"]["files"] == [
        "slide-1.png",
        "slide-2.png",
        "slide-3.png",
        "slide-4.png",
    ]
    delivery_dir = out_root / "ai_ops_market_report-delivery"
    assert (delivery_dir / "deck.pptx").is_file()
    assert (delivery_dir / "report.json").is_file()
    assert len(list((delivery_dir / "preview").glob("slide-*.png"))) == 4

    parsed = mod.parse_eval_summary(json_text)
    assert parsed["results"][0]["generate"]["rc"] == 0
    markdown = mod.render_markdown(parsed)
    assert secret not in markdown
    assert "sk-query-secret-123456" not in markdown
    assert "ai_ops_market_report.md" in markdown
    assert "fake-model" in markdown
    assert "P2" in markdown and "content" in markdown
    assert "not-json" in markdown or "json_ok=False" in markdown
    with pytest.raises(ValueError):
        mod.parse_eval_summary("{not-json")
    with pytest.raises(ValueError):
        mod.parse_eval_summary(json.dumps({"schema_version": 2, "kind": "x"}))
    extracted = extract_json(json_text)
    assert isinstance(extracted, dict)
