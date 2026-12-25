"""GEN-005 live 端点评测入口回归测试（确定性/离线：不访问网络、不使用真实凭据）。"""

from __future__ import annotations

import hashlib
import importlib.util
import json
import py_compile
import re
import subprocess
import sys
from pathlib import Path
from typing import Any

import pytest
from PIL import Image, ImageDraw

from pptforge.generate import delivery as delivery_module
from pptforge.io.ingest import DocumentContent, Paragraph, Section
from pptforge.roles.llm import ReplayBackend, extract_json
from pptforge.roles.planning import PlanningBackendError, build_deck_brief, plan_document

ROOT = Path(__file__).resolve().parents[1]
EVAL_SCRIPT = ROOT / "examples" / "product" / "live_eval" / "run_live_eval.py"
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


def _install_stub_openai(
    mod,
    monkeypatch,
    director: str,
    researcher: str,
    *,
    error: str | None = None,
) -> None:
    class _StubOpenAICompatibleBackend:
        def __init__(self, **kwargs) -> None:
            self._kwargs = kwargs

        def complete(self, prompt: str) -> str:
            if error is not None:
                raise RuntimeError(error)
            if "Director（导演）" in prompt:
                return director
            if "Researcher（研究专家）" in prompt:
                return researcher
            return ""

    monkeypatch.setattr(mod, "OpenAICompatibleBackend", _StubOpenAICompatibleBackend)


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

    credential_url = (
        "https://proxyuser:p%40ssw0rd@proxy.example:8080/v1?token=query-secret-123"
    )
    redacted_url = mod.redact_secrets(credential_url, [])
    assert "proxyuser" not in redacted_url
    assert "p%40ssw0rd" not in redacted_url
    assert "query-secret-123" not in redacted_url
    assert "[REDACTED]@proxy.example:8080" in redacted_url
    token_only = mod.redact_secrets("https://tokenonly@host.example/v1", [])
    assert token_only == "https://[REDACTED]@host.example/v1"
    assert mod.sanitize_endpoint(credential_url) == "https://proxy.example:8080/v1"
    assert mod.sanitize_endpoint("https://user:pass@host:abc/v1?api_key=leak") == (
        "https://host/v1"
    )
    assert mod.sanitize_endpoint("https://[::1/v1") == "[REDACTED]"
    assert (
        mod.sanitize_endpoint(
            "https://user:pass@[2001:db8::1]:8443/v1?token=ipv6-query-secret"
        )
        == "https://[2001:db8::1]:8443/v1"
    )
    assert mod.sanitize_endpoint("http://[::1]/v1") == "http://[::1]/v1"
    assert mod.sanitize_endpoint("https://[::1]:abc/v1?key=leak") == "https://[::1]/v1"
    assert mod.sanitize_endpoint("https://[fe80::1%25eth0]:9443/v1") == (
        "https://[fe80::1%25eth0]:9443/v1"
    )

    query_url = (
        "https://api.example.invalid/v1?Key=query-key-secret&TOKEN=query-token-secret"
        "&client_secret=query-client-secret&SessionId=query-session-secret"
        "&page=2&debug=true"
    )
    redacted_query = mod.redact_secrets(query_url, [])
    for hidden in (
        "query-key-secret",
        "query-token-secret",
        "query-client-secret",
        "query-session-secret",
    ):
        assert hidden not in redacted_query
        assert hidden not in mod.sanitize_text(f"curl '{query_url}'", [])
        assert hidden not in mod.sanitize_error(RuntimeError(f"GET {query_url}"), [])
    assert "page=2" in redacted_query
    assert "debug=true" in redacted_query
    command = mod._sanitized_command(
        __import__("argparse").Namespace(
            source=[query_url],
            markdown_out=None,
            max_attempts=mod.DEFAULT_MAX_ATTEMPTS,
            no_generate=False,
            diagnostic_constrain_skeletons=False,
        ),
        (),
    )
    for hidden in (
        "query-key-secret",
        "query-token-secret",
        "query-client-secret",
        "query-session-secret",
    ):
        assert hidden not in command
    assert "[REDACTED]" in command

    error = mod.sanitize_error(
        RuntimeError(f"boom {secret} {credential_url}"), [secret], limit=200
    )
    assert secret not in error
    assert "proxyuser" not in error
    assert "p%40ssw0rd" not in error
    assert "query-secret-123" not in error
    assert len(mod.sanitize_error(RuntimeError(f"boom {secret}"), [secret], limit=32)) <= 32
    payload = mod.sanitize_payload({"nested": [f"token={secret}"], "count": 2}, [secret])
    assert secret not in json.dumps(payload, ensure_ascii=False)
    assert payload["count"] == 2


def test_auth_header_redaction_covers_schemes_and_formats() -> None:
    mod = _load_eval_module()
    cases = [
        ("Authorization: Basic dXNlcjpwYXNz", ["Basic", "dXNlcjpwYXNz"]),
        (
            'Authorization: Digest username="u", realm="r", response="deadbeef"',
            ["Digest", "username=\"u\"", "deadbeef"],
        ),
        ("Authorization: Token token-one token-two", ["Token", "token-one", "token-two"]),
        ("authorization=CustomScheme opaque-one opaque-two", ["opaque-one", "opaque-two"]),
        (
            "Proxy-Authorization: Basic proxy-basic-token",
            ["Basic", "proxy-basic-token"],
        ),
        ("X-Api-Key: x-api-key-secret-token", ["x-api-key-secret-token"]),
        ('x-auth-token: "quoted-auth-token"', ["quoted-auth-token"]),
        (
            '{"Authorization": "Bearer json-bearer-token", "X-Other": "visible"}',
            ["json-bearer-token"],
        ),
        (
            "{'Authorization': 'Basic single-quote-token', 'X-Other': 'visible'}",
            ["single-quote-token"],
        ),
        (
            "aUtHoRiZaTiOn: cuStOm multi-token-value tail-token",
            ["multi-token-value", "tail-token"],
        ),
        (
            "Authorization: Bearer line-token\nnext=visible",
            ["line-token"],
        ),
        ("Authorization: Bearer end-token", ["end-token"]),
    ]
    for raw, forbidden in cases:
        redacted = mod.redact_secrets(raw, [])
        assert "[REDACTED]" in redacted
        for value in forbidden:
            assert value not in redacted
        if "visible" in raw:
            assert "visible" in redacted
        if raw.startswith("{") or raw.startswith("{'"):
            assert '"X-Other": "visible"' in redacted or "'X-Other': 'visible'" in redacted
    assert mod.redact_secrets('"Authorization": "Bearer x"', []) == (
        '"Authorization": "[REDACTED]"'
    )
    assert mod.redact_secrets("Proxy-Authorization: Basic x", []) == (
        "Proxy-Authorization: [REDACTED]"
    )
    assert mod.redact_secrets("X-Api-Key: x", []) == "X-Api-Key: [REDACTED]"
    nested_error = mod.sanitize_error(
        RuntimeError(
            "headers={'Authorization': 'Basic repr-secret', "
            '"Proxy-Authorization": "Basic proxy-secret"}'
        ),
        [],
    )
    assert "repr-secret" not in nested_error
    assert "proxy-secret" not in nested_error
    nested_payload = mod.sanitize_payload(
        {"headers": {"Authorization": "Basic payload-secret"}}, []
    )
    assert "payload-secret" not in json.dumps(nested_payload)


def test_credential_metadata_reflects_actual_env(tmp_path, monkeypatch) -> None:
    mod = _load_eval_module()
    for name in mod.REQUIRED_ENV:
        monkeypatch.delenv(name, raising=False)
    missing = mod._credential_metadata({})
    assert missing["configured"] is False
    assert missing["api_key_present"] is False
    assert all(value is False for value in missing["env_present"].values())
    partial = mod._credential_metadata(
        {
            "PPTFORGE_LLM_BASE_URL": "https://api.example.invalid/v1",
            "PPTFORGE_LLM_API_KEY": "sk-partial-secret-123456",
        }
    )
    assert partial["configured"] is False
    assert partial["api_key_present"] is True
    assert partial["env_present"]["PPTFORGE_LLM_MODEL"] is False
    assert "sk-partial-secret-123456" not in json.dumps(partial)
    full_env = {
        "PPTFORGE_LLM_BASE_URL": "https://api.example.invalid/v1",
        "PPTFORGE_LLM_API_KEY": "sk-full-secret-123456",
        "PPTFORGE_LLM_MODEL": "fake-model",
    }
    full = mod._credential_metadata(full_env)
    assert full["configured"] is True
    assert full["api_key_present"] is True
    assert "sk-full-secret-123456" not in json.dumps(full)

    _director, researcher, director_text = _md_replay_payloads()
    research_text = json.dumps(researcher, ensure_ascii=False)

    def replay_factory() -> ReplayBackend:
        return ReplayBackend(
            {"Director（导演）": director_text, "Researcher（研究专家）": research_text}
        )

    for name, value in full_env.items():
        monkeypatch.setenv(name, value)
    configured = mod.run_eval(
        sources=[MD_FIXTURE],
        out_root=tmp_path / "configured",
        backend_factory=replay_factory,
        secrets=("sk-full-secret-123456",),
        max_attempts=1,
        run_generate=False,
        endpoint=full_env["PPTFORGE_LLM_BASE_URL"],
        model=full_env["PPTFORGE_LLM_MODEL"],
    )
    assert configured["credentials"]["configured"] is True
    assert configured["credentials"]["api_key_present"] is True
    assert all(configured["credentials"]["env_present"].values())
    assert "sk-full-secret-123456" not in json.dumps(configured)
    for name in mod.REQUIRED_ENV:
        monkeypatch.delenv(name, raising=False)
    offline = mod.run_eval(
        sources=[MD_FIXTURE],
        out_root=tmp_path / "offline",
        backend_factory=replay_factory,
        secrets=("sk-offline-secret-123456",),
        max_attempts=1,
        run_generate=False,
        endpoint="",
        model="",
    )
    assert offline["credentials"]["configured"] is False
    assert offline["credentials"]["api_key_present"] is False
    assert all(value is False for value in offline["credentials"]["env_present"].values())
    assert "sk-offline-secret-123456" not in json.dumps(offline)


def test_command_source_paths_are_sanitized(tmp_path, monkeypatch, capsys) -> None:
    mod = _load_eval_module()
    _director, researcher, director_text = _md_replay_payloads()
    research_text = json.dumps(researcher, ensure_ascii=False)
    _install_stub_openai(mod, monkeypatch, director_text, research_text)
    monkeypatch.setenv("PPTFORGE_LLM_BASE_URL", "https://api.example.invalid/v1")
    monkeypatch.setenv("PPTFORGE_LLM_API_KEY", "sk-command-secret-123456")
    monkeypatch.setenv("PPTFORGE_LLM_MODEL", "fake-model")
    source = tmp_path / "internal-user-dir" / "nested" / "doc.md"
    source.parent.mkdir(parents=True)
    source.write_bytes(MD_FIXTURE.read_bytes())
    out_dir = tmp_path / "command-out"
    rc = mod.main(["--source", str(source), "--out-dir", str(out_dir), "--no-generate"])
    captured = capsys.readouterr()
    assert rc == 0
    summary_text = (out_dir / "summary.json").read_text(encoding="utf-8")
    summary = mod.parse_eval_summary(summary_text)
    assert summary["status"] == "plan_only_completed"
    assert summary["credentials"]["configured"] is True
    assert "--source doc.md" in summary["command"]
    assert summary["results"][0]["source"]["path"] == "doc.md"
    markdown = (out_dir / "report.md").read_text(encoding="utf-8")
    leaked_paths = (
        str(source),
        str(source.parent),
        str(tmp_path / "internal-user-dir"),
        "internal-user-dir",
    )
    for leaked in (*leaked_paths, "sk-command-secret-123456"):
        assert leaked not in summary_text
        assert leaked not in markdown
    for leaked in leaked_paths:
        assert leaked not in captured.out
        assert leaked not in captured.err
    assert "sk-command-secret-123456" not in captured.out
    assert "sk-command-secret-123456" not in captured.err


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


def test_committed_eval_and_example_text_are_redacted() -> None:
    candidates = [
        ROOT / "docs" / "reviews" / "live-eval-README.md",
        ROOT / "docs" / "reviews" / "live-eval-2026-12-25.md",
        ROOT / "examples" / "product" / "live_eval" / "run_live_eval.py",
        ROOT / "examples" / "product" / "generate_fixtures.py",
        *sorted((ROOT / "examples" / "product" / "source_docs").glob("*.md")),
        *sorted((ROOT / "examples" / "product" / "source_docs").glob("*.txt")),
    ]
    for path in candidates:
        assert path.is_file(), path
        text = path.read_text(encoding="utf-8")
        assert "/home/" not in text
        assert re.search(r"(?<![A-Za-z0-9])/(?:home|Users|root|etc|opt|var)/", text) is None
        numeric_ids = [
            value
            for match in re.finditer(r"\b\d{8,}\b", text)
            if (value := match.group(0)) and re.fullmatch(r"20\d{6}", value) is None
            and len(set(value)) > 1
        ]
        assert numeric_ids == []
        assert re.search(r"sk-[A-Za-z0-9._-]{8,}", text) is None
        assert re.search(r"(?i)authorization\s*:\s*bearer\s+\S+", text) is None
        assert "PPTFORGE_LLM_API_KEY=" not in text
        assert re.search(r"://[A-Za-z0-9._~%!$&'()*+,;=-]+:[^\s/@]+@", text) is None
        assert re.search(r"://[A-Za-z0-9._~%!$&'()*+,;=-]+@", text) is None
    readme = (ROOT / "docs" / "reviews" / "live-eval-README.md").read_text(encoding="utf-8")
    assert "run_live_eval.py" in readme
    assert "blocked_external" in readme


def test_offline_eval_summary_report_and_parsing(tmp_path, monkeypatch) -> None:
    mod = _load_eval_module()
    for name in mod.REQUIRED_ENV:
        monkeypatch.delenv(name, raising=False)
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
        command="python examples/product/live_eval/run_live_eval.py --out-dir <eval-out>",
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
    assert summary["exit_code"] == 0
    assert summary["credentials"]["configured"] is False
    assert summary["credentials"]["api_key_present"] is False
    assert all(value is False for value in summary["credentials"]["env_present"].values())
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
    sha8 = hashlib.sha256(MD_FIXTURE.read_bytes()).hexdigest()[:8]
    delivery_dir = out_root / f"01-ai_ops_market_report-{sha8}-delivery"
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

def test_plan_only_status_print_and_failure_counting(tmp_path, monkeypatch, capsys) -> None:
    mod = _load_eval_module()
    _director, researcher, director_text = _md_replay_payloads()
    research_text = json.dumps(researcher, ensure_ascii=False)
    _install_stub_openai(mod, monkeypatch, director_text, research_text)
    monkeypatch.setenv("PPTFORGE_LLM_BASE_URL", "https://api.example.invalid/v1")
    monkeypatch.setenv("PPTFORGE_LLM_API_KEY", "sk-plan-only-secret-123456")
    monkeypatch.setenv("PPTFORGE_LLM_MODEL", "fake-model")
    out_dir = tmp_path / "plan-only"
    rc = mod.main(["--source", str(MD_FIXTURE), "--out-dir", str(out_dir), "--no-generate"])
    captured = capsys.readouterr()
    assert rc == 0
    assert "status=plan_only_completed" in captured.out
    assert "generate=skipped (plan-only)" in captured.out
    assert "generate=0/" not in captured.out
    summary_text = (out_dir / "summary.json").read_text(encoding="utf-8")
    summary = mod.parse_eval_summary(summary_text)
    assert summary["status"] == "plan_only_completed"
    assert summary["exit_code"] == 0
    assert summary["aggregate"]["plan_passed"] == 1
    assert summary["aggregate"]["generate_skipped"] == 1
    assert summary["results"][0]["generate"]["status"] == "skipped"
    assert summary["credentials"]["configured"] is True
    assert summary["credentials"]["api_key_present"] is True
    assert all(summary["credentials"]["env_present"].values())
    assert "sk-plan-only-secret-123456" not in summary_text
    markdown = (out_dir / "report.md").read_text(encoding="utf-8")
    assert "plan-only" in markdown
    assert "n/a（plan-only" in markdown
    assert "generate 错误" not in markdown
    assert "generate失败" not in markdown
    assert "sk-plan-only-secret-123456" not in markdown

    bad = mod.run_eval(
        sources=[MD_FIXTURE],
        out_root=tmp_path / "plan-only-failed",
        backend_factory=lambda: _ScriptedBackend(["not-json", "not-json"]),
        max_attempts=2,
        run_generate=False,
        endpoint="https://api.example.invalid/v1",
        model="fake-model",
    )
    assert bad["status"] == "plan_only_completed_with_failures"
    assert bad["exit_code"] == 1
    assert bad["aggregate"]["plan_passed"] == 0
    assert bad["aggregate"]["generate_skipped"] == 1
    line = mod.format_completion_line(bad)
    assert "status=plan_only_completed_with_failures" in line
    assert "generate=skipped (plan-only)" in line
    assert "generate=0/" not in line


def test_malformed_endpoint_port_writes_sanitized_summary(
    tmp_path, monkeypatch, capsys
) -> None:
    mod = _load_eval_module()
    _director, researcher, director_text = _md_replay_payloads()
    research_text = json.dumps(researcher, ensure_ascii=False)
    _install_stub_openai(mod, monkeypatch, director_text, research_text)
    monkeypatch.setenv(
        "PPTFORGE_LLM_BASE_URL",
        "https://proxyuser:p%40ssw0rd@proxy.example:abc/v1?token=leak-me",
    )
    monkeypatch.setenv("PPTFORGE_LLM_API_KEY", "sk-endpoint-secret-123456")
    monkeypatch.setenv("PPTFORGE_LLM_MODEL", "fake-model")
    out_dir = tmp_path / "malformed-endpoint"
    rc = mod.main(["--source", str(MD_FIXTURE), "--out-dir", str(out_dir), "--no-generate"])
    captured = capsys.readouterr()
    assert rc == 0
    summary_text = (out_dir / "summary.json").read_text(encoding="utf-8")
    summary = mod.parse_eval_summary(summary_text)
    assert summary["endpoint"] == "https://proxy.example/v1"
    assert summary["status"] == "plan_only_completed"
    for leaked in ("proxyuser", "p%40ssw0rd", "leak-me", "sk-endpoint-secret-123456"):
        assert leaked not in summary_text
        assert leaked not in captured.out
        assert leaked not in captured.err
    markdown = (out_dir / "report.md").read_text(encoding="utf-8")
    assert "https://proxy.example/v1" in markdown
    for leaked in ("proxyuser", "p%40ssw0rd", "leak-me", "sk-endpoint-secret-123456"):
        assert leaked not in markdown


def test_credentialed_url_in_backend_error_not_persisted(
    tmp_path, monkeypatch, capsys
) -> None:
    mod = _load_eval_module()
    _director, researcher, _director_text = _md_replay_payloads()
    _ = researcher
    leaked_url = (
        "upstream failed https://proxyuser:p%40ssw0rd@proxy.example:8080/v1"
        "?Key=query-key-secret&TOKEN=token-secret-123&secret=query-secret-123&page=2"
    )
    _install_stub_openai(mod, monkeypatch, "", "", error=leaked_url)
    monkeypatch.setenv("PPTFORGE_LLM_BASE_URL", "https://api.example.invalid/v1")
    monkeypatch.setenv("PPTFORGE_LLM_API_KEY", "sk-error-secret-123456")
    monkeypatch.setenv("PPTFORGE_LLM_MODEL", "fake-model")
    out_dir = tmp_path / "credential-error"
    rc = mod.main(
        [
            "--source",
            str(MD_FIXTURE),
            "--out-dir",
            str(out_dir),
            "--no-generate",
            "--max-attempts",
            "1",
        ]
    )
    captured = capsys.readouterr()
    assert rc == mod.BLOCKED_EXIT_CODE
    summary_text = (out_dir / "summary.json").read_text(encoding="utf-8")
    summary = mod.parse_eval_summary(summary_text)
    assert summary["status"] == "blocked_external"
    assert "[REDACTED]" in summary_text
    result = summary["results"][0]
    assert result["plan"]["status"] == "failed"
    call = result["plan"]["calls"]["by_stage"]["director"]["call_details"][0]
    assert call["transport_error"]
    combined = summary_text + captured.out + captured.err
    for leaked in (
        "sk-error-secret-123456",
        "proxyuser",
        "p%40ssw0rd",
        "token-secret-123",
        "query-key-secret",
        "query-secret-123",
    ):
        assert leaked not in combined
    assert summary["exit_code"] == 3


def test_same_stem_inputs_keep_distinct_delivery_dirs(tmp_path, monkeypatch) -> None:
    mod = _load_eval_module()
    _install_fake_preview(monkeypatch)
    _director, researcher, director_text = _md_replay_payloads()
    research_text = json.dumps(researcher, ensure_ascii=False)
    sources = []
    for folder in ("left", "right"):
        path = tmp_path / folder / "same.md"
        path.parent.mkdir(parents=True)
        path.write_bytes(MD_FIXTURE.read_bytes())
        sources.append(path)
    out_root = tmp_path / "collision-out"
    summary = mod.run_eval(
        sources=sources,
        out_root=out_root,
        backend_factory=lambda: ReplayBackend(
            {
                "Director（导演）": director_text,
                "Researcher（研究专家）": research_text,
            }
        ),
        max_attempts=1,
        run_generate=True,
        endpoint="https://api.example.invalid/v1",
        model="fake-model",
    )
    assert summary["status"] == "completed"
    assert len(summary["results"]) == 2
    assert all(item["generate"]["status"] == "passed" for item in summary["results"])
    assert all(item["generate"]["rc"] == 0 for item in summary["results"])
    sha8 = hashlib.sha256(MD_FIXTURE.read_bytes()).hexdigest()[:8]
    expected = [
        out_root / f"01-same-{sha8}-delivery",
        out_root / f"02-same-{sha8}-delivery",
    ]
    for directory in expected:
        assert (directory / "deck.pptx").is_file()
        assert (directory / "report.json").is_file()
    dirs = sorted(path.name for path in out_root.iterdir() if path.is_dir())
    assert dirs == [directory.name for directory in expected]

def test_failure_exit_code_and_summary_semantics(
    tmp_path, monkeypatch, capsys
) -> None:
    mod = _load_eval_module()

    class _InvalidJsonBackend:
        def __init__(self, **kwargs) -> None:
            self._kwargs = kwargs

        def complete(self, prompt: str) -> str:
            return "not-json"

    monkeypatch.setattr(mod, "OpenAICompatibleBackend", _InvalidJsonBackend)
    monkeypatch.setenv("PPTFORGE_LLM_BASE_URL", "https://api.example.invalid/v1")
    monkeypatch.setenv("PPTFORGE_LLM_API_KEY", "sk-failure-secret-123456")
    monkeypatch.setenv("PPTFORGE_LLM_MODEL", "fake-model")
    out_dir = tmp_path / "failure-exit"
    rc = mod.main(
        [
            "--source",
            str(MD_FIXTURE),
            "--out-dir",
            str(out_dir),
            "--no-generate",
            "--max-attempts",
            "1",
        ]
    )
    captured = capsys.readouterr()
    assert rc == mod.EVAL_FAILURE_EXIT_CODE == 1
    summary_text = (out_dir / "summary.json").read_text(encoding="utf-8")
    summary = mod.parse_eval_summary(summary_text)
    assert summary["status"] == "plan_only_completed_with_failures"
    assert summary["exit_code"] == 1
    assert summary["results"][0]["plan"]["status"] == "failed"
    assert summary["results"][0]["generate"]["status"] == "skipped"
    assert "status=plan_only_completed_with_failures" in captured.out
    assert "exit_code=1" in captured.out
    assert "sk-failure-secret-123456" not in summary_text
    markdown = (out_dir / "report.md").read_text(encoding="utf-8")
    assert "退出码：`1`" in markdown
    assert "sk-failure-secret-123456" not in markdown
    expected = {
        "completed": 0,
        "plan_only_completed": 0,
        "completed_with_failures": 1,
        "plan_only_completed_with_failures": 1,
        "blocked_external": 3,
        "unknown": 2,
    }
    for status, code in expected.items():
        assert mod.exit_code_for_status(status) == code


def test_eval_script_passes_ruff() -> None:
    assert EVAL_SCRIPT.is_file()
    source = EVAL_SCRIPT.read_text(encoding="utf-8")
    assert source.strip()
    assert "\t" not in source
    if importlib.util.find_spec("ruff") is not None:
        proc = subprocess.run(
            [sys.executable, "-m", "ruff", "check", str(EVAL_SCRIPT)],
            capture_output=True,
            text=True,
            check=False,
        )
        assert proc.returncode == 0, proc.stdout + proc.stderr
    else:
        py_compile.compile(str(EVAL_SCRIPT), doraise=True)
        compile(source, str(EVAL_SCRIPT), "exec")
