"""GEN-005 live LLM 端点评测入口（显式 opt-in，默认不访问网络）。

用法（必须先显式配置 PPTFORGE_LLM_BASE_URL / PPTFORGE_LLM_API_KEY / PPTFORGE_LLM_MODEL）：

    python examples/product/live_eval/run_live_eval.py --out-dir <work-tmp>/live-eval

设计约束：
- 凭据缺失时显式输出 ``blocked_external`` 并以 rc=3 退出，不发起任何网络请求、不伪造结果；
- 只记录端点（去除 userinfo/query）、模型、耗时、调用次数、schema/重试/门禁指标；
  不落盘 API key、Authorization、原始 LLM 响应或私有素材内容；
- 评测产物只写入显式指定的 ``--out-dir``（建议放仓库外临时目录，不入库）。
"""

from __future__ import annotations

import argparse
import hashlib
import json
import os
import platform
import re
import shutil
import subprocess
import sys
import time
from collections import Counter
from collections.abc import Callable, Mapping, Sequence
from dataclasses import dataclass, field
from datetime import UTC, datetime
from pathlib import Path
from typing import Any
from urllib.parse import urlsplit

from pptforge import __version__ as pptforge_version
from pptforge.generate.delivery import generate_delivery
from pptforge.io.ingest import DocumentContent, ingest_document
from pptforge.roles.llm import LLMBackend, OpenAICompatibleBackend, extract_json
from pptforge.roles.planning import plan_document
from pptforge.roles.schemas import DeckBrief, ResearchReport

REPO_ROOT = Path(__file__).resolve().parents[3]
DEFAULT_SOURCES = (
    "examples/product/source_docs/ai_ops_market_report.md",
    "examples/product/source_docs/manufacturing_upgrade_brief.txt",
    "examples/product/source_docs/quarterly_review_2026Q3.docx",
    "examples/product/source_docs/data_governance_policy_note.pdf",
)
REQUIRED_ENV = (
    "PPTFORGE_LLM_BASE_URL",
    "PPTFORGE_LLM_API_KEY",
    "PPTFORGE_LLM_MODEL",
)
DEFAULT_MAX_ATTEMPTS = 3
DEFAULT_TIMEOUT = 60.0
DEFAULT_DPI = 110
SUMMARY_SCHEMA_VERSION = 1
SUMMARY_KIND = "gen005_live_eval"
EVAL_FAILURE_EXIT_CODE = 1
CONFIG_ERROR_EXIT_CODE = 2
BLOCKED_EXIT_CODE = 3
SUCCESS_STATUSES = frozenset({"completed", "plan_only_completed"})
FAILURE_STATUSES = frozenset(
    {"completed_with_failures", "plan_only_completed_with_failures"}
)
REDACTED = "[REDACTED]"

_BEARER_RE = re.compile(r"(?i)\bbearer\s+[A-Za-z0-9._~+/=%-]+")
_SENSITIVE_HEADER_NAME = (
    r"(?:proxy-authorization|proxy-authentication|authorization|authentication|"
    r"x-api-key|x-api-token|x-auth-token|x-access-token|x-secret-key|"
    r"x-amz-security-token|x-goog-api-key|api[-_]?key|access[-_]?token|"
    r"private[-_]?token|cookie|set-cookie)"
)
_HEADER_QUOTED_VALUE_RE = re.compile(
    rf"(?i)((?<![\w-])[\"']?{_SENSITIVE_HEADER_NAME}[\"']?[ \t]*[:=][ \t]*)"
    r"(\"(?:\\.|[^\"\\])*\"|'(?:\\.|[^'\\])*')"
)
_HEADER_UNQUOTED_VALUE_RE = re.compile(
    rf"(?i)((?<![\w-])[\"']?{_SENSITIVE_HEADER_NAME}[\"']?[ \t]*[:=][ \t]*)"
    r"(?![ \t]*[\"'])([^\r\n]+)"
)
_API_KEY_ASSIGN_RE = re.compile(
    r"(?i)((?:ppts?forge_llm_)?api[_-]?key[\"']?\s*[:=]\s*[\"']?)[^\s,;\"']+"
)
_KEY_LIKE_RE = re.compile(r"\bsk-[A-Za-z0-9._-]{8,}")
_URL_USERINFO_RE = re.compile(r"(?i)\b([a-z][a-z0-9+.-]*://)[^\s/?#]+@")
_SENSITIVE_QUERY_NAMES = (
    r"(?:api[_-]?key|apikey|x-api-key|secret[_-]?key|client[_-]?secret|"
    r"access[_-]?token|refresh[_-]?token|id[_-]?token|auth[_-]?token|"
    r"private[_-]?token|x-auth-token|subscription[_-]?key|"
    r"session[_-]?id|sessionid|key|token|secret|password|passwd|pwd|"
    r"credentials?|auth|sig|signature|session)"
)
_SENSITIVE_QUERY_RE = re.compile(
    rf"(?i)([?&;]{_SENSITIVE_QUERY_NAMES}=)[^&#;\s\"'<>]+"
)
_SENSITIVE_HEADER_KEY_RE = re.compile(rf"(?i)^{_SENSITIVE_HEADER_NAME}$")
_ATTEMPT_RE = re.compile(r"尝试\s*(\d+)\s*/\s*(\d+)")
_VALIDATION_BLOCK_RE = re.compile(
    r"<validation_error>\s*(.*?)\s*</validation_error>", flags=re.DOTALL
)


class CredentialsMissingError(RuntimeError):
    """显式配置缺失：保持 blocked_external，不发起网络请求。"""


@dataclass(frozen=True)
class Credentials:
    base_url: str
    api_key: str = field(repr=False)
    model: str

    def __repr__(self) -> str:
        return (
            f"Credentials(base_url={self.base_url!r}, api_key={REDACTED!r}, "
            f"model={self.model!r})"
        )


@dataclass
class CallRecord:
    call_index: int
    stage: str
    attempt: int | None
    max_attempts: int | None
    validation_feedback_present: bool
    validation_feedback: str
    json_ok: bool
    json_error: str
    response_chars: int | None
    elapsed_ms: int
    transport_error: str | None

    def to_dict(self) -> dict[str, Any]:
        return {
            "call": self.call_index,
            "stage": self.stage,
            "attempt": self.attempt,
            "max_attempts": self.max_attempts,
            "validation_feedback_present": self.validation_feedback_present,
            "validation_feedback": self.validation_feedback,
            "json_ok": self.json_ok,
            "json_error": self.json_error,
            "response_chars": self.response_chars,
            "elapsed_ms": self.elapsed_ms,
            "transport_error": self.transport_error,
        }


def _collapse(text: str) -> str:
    return re.sub(r"\s+", " ", text).strip()


def _clip(text: Any, limit: int) -> str:
    value = _collapse(text if isinstance(text, str) else str(text))
    if len(value) <= limit:
        return value
    if limit <= 1:
        return value[:limit]
    return value[: limit - 1] + "…"


def _redact_quoted_header(match: re.Match[str]) -> str:
    prefix = match.group(1)
    quote = match.group(2)[0]
    return f"{prefix}{quote}{REDACTED}{quote}"


def redact_secrets(text: str, secrets: Sequence[str] = ()) -> str:
    """移除显式密钥、URL userinfo、敏感头部/查询参数、Bearer/API key 形态。

    Authorization / Proxy-Authorization / X-Api-Key 等头部按完整头部值脱敏：
    支持大小写不敏感、Bearer/Basic/Digest/任意 scheme、多 token、行尾、
    JSON 双引号、repr 单引号与转义字符；不依赖单一 token 匹配。
    """
    if not isinstance(text, str):
        return ""
    out = text
    for secret in sorted((s for s in secrets if s), key=len, reverse=True):
        out = out.replace(secret, REDACTED)
    out = _URL_USERINFO_RE.sub(rf"\1{REDACTED}@", out)
    out = _SENSITIVE_QUERY_RE.sub(rf"\1{REDACTED}", out)
    out = _HEADER_QUOTED_VALUE_RE.sub(_redact_quoted_header, out)
    out = _HEADER_UNQUOTED_VALUE_RE.sub(rf"\1{REDACTED}", out)
    out = _BEARER_RE.sub(f"Bearer {REDACTED}", out)
    out = _API_KEY_ASSIGN_RE.sub(rf"\1{REDACTED}", out)
    out = _KEY_LIKE_RE.sub(REDACTED, out)
    return out


def sanitize_text(text: Any, secrets: Sequence[str] = (), *, limit: int | None = None) -> str:
    cleaned = redact_secrets(str(text), secrets)
    cleaned = _collapse(cleaned)
    if limit is not None:
        return _clip(cleaned, limit)
    return cleaned


def sanitize_error(
    exc: BaseException | str,
    secrets: Sequence[str] = (),
    *,
    limit: int = 400,
) -> str:
    if isinstance(exc, BaseException):
        message = f"{type(exc).__name__}: {exc}"
    else:
        message = str(exc)
    return sanitize_text(message, secrets, limit=limit)


def sanitize_endpoint(url: str, secrets: Sequence[str] = ()) -> str:
    """只保留 scheme://host[:port]/path，去掉 userinfo/query/fragment。

    畸形端口（如 ``host:abc``）安全降级为丢弃端口，不抛异常、不泄露 userinfo。
    """
    raw = str(url)
    try:
        parsed = urlsplit(raw)
        host = parsed.hostname or ""
        if not host:
            return REDACTED
        try:
            port = parsed.port
        except ValueError:
            port = None
        host_text = f"[{host}]" if ":" in host else host
        port_part = f":{port}" if port is not None else ""
        clean = f"{parsed.scheme}://{host_text}{port_part}{parsed.path}".rstrip("/")
        return redact_secrets(clean, secrets)
    except ValueError:
        return REDACTED


def sanitize_payload(value: Any, secrets: Sequence[str] = ()) -> Any:
    if isinstance(value, str):
        return redact_secrets(value, secrets)
    if isinstance(value, dict):
        cleaned: dict[Any, Any] = {}
        for key, item in value.items():
            safe_key = sanitize_payload(str(key), secrets)
            normalized_key = str(key).strip().strip("\"'")
            if _SENSITIVE_HEADER_KEY_RE.fullmatch(normalized_key) and item not in (
                None,
                "",
            ):
                cleaned[safe_key] = REDACTED
            else:
                cleaned[safe_key] = sanitize_payload(item, secrets)
        return cleaned
    if isinstance(value, list):
        return [sanitize_payload(item, secrets) for item in value]
    if isinstance(value, tuple):
        return [sanitize_payload(item, secrets) for item in value]
    return value


def require_credentials(env: Mapping[str, str] | None = None) -> Credentials:
    source = os.environ if env is None else env
    missing = [name for name in REQUIRED_ENV if not str(source.get(name, "")).strip()]
    if missing:
        raise CredentialsMissingError(
            "blocked_external: 缺少 LLM 凭据环境变量 " + ", ".join(missing)
        )
    return Credentials(
        base_url=str(source["PPTFORGE_LLM_BASE_URL"]).strip(),
        api_key=str(source["PPTFORGE_LLM_API_KEY"]).strip(),
        model=str(source["PPTFORGE_LLM_MODEL"]).strip(),
    )


def _credential_metadata(env: Mapping[str, str] | None = None) -> dict[str, Any]:
    """按实际运行时 env 计算凭据元数据；只记录布尔值与变量名，不记录值。"""
    source = os.environ if env is None else env
    present = {name: bool(str(source.get(name, "")).strip()) for name in REQUIRED_ENV}
    return {
        "configured": all(present.values()),
        "api_key_present": present["PPTFORGE_LLM_API_KEY"],
        "env_vars": list(REQUIRED_ENV),
        "env_present": present,
    }


def _credential_metadata_from_credentials(credentials: Credentials) -> dict[str, Any]:
    present = {
        "PPTFORGE_LLM_BASE_URL": bool(credentials.base_url.strip()),
        "PPTFORGE_LLM_API_KEY": bool(credentials.api_key.strip()),
        "PPTFORGE_LLM_MODEL": bool(credentials.model.strip()),
    }
    return {
        "configured": all(present.values()),
        "api_key_present": present["PPTFORGE_LLM_API_KEY"],
        "env_vars": list(REQUIRED_ENV),
        "env_present": present,
    }


def _prompt_stage(prompt: str) -> str:
    if "Director（导演）" in prompt:
        return "director"
    if "Researcher（研究专家）" in prompt:
        return "researcher"
    return "other"


def _prompt_attempt(prompt: str) -> tuple[int | None, int | None]:
    match = _ATTEMPT_RE.search(prompt)
    if not match:
        return None, None
    return int(match.group(1)), int(match.group(2))


def _validation_feedback(prompt: str, secrets: Sequence[str]) -> tuple[bool, str]:
    match = _VALIDATION_BLOCK_RE.search(prompt)
    if not match:
        return False, ""
    body = sanitize_text(match.group(1), secrets, limit=240)
    return True, body


class RecordingBackend:
    """透明包装 LLMBackend：只记录元数据与脱敏校验反馈，不保存原始响应/密钥。"""

    def __init__(self, inner: LLMBackend, *, secrets: Sequence[str] = ()) -> None:
        self._inner = inner
        self._secrets = tuple(secrets)
        self.calls: list[CallRecord] = []

    def complete(self, prompt: str) -> str:
        stage = _prompt_stage(prompt)
        attempt, max_attempts = _prompt_attempt(prompt)
        feedback_present, feedback = _validation_feedback(prompt, self._secrets)
        started = time.perf_counter()
        try:
            raw = self._inner.complete(prompt)
        except Exception as exc:
            elapsed_ms = int((time.perf_counter() - started) * 1000)
            self.calls.append(
                CallRecord(
                    call_index=len(self.calls) + 1,
                    stage=stage,
                    attempt=attempt,
                    max_attempts=max_attempts,
                    validation_feedback_present=feedback_present,
                    validation_feedback=feedback,
                    json_ok=False,
                    json_error="",
                    response_chars=None,
                    elapsed_ms=elapsed_ms,
                    transport_error=sanitize_error(exc, self._secrets, limit=240),
                )
            )
            raise
        elapsed_ms = int((time.perf_counter() - started) * 1000)
        json_ok = False
        json_error = ""
        response_chars: int | None = None
        if isinstance(raw, str):
            response_chars = len(raw)
            try:
                parsed = extract_json(raw)
                if isinstance(parsed, (dict, list)):
                    json_ok = True
                else:
                    json_error = "JSON 顶层不是对象或数组"
            except Exception as exc:  # noqa: BLE001 - 记录任意解析失败
                json_error = sanitize_error(exc, self._secrets, limit=160)
        else:
            json_error = f"响应不是字符串：{type(raw).__name__}"
        self.calls.append(
            CallRecord(
                call_index=len(self.calls) + 1,
                stage=stage,
                attempt=attempt,
                max_attempts=max_attempts,
                validation_feedback_present=feedback_present,
                validation_feedback=feedback,
                json_ok=json_ok,
                json_error=json_error,
                response_chars=response_chars,
                elapsed_ms=elapsed_ms,
                transport_error=None,
            )
        )
        return raw


DIAGNOSTIC_SKELETON_CONSTRAINT = (
    "\n【诊断补充约束（仅评测用，非生产提示词）】\n"
    "content 页 skeleton 只能从 track、stat、topology 中选择；"
    "仅当该页 source_refs 明确引用 table# 且素材含可用表格数据时才允许选择 table；"
    "禁止选择 hero、split、chart、flow、matrix。非 content 页 skeleton 必须为 null。\n"
)


class ConstrainedSkeletonPromptBackend:
    """诊断用包装器：仅在 Director prompt 追加文档通路可交付骨架约束。"""

    def __init__(self, inner: LLMBackend) -> None:
        self._inner = inner

    def complete(self, prompt: str) -> str:
        if "Director（导演）" in prompt:
            prompt = prompt + DIAGNOSTIC_SKELETON_CONSTRAINT
        return self._inner.complete(prompt)


def summarize_calls(calls: Sequence[CallRecord]) -> dict[str, Any]:
    by_stage: dict[str, Any] = {}
    for stage in ("director", "researcher", "other"):
        items = [call for call in calls if call.stage == stage]
        if not items:
            continue
        by_stage[stage] = {
            "calls": len(items),
            "attempts_seen": [call.attempt for call in items],
            "json_ok_calls": sum(1 for call in items if call.json_ok),
            "json_failed_calls": sum(
                1 for call in items if not call.json_ok and call.transport_error is None
            ),
            "transport_error_calls": sum(
                1 for call in items if call.transport_error is not None
            ),
            "validation_feedback_seen": sum(
                1 for call in items if call.validation_feedback_present
            ),
            "schema_retried": any(call.validation_feedback_present for call in items)
            or len(items) > 1,
            "final_json_ok": items[-1].json_ok,
            "final_transport_error": items[-1].transport_error,
            "call_details": [call.to_dict() for call in items],
        }
    return {
        "total_calls": len(calls),
        "director_calls": sum(1 for call in calls if call.stage == "director"),
        "researcher_calls": sum(1 for call in calls if call.stage == "researcher"),
        "other_calls": sum(1 for call in calls if call.stage == "other"),
        "json_ok_calls": sum(1 for call in calls if call.json_ok),
        "json_failed_calls": sum(
            1 for call in calls if not call.json_ok and call.transport_error is None
        ),
        "transport_error_calls": sum(1 for call in calls if call.transport_error is not None),
        "schema_retries": any(call.validation_feedback_present for call in calls),
        "validation_feedback_count": sum(
            1 for call in calls if call.validation_feedback_present
        ),
        "by_stage": by_stage,
    }


def _failed_stage(error_type: str, error_text: str) -> str:
    if "Director" in error_text or "Director" in error_type:
        return "director"
    if "Researcher" in error_text or "Researcher" in error_type:
        return "researcher"
    if "真实渲染" in error_text:
        return "render"
    if "视觉门" in error_text:
        return "visual_gate"
    if "静态门" in error_text:
        return "static_gate"
    if "OOXML" in error_text:
        return "ooxml_gate"
    if "评审未通过" in error_text:
        return "review"
    if any(
        token in error_text
        for token in ("骨架", "主张卡", "source_sha256", "brief", "页面生成", "无 content")
    ):
        return "page_build"
    return "unknown"


def _stage_status(
    calls_summary: dict[str, Any], *, succeeded: bool, failed_stage: str
) -> dict[str, str]:
    status: dict[str, str] = {}
    for stage in ("director", "researcher"):
        calls = calls_summary.get("by_stage", {}).get(stage, {}).get("calls", 0)
        if succeeded:
            status[stage] = "passed" if calls else "not_run"
        elif calls == 0:
            status[stage] = "not_run"
        elif stage == failed_stage:
            status[stage] = "failed"
        elif failed_stage in ("director", "researcher"):
            status[stage] = "passed"
        else:
            status[stage] = "passed" if calls else "not_run"
    return status


def summarize_brief(brief: DeckBrief, source_sha256: str) -> dict[str, Any]:
    pages = []
    for page_no, page in enumerate(brief.pages, start=1):
        pages.append(
            {
                "page": page_no,
                "role": page.page_role,
                "topic": _clip(page.topic, 80),
                "claim": _clip(page.claim, 200),
                "skeleton": page.skeleton,
                "principles_count": len(page.principles),
                "source_refs": list(page.source_refs)[:4],
                "source_refs_count": len(page.source_refs),
                "note_chars": len(page.note),
            }
        )
    return {
        "title": _clip(brief.title, 160),
        "audience": _clip(brief.audience, 80),
        "thesis": _clip(brief.thesis, 240),
        "generation_mode": brief.generation_mode,
        "source_sha256_matches": brief.source_sha256 == source_sha256,
        "pages_count": len(brief.pages),
        "content_pages": sum(1 for page in brief.pages if page.page_role == "content"),
        "skeletons": [page.skeleton for page in brief.pages],
        "warnings": [_clip(item, 200) for item in brief.warnings[:10]],
        "pages": pages,
    }


def summarize_protected_fields(report: ResearchReport) -> dict[str, Any]:
    fields = report.protected_fields
    kind_counter = Counter(item.kind for item in fields)
    not_preserved = [
        {
            "kind": item.kind,
            "text": _clip(item.text, 80),
            "occurrences": item.occurrences,
            "omitted_occurrences": item.omitted_occurrences,
        }
        for item in fields
        if not item.preserved
    ]
    items = [
        {
            "kind": item.kind,
            "text": _clip(item.text, 80),
            "occurrences": item.occurrences,
            "preserved": item.preserved,
            "omitted_occurrences": item.omitted_occurrences,
            "source_refs_count": len(item.source_refs),
        }
        for item in fields[:80]
    ]
    return {
        "count": len(fields),
        "by_kind": dict(sorted(kind_counter.items())),
        "all_preserved": all(item.preserved for item in fields),
        "not_preserved_count": len(not_preserved),
        "not_preserved": not_preserved[:10],
        "total_omitted_occurrences": sum(item.omitted_occurrences for item in fields),
        "items_truncated": len(fields) > len(items),
        "items": items,
    }


def summarize_report(report: ResearchReport, source_sha256: str) -> dict[str, Any]:
    problems = report.validate()
    provenance_problems = report.provenance.validate()
    brief = report.brief
    brief_problems = brief.validate() if brief is not None else ["brief 缺失"]
    try:
        json_text = report.to_json(indent=2)
        json_serializable = isinstance(json.loads(json_text), dict)
    except (TypeError, ValueError):
        json_serializable = False
    provenance = report.provenance
    statuses = Counter(entry.status for entry in provenance.entries)
    cards = [
        {
            "claim": _clip(card.claim, 180),
            "support": _clip(card.support, 180),
            "evidence_count": len(card.evidence),
            "gap": _clip(card.gap, 180) if card.gap else None,
            "source_refs": list(card.source_refs)[:4],
            "source_refs_count": len(card.source_refs),
        }
        for card in report.cards[:24]
    ]
    entries = [
        {
            "claim_id": entry.claim_id,
            "page": entry.page,
            "claim": _clip(entry.claim, 180),
            "status": entry.status,
            "source_refs": [ref.ref for ref in entry.source_refs][:4],
            "source_refs_count": len(entry.source_refs),
            "protected_fields_count": len(entry.protected_fields),
            "gaps_count": len(entry.gaps),
        }
        for entry in provenance.entries[:24]
    ]
    gaps = [
        {
            "claim_id": gap.claim_id,
            "claim": _clip(gap.claim, 120),
            "reason": _clip(gap.reason, 180),
        }
        for gap in report.gaps[:24]
    ]
    return {
        "mode": report.mode,
        "backend_reported": report.backend,
        "attempts_reported": report.attempts,
        "schema": {
            "valid": not problems and not brief_problems and not provenance_problems,
            "report_valid": not problems,
            "report_problems": problems[:10],
            "brief_valid": not brief_problems,
            "brief_problems": brief_problems[:10],
            "provenance_valid": not provenance_problems,
            "provenance_problems": provenance_problems[:10],
            "json_serializable": json_serializable,
        },
        "brief": summarize_brief(brief, source_sha256) if brief is not None else None,
        "cards": {
            "count": len(report.cards),
            "items": cards,
            "items_truncated": len(report.cards) > len(cards),
        },
        "provenance": {
            "schema_version": provenance.schema_version,
            "entries_count": len(provenance.entries),
            "statuses": dict(sorted(statuses.items())),
            "locator_map_count": len(provenance.locator_map()),
            "gaps_count": len(provenance.gaps),
            "protected_fields_count": len(provenance.protected_fields),
            "warnings_count": len(provenance.warnings),
            "entries": entries,
            "entries_truncated": len(provenance.entries) > len(entries),
        },
        "protected_fields": summarize_protected_fields(report),
        "gaps": {
            "count": len(report.gaps),
            "items": gaps,
            "items_truncated": len(report.gaps) > len(gaps),
        },
        "warnings": [_clip(item, 200) for item in report.warnings[:12]],
        "warnings_count": len(report.warnings),
    }


def _sha256_file(path: Path) -> str:
    digest = hashlib.sha256()
    with path.open("rb") as handle:
        for chunk in iter(lambda: handle.read(1024 * 1024), b""):
            digest.update(chunk)
    return digest.hexdigest()


def _artifact_checks(out_dir: Path, report_payload: dict[str, Any]) -> dict[str, Any]:
    checks: dict[str, Any] = {}
    brief_path = out_dir / "brief.json"
    evidence_path = out_dir / "evidence.json"
    deck_path = out_dir / "deck.pptx"
    report_path = out_dir / "report.json"
    checks["required_files_present"] = all(
        path.is_file() for path in (deck_path, brief_path, evidence_path, report_path)
    )
    checks["report_schema_version_ok"] = report_payload.get("schema_version") == 1
    checks["report_command_generate"] = report_payload.get("command") == "generate"
    checks["report_status_passed"] = report_payload.get("status") == "passed"
    brief: dict[str, Any] | None = None
    evidence: dict[str, Any] | None = None
    if brief_path.is_file():
        try:
            loaded = json.loads(brief_path.read_text(encoding="utf-8"))
            brief = loaded if isinstance(loaded, dict) else None
        except (OSError, ValueError):
            brief = None
    if evidence_path.is_file():
        try:
            loaded = json.loads(evidence_path.read_text(encoding="utf-8"))
            evidence = loaded if isinstance(loaded, dict) else None
        except (OSError, ValueError):
            evidence = None
    checks["brief_json_parsed"] = brief is not None
    checks["evidence_json_parsed"] = evidence is not None
    checks["brief_source_sha_matches"] = bool(
        brief is not None
        and brief.get("source_sha256") == report_payload.get("source", {}).get("sha256")
    )
    plan = report_payload.get("plan", {})
    checks["evidence_mode_matches_report"] = bool(
        evidence is not None and evidence.get("mode") == plan.get("mode")
    )
    checks["evidence_attempts_matches_report"] = bool(
        evidence is not None and evidence.get("attempts") == plan.get("attempts")
    )
    artifacts = report_payload.get("artifacts", {})
    artifact_hashes_ok = True
    artifact_info: dict[str, dict[str, Any]] = {}
    for key, expected_file in (
        ("deck", deck_path),
        ("brief", brief_path),
        ("evidence", evidence_path),
    ):
        info = artifacts.get(key, {})
        actual_sha = _sha256_file(expected_file) if expected_file.is_file() else None
        size = expected_file.stat().st_size if expected_file.is_file() else None
        matches = bool(actual_sha is not None and info.get("sha256") == actual_sha)
        artifact_hashes_ok = artifact_hashes_ok and matches
        artifact_info[key] = {
            "sha256": actual_sha,
            "bytes": size,
            "hash_matches_report": matches,
        }
    checks["artifact_hashes_match"] = artifact_hashes_ok
    quality = report_payload.get("quality", {})
    visual = quality.get("visual", {})
    render = quality.get("render", {})
    checks["quality_all_passed"] = bool(
        quality.get("ok") is True
        and quality.get("static", {}).get("status") == "passed"
        and quality.get("ooxml", {}).get("status") == "passed"
        and render.get("status") == "passed"
        and visual.get("status") == "passed"
    )
    checks["preview_pages_match_visual"] = bool(
        len(visual.get("pages", [])) == render.get("pages")
        and render.get("pages") == report_payload.get("plan", {}).get("pages")
    )
    checks["all_passed"] = all(checks.values())
    files = sorted(
        path.relative_to(out_dir).as_posix()
        for path in out_dir.rglob("*")
        if path.is_file()
    )
    return {
        "checks": checks,
        "artifacts": artifact_info,
        "delivery_files": files,
        "preview_files": [name for name in files if name.startswith("preview/")],
    }


def _summarize_delivery_quality(report_payload: dict[str, Any]) -> dict[str, Any]:
    quality = report_payload.get("quality", {})
    review = report_payload.get("review", {})
    findings = review.get("findings", [])
    finding_codes = Counter(
        str(item.get("code", "")) for item in findings if isinstance(item, dict)
    )
    static = quality.get("static", {})
    ooxml = quality.get("ooxml", {})
    render = quality.get("render", {})
    visual = quality.get("visual", {})
    visual_pages = [
        {
            "page": page.get("page"),
            "role": page.get("role"),
            "ink_ratio": page.get("ink_ratio"),
            "max_empty_ratio": page.get("max_empty_ratio"),
            "issues": list(page.get("issues", [])),
        }
        for page in visual.get("pages", [])
        if isinstance(page, dict)
    ]
    return {
        "plan": {
            key: report_payload.get("plan", {}).get(key)
            for key in (
                "mode",
                "backend",
                "attempts",
                "pages",
                "content_pages",
                "cards",
                "protected_fields",
                "gaps",
                "warnings",
            )
        },
        "review": {
            "ok": review.get("ok"),
            "critical_count": review.get("critical_count"),
            "warning_count": review.get("warning_count"),
            "info_count": review.get("info_count"),
            "finding_codes": dict(sorted(finding_codes.items())),
            "findings_sample": [
                {
                    "code": item.get("code"),
                    "severity": item.get("severity"),
                    "target": item.get("target"),
                    "message": _clip(item.get("message", ""), 160),
                }
                for item in findings[:6]
                if isinstance(item, dict)
            ],
        },
        "quality": {
            "ok": quality.get("ok"),
            "static": {
                "status": static.get("status"),
                "issues_count": len(static.get("issues", [])),
                "issues": [_clip(issue, 200) for issue in static.get("issues", [])[:10]],
            },
            "ooxml": {
                "status": ooxml.get("status"),
                "issues_count": len(ooxml.get("issues", [])),
                "issues": [_clip(issue, 200) for issue in ooxml.get("issues", [])[:10]],
            },
            "render": {
                "status": render.get("status"),
                "toolchain": render.get("toolchain"),
                "dpi": render.get("dpi"),
                "pages": render.get("pages"),
                "detail": _clip(render.get("detail", ""), 200),
            },
            "visual": {
                "status": visual.get("status"),
                "roles": list(visual.get("roles", [])),
                "pages": visual_pages,
                "issues_count": len(visual.get("issues", [])),
                "issues": [_clip(issue, 200) for issue in visual.get("issues", [])[:10]],
            },
            "blocking": list(quality.get("blocking", [])),
        },
        "preview": {
            "rendered": report_payload.get("preview", {}).get("rendered"),
            "files": list(report_payload.get("preview", {}).get("files", [])),
            "delivery_dir": report_payload.get("preview", {}).get("delivery_dir"),
        },
    }


def _display_source(source: Path) -> str:
    try:
        return source.resolve().relative_to(REPO_ROOT).as_posix()
    except (OSError, ValueError):
        return source.name


def _clean_output_dir(path: Path, out_root: Path) -> None:
    if path.exists():
        try:
            path.resolve().relative_to(out_root.resolve())
        except ValueError as exc:
            raise ValueError(f"拒绝清理评测输出根目录之外的路径：{path}") from exc
        shutil.rmtree(path)


def _delivery_dirname(index: int, source_path: Path, source_sha: str) -> str:
    """用输入序号 + stem + 内容 sha256 前缀确定性唯一化交付目录，避免同 stem 互删。"""
    raw_stem = re.sub(r"[^A-Za-z0-9._-]+", "_", source_path.stem).strip("._-")
    stem = (raw_stem or "doc")[:48]
    return f"{index:02d}-{stem}-{source_sha[:8]}-delivery"


def evaluate_document(
    source: str | Path,
    *,
    out_root: Path,
    backend_factory: Callable[[], LLMBackend],
    index: int = 1,
    secrets: Sequence[str] = (),
    max_attempts: int = DEFAULT_MAX_ATTEMPTS,
    dpi: int = DEFAULT_DPI,
    run_generate: bool = True,
) -> dict[str, Any]:
    source_path = Path(source)
    label = _display_source(source_path)
    source_sha = _sha256_file(source_path)
    source_bytes = source_path.stat().st_size
    document: DocumentContent | None = None
    ingest_error: str | None = None
    try:
        document = ingest_document(source_path)
    except Exception as exc:  # noqa: BLE001 - 诚实记录摄取失败
        ingest_error = sanitize_error(exc, secrets, limit=300)

    plan_started = time.perf_counter()
    plan_calls = RecordingBackend(backend_factory(), secrets=secrets)
    plan_result: dict[str, Any]
    if document is None:
        plan_result = {
            "status": "failed",
            "rc": 2,
            "elapsed_ms": 0,
            "error_type": "IngestError",
            "error": ingest_error or "摄取失败",
            "failed_stage": "ingest",
            "stage_status": {"director": "not_run", "researcher": "not_run"},
            "calls": summarize_calls(plan_calls.calls),
        }
    else:
        try:
            report = plan_document(document, backend=plan_calls, max_attempts=max_attempts)
            elapsed_ms = int((time.perf_counter() - plan_started) * 1000)
            summary = summarize_report(report, document.sha256)
            plan_result = {
                "status": "passed",
                "rc": 0,
                "elapsed_ms": elapsed_ms,
                **summary,
                "calls": summarize_calls(plan_calls.calls),
                "failed_stage": None,
                "stage_status": _stage_status(
                    summarize_calls(plan_calls.calls), succeeded=True, failed_stage=""
                ),
            }
        except Exception as exc:  # noqa: BLE001 - 诚实记录规划失败
            elapsed_ms = int((time.perf_counter() - plan_started) * 1000)
            error_text = sanitize_error(exc, secrets, limit=400)
            stage = _failed_stage(type(exc).__name__, error_text)
            calls_summary = summarize_calls(plan_calls.calls)
            plan_result = {
                "status": "failed",
                "rc": 2,
                "elapsed_ms": elapsed_ms,
                "error_type": type(exc).__name__,
                "error": error_text,
                "failed_stage": stage,
                "stage_status": _stage_status(
                    calls_summary, succeeded=False, failed_stage=stage
                ),
                "calls": calls_summary,
            }

    generate_result: dict[str, Any] = {}
    if not run_generate:
        generate_result = {
            "status": "skipped",
            "rc": None,
            "error": "--no-generate 指定，未执行端到端出片",
        }
    elif document is None:
        generate_result = {
            "status": "failed",
            "rc": 2,
            "error_type": "IngestError",
            "error": ingest_error or "摄取失败",
            "failed_stage": "ingest",
            "stage_status": {"director": "not_run", "researcher": "not_run"},
            "calls": summarize_calls([]),
            "delivery_dir_exists": False,
        }
    else:
        out_dir = out_root / _delivery_dirname(index, source_path, source_sha)
        _clean_output_dir(out_dir, out_root)
        gen_started = time.perf_counter()
        gen_calls = RecordingBackend(backend_factory(), secrets=secrets)
        try:
            result = generate_delivery(
                source_path,
                out_dir,
                backend=gen_calls,
                max_attempts=max_attempts,
                preview=True,
                dpi=dpi,
            )
            elapsed_ms = int((time.perf_counter() - gen_started) * 1000)
            report_payload = result.report
            calls_summary = summarize_calls(gen_calls.calls)
            artifact_checks = _artifact_checks(out_dir, report_payload)
            generate_result = {
                "status": "passed",
                "rc": 0,
                "elapsed_ms": elapsed_ms,
                "pages": result.page_count,
                "mode": result.mode,
                "backend_reported": result.backend,
                **artifact_checks,
                **_summarize_delivery_quality(report_payload),
                "calls": calls_summary,
                "failed_stage": None,
                "stage_status": _stage_status(
                    calls_summary, succeeded=True, failed_stage=""
                ),
            }
        except Exception as exc:  # noqa: BLE001 - 诚实记录交付失败
            elapsed_ms = int((time.perf_counter() - gen_started) * 1000)
            error_text = sanitize_error(exc, secrets, limit=400)
            stage = _failed_stage(type(exc).__name__, error_text)
            calls_summary = summarize_calls(gen_calls.calls)
            generate_result = {
                "status": "failed",
                "rc": 2,
                "elapsed_ms": elapsed_ms,
                "error_type": type(exc).__name__,
                "error": error_text,
                "failed_stage": stage,
                "stage_status": _stage_status(
                    calls_summary, succeeded=False, failed_stage=stage
                ),
                "calls": calls_summary,
                "delivery_dir_exists": out_dir.exists(),
                "delivery_files": (
                    sorted(
                        path.relative_to(out_dir).as_posix()
                        for path in out_dir.rglob("*")
                        if path.is_file()
                    )
                    if out_dir.exists()
                    else []
                ),
            }

    return {
        "name": source_path.name,
        "source": {
            "path": label,
            "format": document.format if document is not None else source_path.suffix.lstrip("."),
            "sha256": source_sha,
            "bytes": source_bytes,
        },
        "plan": plan_result,
        "generate": generate_result,
    }


def _git_head() -> str:
    try:
        proc = subprocess.run(
            ["git", "rev-parse", "HEAD"],
            cwd=REPO_ROOT,
            capture_output=True,
            text=True,
            check=False,
            timeout=10,
        )
    except (OSError, subprocess.SubprocessError):
        return "unknown"
    return proc.stdout.strip() if proc.returncode == 0 and proc.stdout.strip() else "unknown"


def _render_toolchain() -> dict[str, Any]:
    soffice = shutil.which("soffice")
    pdftoppm = shutil.which("pdftoppm")
    return {
        "soffice_present": soffice is not None,
        "pdftoppm_present": pdftoppm is not None,
        "soffice": Path(soffice).name if soffice else None,
        "pdftoppm": Path(pdftoppm).name if pdftoppm else None,
        "render_available": bool(soffice and pdftoppm),
    }


def _aggregate(results: Sequence[dict[str, Any]]) -> dict[str, Any]:
    docs = list(results)
    plan_passed = sum(1 for item in docs if item["plan"]["status"] == "passed")
    generate_passed = sum(
        1
        for item in docs
        if item["generate"]["status"] == "passed"
        and bool(item["generate"].get("checks", {}).get("all_passed", True))
    )
    total_calls = 0
    transport_errors = 0
    json_failed = 0
    retried_docs = 0
    static_passed = 0
    ooxml_passed = 0
    render_passed = 0
    visual_passed = 0
    for item in docs:
        for key in ("plan", "generate"):
            calls = item[key].get("calls", {})
            total_calls += calls.get("total_calls", 0)
            transport_errors += calls.get("transport_error_calls", 0)
            json_failed += calls.get("json_failed_calls", 0)
            if calls.get("schema_retries"):
                retried_docs += 1
        quality = item["generate"].get("quality")
        if isinstance(quality, dict):
            if quality.get("static", {}).get("status") == "passed":
                static_passed += 1
            if quality.get("ooxml", {}).get("status") == "passed":
                ooxml_passed += 1
            if quality.get("render", {}).get("status") == "passed":
                render_passed += 1
            if quality.get("visual", {}).get("status") == "passed":
                visual_passed += 1
    generate_skipped = sum(
        1 for item in docs if item["generate"]["status"] == "skipped"
    )
    return {
        "documents": len(docs),
        "plan_passed": plan_passed,
        "generate_passed": generate_passed,
        "generate_skipped": generate_skipped,
        "total_live_calls": total_calls,
        "transport_error_calls": transport_errors,
        "json_failed_calls": json_failed,
        "schema_retry_runs": retried_docs,
        "static_gate_passed": static_passed,
        "ooxml_gate_passed": ooxml_passed,
        "render_passed": render_passed,
        "visual_gate_passed": visual_passed,
    }


def _derive_status(aggregate: dict[str, Any], *, run_generate: bool) -> str:
    if (
        aggregate["documents"] > 0
        and aggregate["total_live_calls"] > 0
        and aggregate["transport_error_calls"] == aggregate["total_live_calls"]
    ):
        return "blocked_external"
    if not run_generate:
        if (
            aggregate["documents"] > 0
            and aggregate["plan_passed"] == aggregate["documents"]
        ):
            return "plan_only_completed"
        return "plan_only_completed_with_failures"
    if (
        aggregate["documents"] > 0
        and aggregate["plan_passed"] == aggregate["documents"]
        and aggregate["generate_passed"] == aggregate["documents"]
    ):
        return "completed"
    return "completed_with_failures"


def exit_code_for_status(status: str) -> int:
    if status in SUCCESS_STATUSES:
        return 0
    if status == "blocked_external":
        return BLOCKED_EXIT_CODE
    if status in FAILURE_STATUSES:
        return EVAL_FAILURE_EXIT_CODE
    return CONFIG_ERROR_EXIT_CODE


def run_eval(
    *,
    sources: Sequence[str | Path],
    out_root: Path,
    backend_factory: Callable[[], LLMBackend],
    secrets: Sequence[str] = (),
    endpoint: str = "",
    model: str = "",
    max_attempts: int = DEFAULT_MAX_ATTEMPTS,
    dpi: int = DEFAULT_DPI,
    baseline_commit: str | None = None,
    command: str = "",
    run_generate: bool = True,
    prompt_variant: str = "production",
    credential_state: Mapping[str, Any] | None = None,
) -> dict[str, Any]:
    out_root.mkdir(parents=True, exist_ok=True)
    raw_credentials = (
        dict(credential_state)
        if credential_state is not None
        else _credential_metadata(os.environ)
    )
    credentials_meta = {
        "configured": bool(raw_credentials.get("configured", False)),
        "api_key_present": bool(raw_credentials.get("api_key_present", False)),
        "env_vars": list(REQUIRED_ENV),
        "env_present": {
            name: bool(raw_credentials.get("env_present", {}).get(name, False))
            for name in REQUIRED_ENV
        },
    }
    started_at = datetime.now(UTC).isoformat(timespec="seconds")
    started = time.perf_counter()
    results = []
    for index, source in enumerate(sources, start=1):
        results.append(
            evaluate_document(
                source,
                index=index,
                out_root=out_root,
                backend_factory=backend_factory,
                secrets=secrets,
                max_attempts=max_attempts,
                dpi=dpi,
                run_generate=run_generate,
            )
        )
    finished_at = datetime.now(UTC).isoformat(timespec="seconds")
    elapsed_ms = int((time.perf_counter() - started) * 1000)
    summary: dict[str, Any] = {
        "schema_version": SUMMARY_SCHEMA_VERSION,
        "kind": SUMMARY_KIND,
        "status": "unknown",
        "baseline_commit": baseline_commit or _git_head(),
        "started_at": started_at,
        "finished_at": finished_at,
        "elapsed_ms": elapsed_ms,
        "command": command,
        "prompt_variant": prompt_variant,
        "endpoint": sanitize_endpoint(endpoint, secrets),
        "model": model,
        "credentials": credentials_meta,
        "environment": {
            "python": platform.python_version(),
            "pptforge_version": pptforge_version,
            "render_toolchain": _render_toolchain(),
            "max_attempts": max_attempts,
            "dpi": dpi,
            "preview_enabled": True,
            "generate_enabled": run_generate,
            "prompt_variant": prompt_variant,
        },
        "results": results,
    }
    aggregate = _aggregate(results)
    summary["aggregate"] = aggregate
    summary["status"] = _derive_status(aggregate, run_generate=run_generate)
    summary["exit_code"] = exit_code_for_status(summary["status"])
    return sanitize_payload(summary, secrets)


def parse_eval_summary(text: str) -> dict[str, Any]:
    """解析并校验评测 summary JSON，拒绝非本评测格式或损坏数据。"""
    try:
        data = json.loads(text)
    except ValueError as exc:
        raise ValueError(f"评测 summary 不是合法 JSON：{exc}") from exc
    if not isinstance(data, dict):
        raise ValueError("评测 summary 顶层必须是 JSON 对象")
    if data.get("schema_version") != SUMMARY_SCHEMA_VERSION:
        raise ValueError("评测 summary schema_version 不受支持")
    if data.get("kind") != SUMMARY_KIND:
        raise ValueError("评测 summary kind 不受支持")
    results = data.get("results")
    if not isinstance(results, list):
        raise ValueError("评测 summary results 必须是数组")
    for index, item in enumerate(results, start=1):
        if not isinstance(item, dict):
            raise ValueError(f"results[{index}] 必须是对象")
        for key in ("source", "plan", "generate"):
            if not isinstance(item.get(key), dict):
                raise ValueError(f"results[{index}].{key} 缺失或不是对象")
    return data


def _md_cell(value: Any, limit: int = 80) -> str:
    text = _clip(value if value is not None else "-", limit)
    return text.replace("|", "\\|")


def _md_calls(calls: dict[str, Any]) -> list[str]:
    lines: list[str] = []
    by_stage = calls.get("by_stage", {})
    if not by_stage:
        return ["- 无后端调用"]
    for stage in ("director", "researcher", "other"):
        info = by_stage.get(stage)
        if not info:
            continue
        lines.append(
            f"- {stage}: calls={info.get('calls')} attempts={info.get('attempts_seen')} "
            f"json_ok={info.get('json_ok_calls')} json_failed={info.get('json_failed_calls')} "
            f"transport_errors={info.get('transport_error_calls')} "
            f"schema_retried={info.get('schema_retried')}"
        )
        for call in info.get("call_details", []):
            feedback = call.get("validation_feedback") or call.get("json_error") or ""
            if call.get("transport_error"):
                feedback = "transport: " + str(call.get("transport_error"))
            lines.append(
                "  - call {} attempt {}/{} json_ok={} feedback={} elapsed={}ms".format(
                    call.get("call"),
                    call.get("attempt"),
                    call.get("max_attempts"),
                    call.get("json_ok"),
                    _md_cell(feedback or "-", 120),
                    call.get("elapsed_ms"),
                )
            )
    return lines


def render_markdown(summary: dict[str, Any]) -> str:
    """把脱敏后的评测 summary 渲染为可入库 Markdown 报告草稿。"""
    lines: list[str] = []
    aggregate = summary.get("aggregate", {})
    lines.append("# GEN-005 live LLM 端点评测报告")
    lines.append("")
    lines.append(f"- 状态：`{summary.get('status')}`")
    lines.append(f"- 退出码：`{summary.get('exit_code', '-')}`")
    lines.append(f"- 基线 commit：`{summary.get('baseline_commit')}`")
    lines.append(
        f"- 执行时间：{summary.get('started_at')} → {summary.get('finished_at')}"
        f"（{summary.get('elapsed_ms')} ms）"
    )
    lines.append(
        f"- 端点：`{summary.get('endpoint')}`；模型：`{summary.get('model')}`；"
        f"提示词变体：`{summary.get('prompt_variant', 'production')}`"
    )
    env = summary.get("environment", {})
    generate_enabled = bool(env.get("generate_enabled", True))
    toolchain = env.get("render_toolchain", {})
    lines.append(
        f"- 环境：Python {env.get('python')} / PPTForge {env.get('pptforge_version')}"
        f" / 渲染工具可用={toolchain.get('render_available')}"
        f" / max_attempts={env.get('max_attempts')} / dpi={env.get('dpi')}"
    )
    lines.append(
        "- 运行模式："
        + ("plan+generate" if generate_enabled else "plan-only（未执行 generate）")
    )
    if summary.get("command"):
        lines.append(f"- 执行命令（不含密钥）：`{summary.get('command')}`")
    lines.append("")
    lines.append("## 1. 汇总")
    lines.append("")
    if generate_enabled:
        delivery_rows = (
            f"| generate 通过 | {aggregate.get('generate_passed')} |\n"
            f"| 静态门通过 | {aggregate.get('static_gate_passed')} |\n"
            f"| OOXML 通过 | {aggregate.get('ooxml_gate_passed')} |\n"
            f"| 真实渲染通过 | {aggregate.get('render_passed')} |\n"
            f"| 视觉门通过 | {aggregate.get('visual_gate_passed')} |"
        )
    else:
        delivery_rows = (
            "| generate 通过 | n/a（plan-only，未执行） |\n"
            "| 静态门通过 | n/a（plan-only） |\n"
            "| OOXML 通过 | n/a（plan-only） |\n"
            "| 真实渲染通过 | n/a（plan-only） |\n"
            "| 视觉门通过 | n/a（plan-only） |"
        )
    lines.append(
        "| 指标 | 值 |\n| --- | --- |\n"
        f"| 素材数 | {aggregate.get('documents')} |\n"
        f"| plan 通过 | {aggregate.get('plan_passed')} |\n"
        f"{delivery_rows}\n"
        f"| live 调用总数 | {aggregate.get('total_live_calls')} |\n"
        f"| transport 错误调用 | {aggregate.get('transport_error_calls')} |\n"
        f"| JSON 解析失败调用 | {aggregate.get('json_failed_calls')} |\n"
        f"| 触发 schema 重试的阶段运行计次 | {aggregate.get('schema_retry_runs')} |"
    )
    lines.append("")
    lines.append("## 2. 逐素材结果")
    lines.append("")
    lines.append(
        "| 素材 | 格式 | plan | 报告 attempts(D/R calls) | schema | 重试 | cards | "
        "protected | gaps | generate rc | 静态/OOXML/渲染/视觉 | 备注 |"
    )
    lines.append("| --- | --- | --- | --- | --- | --- | --- | --- | --- | --- | --- | --- |")
    for item in summary.get("results", []):
        source = item.get("source", {})
        plan = item.get("plan", {})
        generate = item.get("generate", {})
        plan_calls = plan.get("calls", {})
        gen_calls = generate.get("calls", {})
        total_director = plan_calls.get("director_calls", 0) + gen_calls.get(
            "director_calls", 0
        )
        total_researcher = plan_calls.get("researcher_calls", 0) + gen_calls.get(
            "researcher_calls", 0
        )
        retries = plan_calls.get("validation_feedback_count", 0) + gen_calls.get(
            "validation_feedback_count", 0
        )
        schema = plan.get("schema", {})
        schema_ok = schema.get("valid") if plan.get("status") == "passed" else False
        quality = generate.get("quality", {})
        gates = "-"
        if isinstance(quality, dict) and quality:
            gates = "/".join(
                str(quality.get(key, {}).get("status", "-"))
                for key in ("static", "ooxml", "render", "visual")
            )
        note = ""
        if plan.get("status") != "passed":
            note = f"plan失败：{plan.get('error', '')}"
        elif generate.get("status") == "skipped":
            note = "generate 未执行（plan-only）"
        elif generate.get("status") != "passed":
            note = f"generate失败：{generate.get('error', '')}"
        lines.append(
            "| {name} | {fmt} | {plan_status} | {reported}/{d}+{r}calls | "
            "{schema} | {retries} | {cards} | {protected} | {gaps} | {rc} | "
            "{gates} | {note} |".format(
                name=_md_cell(source.get("path") or item.get("name"), 60),
                fmt=source.get("format"),
                plan_status=plan.get("status"),
                reported=plan.get("attempts_reported", "-"),
                d=total_director,
                r=total_researcher,
                schema="ok" if schema_ok else ("failed" if plan.get("status") == "passed" else "-"),
                retries=retries,
                cards=plan.get("cards", {}).get("count", "-"),
                protected=plan.get("protected_fields", {}).get("count", "-"),
                gaps=plan.get("gaps", {}).get("count", "-"),
                rc=generate.get("rc"),
                gates=gates,
                note=_md_cell(note or "-", 100),
            )
        )
    lines.append("")
    for index, item in enumerate(summary.get("results", []), start=1):
        source = item.get("source", {})
        plan = item.get("plan", {})
        generate = item.get("generate", {})
        lines.append(f"### 2.{index} `{source.get('path') or item.get('name')}`")
        lines.append("")
        lines.append(f"- sha256: `{source.get('sha256')}`；bytes={source.get('bytes')}")
        lines.append(
            f"- plan: status={plan.get('status')} rc={plan.get('rc')} "
            f"mode={plan.get('mode')} backend={plan.get('backend_reported')} "
            f"attempts_reported={plan.get('attempts_reported')} "
            f"stage_status={plan.get('stage_status')}"
        )
        if plan.get("status") != "passed":
            lines.append(f"- plan 错误（{plan.get('failed_stage')}）：{plan.get('error')}")
        schema = plan.get("schema")
        if schema:
            lines.append(
                f"- schema: valid={schema.get('valid')} "
                f"report_valid={schema.get('report_valid')} "
                f"brief_valid={schema.get('brief_valid')} "
                f"provenance_valid={schema.get('provenance_valid')} "
                f"json_serializable={schema.get('json_serializable')}"
            )
            problems = (
                schema.get("report_problems", [])
                + schema.get("brief_problems", [])
                + schema.get("provenance_problems", [])
            )
            if problems:
                lines.append("- schema problems: " + "；".join(_md_cell(p, 160) for p in problems))
        lines.append("- plan 后端调用：")
        lines.extend(_md_calls(plan.get("calls", {})))
        brief = plan.get("brief")
        if brief:
            lines.append(
                f"- brief: title=「{brief.get('title')}」 pages={brief.get('pages_count')} "
                f"content={brief.get('content_pages')} skeletons={brief.get('skeletons')} "
                f"sha_match={brief.get('source_sha256_matches')}"
            )
            lines.append(f"- thesis: {brief.get('thesis')}")
        cards = plan.get("cards")
        if cards:
            lines.append(f"- cards（{cards.get('count')}）：")
            for card in cards.get("items", [])[:8]:
                lines.append(
                    f"  - claim=「{card.get('claim')}」 support=「{card.get('support')}」 "
                    f"refs={card.get('source_refs')} evidence={card.get('evidence_count')} "
                    f"gap={card.get('gap')}"
                )
        protected = plan.get("protected_fields")
        if protected:
            lines.append(
                f"- protected_fields: count={protected.get('count')} "
                f"by_kind={protected.get('by_kind')} preserved={protected.get('all_preserved')} "
                f"omitted_occurrences={protected.get('total_omitted_occurrences')}"
            )
        gaps = plan.get("gaps")
        if gaps:
            lines.append(f"- gaps（{gaps.get('count')}）：")
            for gap in gaps.get("items", [])[:8]:
                lines.append(f"  - {gap.get('claim_id')}: {gap.get('reason')}")
        provenance = plan.get("provenance")
        if provenance:
            lines.append(
                f"- provenance: entries={provenance.get('entries_count')} "
                f"statuses={provenance.get('statuses')} "
                f"locator_map={provenance.get('locator_map_count')} "
                f"warnings={provenance.get('warnings_count')}"
            )
        if generate.get("status") == "skipped":
            lines.append("- generate: skipped（plan-only，未执行）")
        else:
            lines.append(
                f"- generate: status={generate.get('status')} rc={generate.get('rc')} "
                f"stage_status={generate.get('stage_status')} "
                f"delivery_files={generate.get('delivery_files')}"
            )
            if generate.get("status") != "passed":
                lines.append(
                    f"- generate 错误（{generate.get('failed_stage')}）："
                    f"{generate.get('error')}"
                )
        lines.append("- generate 后端调用：")
        lines.extend(_md_calls(generate.get("calls", {})))
        delivery_plan = generate.get("plan")
        if delivery_plan:
            lines.append(f"- delivery plan: {delivery_plan}")
        quality = generate.get("quality")
        if quality:
            lines.append(
                f"- quality: ok={quality.get('ok')} "
                f"static={quality.get('static', {}).get('status')} "
                f"ooxml={quality.get('ooxml', {}).get('status')} "
                f"render={quality.get('render', {}).get('status')} "
                f"visual={quality.get('visual', {}).get('status')}"
            )
            visual_pages = quality.get("visual", {}).get("pages", [])
            if visual_pages:
                lines.append("")
                lines.append("| 页 | 页型 | 墨迹 | 最大空白块 | 问题 |")
                lines.append("| --- | --- | --- | --- | --- |")
                for page in visual_pages:
                    lines.append(
                        f"| P{page.get('page')} | {page.get('role')} | "
                        f"{page.get('ink_ratio')} | {page.get('max_empty_ratio')} | "
                        f"{_md_cell(page.get('issues') or '无', 80)} |"
                    )
                lines.append("")
        review = generate.get("review")
        if review:
            lines.append(
                f"- review: ok={review.get('ok')} critical={review.get('critical_count')} "
                f"warning={review.get('warning_count')} codes={review.get('finding_codes')}"
            )
        checks = generate.get("checks")
        if checks:
            lines.append(
                f"- delivery schema checks: all_passed={checks.get('all_passed')} {checks}"
            )
        lines.append("")
    return "\n".join(lines).rstrip() + "\n"


def _atomic_write_text(path: Path, text: str) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    tmp_path = path.with_name(f".{path.name}.tmp-{os.getpid()}")
    try:
        tmp_path.write_text(text, encoding="utf-8")
        os.replace(tmp_path, path)
    finally:
        if tmp_path.exists():
            tmp_path.unlink(missing_ok=True)


def _build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        description=(
            "GEN-005 live LLM 端点评测（显式 opt-in；需配置 PPTFORGE_LLM_* 环境变量；"
            "不落盘密钥/原始响应）"
        )
    )
    parser.add_argument(
        "--source",
        action="append",
        default=None,
        help="待评测素材路径（可重复；省略时使用 examples/product/source_docs 4 份合成素材）",
    )
    parser.add_argument(
        "--out-dir", type=Path, required=True, help="评测产物目录（建议仓库外临时目录）"
    )
    parser.add_argument("--markdown-out", type=Path, default=None, help="Markdown 报告输出路径")
    parser.add_argument(
        "--max-attempts",
        type=int,
        default=DEFAULT_MAX_ATTEMPTS,
        help=f"Director/Researcher 最大尝试次数（默认 {DEFAULT_MAX_ATTEMPTS}）",
    )
    parser.add_argument(
        "--timeout", type=float, default=DEFAULT_TIMEOUT, help="LLM 请求超时秒数（默认 60）"
    )
    parser.add_argument(
        "--dpi", type=int, default=DEFAULT_DPI, help=f"预览渲染 DPI（默认 {DEFAULT_DPI}）"
    )
    parser.add_argument("--baseline-commit", default=None, help="覆盖记录用基线 commit")
    parser.add_argument(
        "--no-generate",
        action="store_true",
        help="只跑 plan 阶段（不执行 generate 出片/门禁；默认两者都跑）",
    )
    parser.add_argument(
        "--diagnostic-constrain-skeletons",
        action="store_true",
        help=(
            "诊断 opt-in：仅在 Director prompt 追加受支持骨架约束"
            "（非生产提示词，用于验证骨架不匹配是否为唯一阻断）"
        ),
    )
    return parser


def _sanitized_command(
    args: argparse.Namespace,
    secrets: Sequence[str],
    sources: Sequence[Path] | None = None,
) -> str:
    parts = [
        "python",
        "examples/product/live_eval/run_live_eval.py",
        "--out-dir",
        "<eval-out>",
    ]
    if args.source:
        if sources is not None:
            labels = [_display_source(path) for path in sources]
        else:
            labels = [_display_source(Path(raw)) for raw in args.source]
        for label in labels:
            parts.extend(["--source", label])
    if args.markdown_out is not None:
        parts.extend(["--markdown-out", "<eval-markdown-out>"])
    if args.max_attempts != DEFAULT_MAX_ATTEMPTS:
        parts.extend(["--max-attempts", str(args.max_attempts)])
    if args.no_generate:
        parts.append("--no-generate")
    if args.diagnostic_constrain_skeletons:
        parts.append("--diagnostic-constrain-skeletons")
    return sanitize_text(" ".join(parts), secrets)


def format_completion_line(
    summary: dict[str, Any], *, summary_path: Path | str | None = None
) -> str:
    aggregate = summary.get("aggregate", {})
    env = summary.get("environment", {})
    parts = [
        f"GEN-005 live eval：status={summary.get('status')} "
        f"exit_code={summary.get('exit_code', '-')}",
        f"plan={aggregate.get('plan_passed', 0)}/{aggregate.get('documents', 0)}",
    ]
    if env.get("generate_enabled", True):
        parts.append(
            f"generate={aggregate.get('generate_passed', 0)}/"
            f"{aggregate.get('documents', 0)}"
        )
    else:
        parts.append("generate=skipped (plan-only)")
    parts.append(f"live_calls={aggregate.get('total_live_calls', 0)}")
    if summary_path is not None:
        parts.append(f"-> {summary_path}")
    return " ".join(parts)


def main(argv: Sequence[str] | None = None) -> int:
    parser = _build_parser()
    args = parser.parse_args(list(argv) if argv is not None else None)
    try:
        credentials = require_credentials(os.environ)
    except CredentialsMissingError as exc:
        print(str(exc), file=sys.stderr)
        return BLOCKED_EXIT_CODE
    if args.max_attempts < 1:
        print("错误：--max-attempts 必须 >= 1", file=sys.stderr)
        return CONFIG_ERROR_EXIT_CODE
    if args.dpi < 1:
        print("错误：--dpi 必须 >= 1", file=sys.stderr)
        return CONFIG_ERROR_EXIT_CODE
    if args.timeout <= 0:
        print("错误：--timeout 必须 > 0", file=sys.stderr)
        return CONFIG_ERROR_EXIT_CODE
    secrets = (credentials.api_key,)
    raw_sources = args.source or list(DEFAULT_SOURCES)
    sources: list[Path] = []
    for raw in raw_sources:
        path = Path(raw)
        if not path.is_absolute() and not path.exists():
            candidate = REPO_ROOT / path
            if candidate.exists():
                path = candidate
        if not path.is_file():
            print(f"错误：素材不存在或不是文件：{raw}", file=sys.stderr)
            return CONFIG_ERROR_EXIT_CODE
        sources.append(path)
    out_root = args.out_dir
    try:
        out_root.mkdir(parents=True, exist_ok=True)
    except OSError as exc:
        print(f"错误：无法创建输出目录：{sanitize_error(exc, secrets)}", file=sys.stderr)
        return CONFIG_ERROR_EXIT_CODE
    timeout = args.timeout

    def backend_factory() -> LLMBackend:
        backend: LLMBackend = OpenAICompatibleBackend(
            base_url=credentials.base_url,
            api_key=credentials.api_key,
            model=credentials.model,
            timeout=timeout,
        )
        if args.diagnostic_constrain_skeletons:
            backend = ConstrainedSkeletonPromptBackend(backend)
        return backend

    try:
        summary = run_eval(
            sources=sources,
            out_root=out_root,
            backend_factory=backend_factory,
            secrets=secrets,
            endpoint=credentials.base_url,
            model=credentials.model,
            max_attempts=args.max_attempts,
            dpi=args.dpi,
            baseline_commit=args.baseline_commit,
            command=_sanitized_command(args, secrets, sources),
            run_generate=not args.no_generate,
            prompt_variant=(
                "diagnostic_constrained_skeletons"
                if args.diagnostic_constrain_skeletons
                else "production"
            ),
            credential_state=_credential_metadata_from_credentials(credentials),
        )
        summary = sanitize_payload(summary, secrets)
        summary_text = json.dumps(summary, ensure_ascii=False, indent=2) + "\n"
        if credentials.api_key and credentials.api_key in summary_text:
            raise RuntimeError("评测 summary 仍包含密钥，拒绝写入")
        markdown_text = render_markdown(summary)
        if credentials.api_key and credentials.api_key in markdown_text:
            raise RuntimeError("评测报告仍包含密钥，拒绝写入")
        summary_path = out_root / "summary.json"
        markdown_path = args.markdown_out or (out_root / "report.md")
        _atomic_write_text(summary_path, summary_text)
        _atomic_write_text(markdown_path, markdown_text)
    except Exception as exc:  # noqa: BLE001 - 统一脱敏错误出口
        print(f"错误：{sanitize_error(exc, secrets)}", file=sys.stderr)
        return CONFIG_ERROR_EXIT_CODE
    print(format_completion_line(summary, summary_path=summary_path))
    if summary["status"] == "blocked_external":
        print(
            "blocked_external: 全部 live 调用均为 transport 错误，外部端点不可用；详见 summary",
            file=sys.stderr,
        )
    return int(summary.get("exit_code", exit_code_for_status(summary["status"])))


if __name__ == "__main__":
    raise SystemExit(main())
