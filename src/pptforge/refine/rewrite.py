"""Refine rewrite 模式（RF-009）：可替换 LLMBackend/Replay 的结构化改写与审批报告。

默认关闭：本模块不会被 plan/transform 自动调用；仅显式调用 ``rewrite_ir``（显式传入 backend
或配置 ``PPTFORGE_LLM_BASE_URL``/``PPTFORGE_LLM_MODEL``）时生效。

约束：
- 结构化输出：要求 LLM 返回 JSON ``{"items": [{"id": ..., "text": ...}]}``，
  覆盖且仅覆盖全部待改写段落；
- 受保护字段：数字/百分比、引号引用、``protected_terms`` 的可数多重集必须与原文完全一致；
- 有界重试：输出非法或后端异常按 ``max_attempts`` 重试；
- 失败不产出假成功：重试耗尽后 changes 为空、fallback="verbatim"
  （status=failed 或 blocked_external）；
- 审批门：``confirm=False`` 时 status=needs_confirmation，确认后才标 confirmed；不修改传入 IR；
- 可溯源：每条 change 记录 source 定位（page/element/target）与 before/after。
"""

from __future__ import annotations

import json
import re
from collections import Counter
from collections.abc import Sequence
from dataclasses import asdict, dataclass, field
from typing import Any

from pptforge.refine.ir import ContentIR
from pptforge.roles.llm import LLMBackend, default_backend, extract_json

REWRITE_SCHEMA_VERSION = 1
_NUMBER_RE = re.compile(r"\d+(?:[.,:/\-]\d+)*(?:\s?%)?")
_QUOTE_RES = (
    re.compile(r"“[^”]*”"),
    re.compile(r'"[^"]*"'),
    re.compile(r"「[^」]*」"),
    re.compile(r"『[^』]*』"),
)
_PROMPT_HEADER = (
    "Rewrite each slide text item below to be concise and presentation-ready, keeping the "
    "original language and meaning. Do NOT invent facts, numbers, names, or citations. "
    "Preserve every number, percentage, quoted text, and protected term exactly. "
    'Return STRICT JSON only: {"items": [{"id": "<id>", "text": "<rewritten>"}]} '
    "with exactly one entry per id.\n"
)


@dataclass
class RewriteUnit:
    unit_id: str
    page: int
    element_id: str
    target: str
    text: str

    def to_dict(self) -> dict[str, Any]:
        return asdict(self)


@dataclass
class RewriteChange:
    unit_id: str
    page: int
    element_id: str | None
    target: str
    before: str
    after: str
    protected_tokens: list[str] = field(default_factory=list)

    def to_dict(self) -> dict[str, Any]:
        return asdict(self)


@dataclass
class RewriteReport:
    schema_version: int = REWRITE_SCHEMA_VERSION
    source_path: str = ""
    source_sha256: str = ""
    mode: str = "rewrite"
    backend: str = ""
    confirmed: bool = False
    status: str = "blocked_external"
    attempts: int = 0
    fallback: str | None = None
    errors: list[str] = field(default_factory=list)
    changes: list[RewriteChange] = field(default_factory=list)

    def to_dict(self) -> dict[str, Any]:
        return {
            "schema_version": self.schema_version,
            "source_path": self.source_path,
            "source_sha256": self.source_sha256,
            "mode": self.mode,
            "backend": self.backend,
            "confirmed": self.confirmed,
            "status": self.status,
            "attempts": self.attempts,
            "fallback": self.fallback,
            "errors": list(self.errors),
            "changes": [change.to_dict() for change in self.changes],
        }

    def to_json(self, indent: int = 2) -> str:
        return json.dumps(self.to_dict(), ensure_ascii=False, indent=indent)


def collect_rewrite_units(ir: ContentIR) -> list[RewriteUnit]:
    """收集所有非空文本段落作为可改写单元（稳定 unit_id：P{页}/{元素id}/paragraph[{i}]）。"""
    problems = ir.validate()
    if problems:
        raise ValueError("ContentIR 校验失败：" + "；".join(problems))
    units: list[RewriteUnit] = []
    for slide in ir.slides:
        for element in slide.flat_elements():
            if element.kind != "text":
                continue
            for idx, para in enumerate(element.paragraphs):
                if not para.text.strip():
                    continue
                units.append(
                    RewriteUnit(
                        unit_id=f"P{slide.index}/{element.id}/paragraph[{idx}]",
                        page=slide.index,
                        element_id=element.id,
                        target=f"paragraph[{idx}]",
                        text=para.text,
                    )
                )
    return units


def _protected_tokens(text: str, protected_terms: Sequence[str]) -> list[str]:
    tokens = [match.group(0) for match in _NUMBER_RE.finditer(text)]
    for regex in _QUOTE_RES:
        tokens.extend(match.group(0) for match in regex.finditer(text))
    for term in protected_terms:
        if term:
            tokens.extend([term] * text.count(term))
    return tokens


def _build_prompt(units: Sequence[RewriteUnit]) -> str:
    payload = {"items": [{"id": unit.unit_id, "text": unit.text} for unit in units]}
    return _PROMPT_HEADER + json.dumps(payload, ensure_ascii=False)


def _parse_response(
    raw: str,
    units_by_id: dict[str, RewriteUnit],
    protected_terms: Sequence[str],
) -> dict[str, str]:
    data = extract_json(raw)
    if not isinstance(data, dict) or not isinstance(data.get("items"), list):
        raise ValueError('改写输出需为 {"items": [...]} 结构')
    rewritten: dict[str, str] = {}
    for entry in data["items"]:
        if not isinstance(entry, dict):
            raise ValueError("items 条目必须为对象")
        unit_id = entry.get("id")
        text = entry.get("text")
        if not isinstance(unit_id, str) or unit_id not in units_by_id:
            raise ValueError(f"未知或非法 id：{unit_id!r}")
        if unit_id in rewritten:
            raise ValueError(f"重复 id：{unit_id!r}")
        if not isinstance(text, str) or not text.strip():
            raise ValueError(f"id {unit_id!r} 的 text 必须是非空字符串")
        expected = Counter(_protected_tokens(units_by_id[unit_id].text, protected_terms))
        actual = Counter(_protected_tokens(text, protected_terms))
        if actual != expected:
            raise ValueError(f"id {unit_id!r} 改写了受保护字段/数字/引用")
        rewritten[unit_id] = text
    missing = sorted(set(units_by_id) - set(rewritten))
    if missing:
        raise ValueError(f"缺少改写条目：{missing}")
    return rewritten


def rewrite_ir(
    ir: ContentIR,
    *,
    backend: LLMBackend | None = None,
    confirm: bool = False,
    protected_terms: Sequence[str] = (),
    max_attempts: int = 2,
) -> RewriteReport:
    """对 ContentIR 的文本段落做结构化改写建议；不修改 ir；未确认时为 needs_confirmation。"""
    if max_attempts < 1:
        raise ValueError("max_attempts 必须 >= 1")
    units = collect_rewrite_units(ir)
    base_kwargs: dict[str, Any] = {
        "source_path": ir.source_path,
        "source_sha256": ir.source_sha256,
    }
    if not units:
        return RewriteReport(
            **base_kwargs,
            backend=type(backend).__name__ if backend is not None else "",
            confirmed=confirm,
            status="no_changes",
        )
    used_backend = backend
    if used_backend is None:
        try:
            used_backend = default_backend()
        except Exception as exc:
            return RewriteReport(
                **base_kwargs,
                confirmed=confirm,
                status="blocked_external",
                fallback="verbatim",
                errors=[f"LLM 后端不可用：{exc}"],
            )
    backend_name = type(used_backend).__name__
    units_by_id = {unit.unit_id: unit for unit in units}
    prompt = _build_prompt(units)
    errors: list[str] = []
    rewritten: dict[str, str] | None = None
    attempts = 0
    backend_failures = 0
    for attempt in range(1, max_attempts + 1):
        attempts = attempt
        try:
            raw = used_backend.complete(prompt)
        except Exception as exc:
            backend_failures += 1
            errors.append(f"attempt {attempt}: 后端调用失败：{exc}")
            continue
        try:
            rewritten = _parse_response(raw, units_by_id, protected_terms)
        except Exception as exc:
            errors.append(f"attempt {attempt}: 输出非法：{exc}")
            continue
        break
    if rewritten is None:
        status = "blocked_external" if backend_failures == attempts else "failed"
        return RewriteReport(
            **base_kwargs,
            backend=backend_name,
            confirmed=confirm,
            status=status,
            attempts=attempts,
            fallback="verbatim",
            errors=errors,
        )
    changes: list[RewriteChange] = []
    for unit in units:
        after = rewritten[unit.unit_id]
        if after == unit.text:
            continue
        changes.append(
            RewriteChange(
                unit_id=unit.unit_id,
                page=unit.page,
                element_id=unit.element_id,
                target=unit.target,
                before=unit.text,
                after=after,
                protected_tokens=_protected_tokens(unit.text, protected_terms),
            )
        )
    if not changes:
        status = "no_changes"
    elif confirm:
        status = "confirmed"
    else:
        status = "needs_confirmation"
    return RewriteReport(
        **base_kwargs,
        backend=backend_name,
        confirmed=confirm,
        status=status,
        attempts=attempts,
        errors=errors,
        changes=changes,
    )
