"""Refine normalize 模式（RF-008）：确定性文本规范化 + 逐项 diff + 受保护项检查。

- 默认不改原文：``normalize_text`` 是纯函数；``normalize_ir`` 只产出 ``NormalizeReport``
  （changes 逐项 before/after），不修改传入的 ContentIR；
- 未确认不得标完成：``confirm=False`` 时 status 为 ``needs_confirmation``
  （无变化则 ``no_changes``），``confirm=True`` 才为 ``confirmed``；
- 受保护项：数字/百分比、引号引用片段、配置的 ``protected_terms`` 以占位符保护、原样保留；
  若占位符在规则处理中丢失则整体放弃本次改动（返回原文），保证不破坏受保护内容；
- 规则（确定性、可回滚）：whitespace / linebreak / duplicate_empty / punctuation / title_style；
- 可退回 verbatim：normalize 结果只是建议 + 确认清单，不确认不落地。
"""

from __future__ import annotations

import json
import re
from collections.abc import Sequence
from dataclasses import asdict, dataclass, field
from typing import Any

from pptforge.refine.ir import ContentIR, SourceElement, SourceSlide

NORMALIZE_SCHEMA_VERSION = 1
DEFAULT_RULES: tuple[str, ...] = (
    "whitespace",
    "linebreak",
    "duplicate_empty",
    "punctuation",
    "title_style",
)

_NUMBER_RE = re.compile(r"\d+(?:[.,:/\-]\d+)*(?:\s?%)?")
_QUOTE_RES = (
    re.compile(r"“[^”]*”"),
    re.compile(r'"[^"]*"'),
    re.compile(r"「[^」]*」"),
    re.compile(r"『[^』]*』"),
)
_PLACEHOLDER_TEMPLATE = "\ue000{}\ue001"
_PLACEHOLDER_RE = re.compile(r"\ue000(\d+)\ue001")


@dataclass
class RuleDiff:
    rule: str
    before: str
    after: str

    def to_dict(self) -> dict[str, str]:
        return asdict(self)


@dataclass
class NormalizeResult:
    original: str
    normalized: str
    diffs: list[RuleDiff] = field(default_factory=list)
    protected_spans: list[str] = field(default_factory=list)

    @property
    def changed(self) -> bool:
        return self.original != self.normalized


def _rule_whitespace(text: str) -> str:
    return re.sub(r"[ \t\u3000]+", " ", text).strip(" ")


def _rule_linebreak(text: str) -> str:
    text = text.replace("\r\n", "\n").replace("\r", "\n")
    text = re.sub(r" *\n *", "\n", text)
    text = re.sub(r"\n{2,}", "\n", text)
    return text.strip("\n")


def _rule_duplicate_empty(text: str) -> str:
    lines_out: list[str] = []
    for line in text.split("\n"):
        if not line.strip():
            continue
        if lines_out and lines_out[-1] == line:
            continue
        lines_out.append(line)
    return "\n".join(lines_out)


def _rule_punctuation(text: str) -> str:
    text = re.sub(r"([，。；：！？、])\1+", r"\1", text)
    text = re.sub(r" +([，。；：！？、])", r"\1", text)
    return text


def _rule_title_style(text: str) -> str:
    return "\n".join(re.sub(r"[。.]+$", "", line) for line in text.split("\n"))


_RULES = {
    "whitespace": _rule_whitespace,
    "linebreak": _rule_linebreak,
    "duplicate_empty": _rule_duplicate_empty,
    "punctuation": _rule_punctuation,
    "title_style": _rule_title_style,
}


def _protected_spans(text: str, protected_terms: Sequence[str]) -> list[tuple[int, int]]:
    spans: list[tuple[int, int]] = []
    for regex in (_NUMBER_RE, *_QUOTE_RES):
        for match in regex.finditer(text):
            if match.end() > match.start():
                spans.append((match.start(), match.end()))
    for term in protected_terms:
        if not term:
            continue
        start = 0
        while True:
            idx = text.find(term, start)
            if idx < 0:
                break
            spans.append((idx, idx + len(term)))
            start = idx + len(term)
    spans.sort()
    merged: list[tuple[int, int]] = []
    for start, end in spans:
        if merged and start <= merged[-1][1]:
            prev_start, prev_end = merged[-1]
            merged[-1] = (prev_start, max(prev_end, end))
        else:
            merged.append((start, end))
    return merged


def _restore(text: str, protected: list[str]) -> str:
    def repl(match: re.Match[str]) -> str:
        idx = int(match.group(1))
        return protected[idx] if 0 <= idx < len(protected) else match.group(0)

    return _PLACEHOLDER_RE.sub(repl, text)


def normalize_text(
    text: str,
    *,
    protected_terms: Sequence[str] = (),
    rules: Sequence[str] = DEFAULT_RULES,
) -> NormalizeResult:
    """对单段文本做确定性规范化；受保护片段原样保留，返回逐规则 diff。"""
    unknown = [rule for rule in rules if rule not in _RULES]
    if unknown:
        raise ValueError(f"未知的规范化规则：{', '.join(unknown)}")
    spans = _protected_spans(text, protected_terms)
    protected = [text[start:end] for start, end in spans]
    parts: list[str] = []
    tokens: list[str] = []
    cursor = 0
    for idx, (start, end) in enumerate(spans):
        parts.append(text[cursor:start])
        token = _PLACEHOLDER_TEMPLATE.format(idx)
        tokens.append(token)
        parts.append(token)
        cursor = end
    parts.append(text[cursor:])
    work = "".join(parts)
    diffs: list[RuleDiff] = []
    for rule in rules:
        before = work
        work = _RULES[rule](work)
        if work != before:
            diffs.append(
                RuleDiff(
                    rule=rule,
                    before=_restore(before, protected),
                    after=_restore(work, protected),
                )
            )
    if any(token not in work for token in tokens):
        return NormalizeResult(
            original=text, normalized=text, diffs=[], protected_spans=protected
        )
    return NormalizeResult(
        original=text,
        normalized=_restore(work, protected),
        diffs=diffs,
        protected_spans=protected,
    )


@dataclass
class TextChangeRecord:
    page: int | None
    element_id: str | None
    target: str
    before: str
    after: str
    rules: list[str] = field(default_factory=list)
    confirmed: bool = False

    def to_dict(self) -> dict[str, Any]:
        return asdict(self)


@dataclass
class NormalizeReport:
    schema_version: int = NORMALIZE_SCHEMA_VERSION
    source_path: str = ""
    source_sha256: str = ""
    confirmed: bool = False
    status: str = "no_changes"  # no_changes | needs_confirmation | confirmed
    protected_terms: list[str] = field(default_factory=list)
    changes: list[TextChangeRecord] = field(default_factory=list)

    def to_dict(self) -> dict[str, Any]:
        return {
            "schema_version": self.schema_version,
            "source_path": self.source_path,
            "source_sha256": self.source_sha256,
            "confirmed": self.confirmed,
            "status": self.status,
            "protected_terms": list(self.protected_terms),
            "changes": [change.to_dict() for change in self.changes],
        }

    def to_json(self, indent: int = 2) -> str:
        return json.dumps(self.to_dict(), ensure_ascii=False, indent=indent)


def _element_units(element: SourceElement) -> list[tuple[str, str]]:
    units: list[tuple[str, str]] = []
    if element.kind == "text":
        for idx, para in enumerate(element.paragraphs):
            units.append((f"paragraph[{idx}]", para.text))
    elif element.kind == "table":
        for row_idx, row in enumerate(element.table_rows):
            for col_idx, cell in enumerate(row):
                units.append((f"table[{row_idx}][{col_idx}]", cell))
    elif element.kind == "chart":
        if element.chart_title is not None:
            units.append(("chart.title", element.chart_title))
        for idx, category in enumerate(element.chart_categories):
            units.append((f"chart.categories[{idx}]", category))
        for idx, series in enumerate(element.chart_series):
            units.append((f"chart.series[{idx}].label", series.label))
    return units


def _slide_units(slide: SourceSlide) -> list[tuple[str | None, str, str]]:
    units: list[tuple[str | None, str, str]] = []
    for element in slide.flat_elements():
        for target, value in _element_units(element):
            units.append((element.id, target, value))
    if slide.notes:
        units.append((None, "notes", slide.notes))
    return units


def normalize_ir(
    ir: ContentIR,
    *,
    protected_terms: Sequence[str] = (),
    confirm: bool = False,
    rules: Sequence[str] = DEFAULT_RULES,
) -> NormalizeReport:
    """扫描 ContentIR 产出规范化建议清单；不修改 ir；未确认时状态为 needs_confirmation。"""
    problems = ir.validate()
    if problems:
        raise ValueError("ContentIR 校验失败：" + "；".join(problems))
    changes: list[TextChangeRecord] = []
    for slide in ir.slides:
        for element_id, target, value in _slide_units(slide):
            result = normalize_text(value, protected_terms=protected_terms, rules=rules)
            if not result.changed:
                continue
            changes.append(
                TextChangeRecord(
                    page=slide.index,
                    element_id=element_id,
                    target=target,
                    before=result.original,
                    after=result.normalized,
                    rules=[diff.rule for diff in result.diffs],
                    confirmed=confirm,
                )
            )
    if not changes:
        status = "no_changes"
    elif confirm:
        status = "confirmed"
    else:
        status = "needs_confirmation"
    return NormalizeReport(
        source_path=ir.source_path,
        source_sha256=ir.source_sha256,
        confirmed=confirm,
        status=status,
        protected_terms=list(protected_terms),
        changes=changes,
    )
