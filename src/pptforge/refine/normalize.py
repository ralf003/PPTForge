"""Refine normalize 模式（RF-008）：确定性文本规范化 + 逐项 diff + 受保护项检查。

- 默认不改原文：``normalize_text`` 是纯函数；``normalize_ir`` 只产出 ``NormalizeReport``
  （changes 逐项 before/after），不修改传入的 ContentIR；
- 未确认不得标完成：``confirm=False`` 时 status 为 ``needs_confirmation``
  （无变化则 ``no_changes``），``confirm=True`` 才为 ``confirmed``；
- 受保护项：数字/百分比、引号引用片段、配置的 ``protected_terms`` 以占位符保护、原样保留；
  若占位符在规则处理中丢失则整体放弃本次改动（返回原文），保证不破坏受保护内容；
- 规则（确定性、可回滚）：whitespace / linebreak / duplicate_empty / punctuation / title_style；
- 可退回 verbatim：normalize 结果只是建议 + 确认清单，不确认不落地；
- 确认后应用（RF-012）：``apply_normalize_report`` 只接受 confirmed 且 sha256 匹配的报告，
  逐项校验 before 与受保护字段后应用到 IR 深拷贝并返回新 IR（原 IR 不变）。
"""

from __future__ import annotations

import json
import re
from collections import Counter
from collections.abc import Sequence
from copy import deepcopy
from dataclasses import asdict, dataclass, field, replace
from typing import Any

from pptforge.refine.ir import ContentIR, SourceElement, SourceSlide, TextRun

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
    if element.kind in ("text", "autoshape"):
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


_PARAGRAPH_TARGET_RE = re.compile(r"^paragraph\[(\d+)\]$")
_TABLE_TARGET_RE = re.compile(r"^table\[(\d+)\]\[(\d+)\]$")
_CATEGORY_TARGET_RE = re.compile(r"^chart\.categories\[(\d+)\]$")
_SERIES_LABEL_TARGET_RE = re.compile(r"^chart\.series\[(\d+)\]\.label$")


def _protected_tokens(text: str, protected_terms: Sequence[str]) -> list[str]:
    tokens = [match.group(0) for match in _NUMBER_RE.finditer(text)]
    for regex in _QUOTE_RES:
        tokens.extend(match.group(0) for match in regex.finditer(text))
    for term in protected_terms:
        if term:
            tokens.extend([term] * text.count(term))
    return tokens


def _ensure_protected_preserved(
    before: str,
    after: str,
    protected_terms: Sequence[str],
    where: str,
) -> None:
    expected = Counter(_protected_tokens(before, protected_terms))
    actual = Counter(_protected_tokens(after, protected_terms))
    if expected != actual:
        raise ValueError(f"normalize 变更改写了受保护字段/数字/引用：{where}")


def _find_element(slide: SourceSlide, element_id: str, page: int) -> SourceElement:
    for element in slide.flat_elements():
        if element.id == element_id:
            return element
    raise ValueError(f"normalize 变更引用了不存在的源元素：P{page}/{element_id}")


def _check_kind(
    element: SourceElement, expected: str | tuple[str, ...], where: str
) -> None:
    allowed = (expected,) if isinstance(expected, str) else expected
    if element.kind not in allowed:
        raise ValueError(
            f"normalize 变更目标与元素类型不匹配：{where}（kind={element.kind}）"
        )


def _check_canonical(target: str, canonical: str, where: str) -> None:
    if target != canonical:
        raise ValueError(f"normalize 变更目标非规范：{where}（应为 {canonical}）")


def _run_style(run: TextRun) -> tuple[object, ...]:
    return (run.bold, run.italic, run.font_name, run.size_pt, run.color_hex)


def _apply_change(
    ir: ContentIR,
    change: TextChangeRecord,
    protected_terms: Sequence[str],
) -> None:
    if change.page is None:
        raise ValueError(f"normalize 变更缺少源页：{change.target}")
    slides = {slide.index: slide for slide in ir.slides}
    slide = slides.get(change.page)
    if slide is None:
        raise ValueError(f"normalize 变更引用了不存在的源页：P{change.page}")
    target = change.target
    if change.element_id is None:
        if target != "notes":
            raise ValueError(f"normalize 变更目标不支持：P{change.page}/{target}")
        where = f"P{change.page}/notes"
        if slide.notes != change.before:
            raise ValueError(f"normalize 变更与源内容不一致：{where}")
        _ensure_protected_preserved(change.before, change.after, protected_terms, where)
        slide.notes = change.after
        return
    element = _find_element(slide, change.element_id, change.page)
    where = f"P{change.page}/{change.element_id}/{target}"
    para_match = _PARAGRAPH_TARGET_RE.match(target)
    if para_match:
        idx = int(para_match.group(1))
        _check_kind(element, ("text", "autoshape"), where)
        _check_canonical(target, f"paragraph[{idx}]", where)
        if idx >= len(element.paragraphs):
            raise ValueError(f"normalize 变更段落越界：{where}")
        para = element.paragraphs[idx]
        if para.text != change.before:
            raise ValueError(f"normalize 变更与源内容不一致：{where}")
        _ensure_protected_preserved(change.before, change.after, protected_terms, where)
        if para.runs and len({_run_style(run) for run in para.runs}) > 1:
            raise ValueError(f"段落含多种 run 格式，无法无损应用 normalize 变更：{where}")
        replacement = (
            replace(para.runs[0], text=change.after)
            if para.runs
            else TextRun(text=change.after)
        )
        para.text = change.after
        para.runs = [replacement]
        return
    table_match = _TABLE_TARGET_RE.match(target)
    if table_match:
        row_idx = int(table_match.group(1))
        col_idx = int(table_match.group(2))
        _check_kind(element, "table", where)
        _check_canonical(target, f"table[{row_idx}][{col_idx}]", where)
        if row_idx >= len(element.table_rows) or col_idx >= len(
            element.table_rows[row_idx]
        ):
            raise ValueError(f"normalize 变更表格越界：{where}")
        if element.table_rows[row_idx][col_idx] != change.before:
            raise ValueError(f"normalize 变更与源内容不一致：{where}")
        _ensure_protected_preserved(change.before, change.after, protected_terms, where)
        element.table_rows[row_idx][col_idx] = change.after
        return
    if target == "chart.title":
        _check_kind(element, "chart", where)
        if element.chart_title != change.before:
            raise ValueError(f"normalize 变更与源内容不一致：{where}")
        _ensure_protected_preserved(change.before, change.after, protected_terms, where)
        element.chart_title = change.after
        return
    category_match = _CATEGORY_TARGET_RE.match(target)
    if category_match:
        idx = int(category_match.group(1))
        _check_kind(element, "chart", where)
        _check_canonical(target, f"chart.categories[{idx}]", where)
        if idx >= len(element.chart_categories):
            raise ValueError(f"normalize 变更图表分类越界：{where}")
        if element.chart_categories[idx] != change.before:
            raise ValueError(f"normalize 变更与源内容不一致：{where}")
        _ensure_protected_preserved(change.before, change.after, protected_terms, where)
        element.chart_categories[idx] = change.after
        return
    series_match = _SERIES_LABEL_TARGET_RE.match(target)
    if series_match:
        idx = int(series_match.group(1))
        _check_kind(element, "chart", where)
        _check_canonical(target, f"chart.series[{idx}].label", where)
        if idx >= len(element.chart_series):
            raise ValueError(f"normalize 变更图表系列越界：{where}")
        if element.chart_series[idx].label != change.before:
            raise ValueError(f"normalize 变更与源内容不一致：{where}")
        _ensure_protected_preserved(change.before, change.after, protected_terms, where)
        element.chart_series[idx].label = change.after
        return
    raise ValueError(f"normalize 变更目标不支持：{where}")


def apply_normalize_report(
    ir: ContentIR,
    report: NormalizeReport,
    *,
    required_protected_terms: Sequence[str] = (),
) -> ContentIR:
    """把已确认的 NormalizeReport 应用到 IR 深拷贝；校验失败抛 ValueError，原 IR 不变。"""
    if report.schema_version != NORMALIZE_SCHEMA_VERSION:
        raise ValueError(f"不支持的 normalize 报告 schema_version：{report.schema_version}")
    if not report.confirmed or report.status != "confirmed":
        raise ValueError(
            f"normalize 报告未确认（status={report.status!r}），需生成确认报告后再应用"
        )
    if report.source_sha256 != ir.source_sha256:
        raise ValueError("normalize 报告与源文件不一致（sha256 不匹配），请重新生成")
    required = [term for term in required_protected_terms if term]
    missing_terms = [term for term in required if term not in report.protected_terms]
    if missing_terms:
        raise ValueError(
            "normalize 报告缺少必需受保护术语：" + "、".join(missing_terms)
        )
    protected_terms = tuple(dict.fromkeys([*report.protected_terms, *required]))
    problems = ir.validate()
    if problems:
        raise ValueError("ContentIR 校验失败：" + "；".join(problems))
    result = deepcopy(ir)
    seen: set[tuple[int | None, str | None, str]] = set()
    for change in report.changes:
        if not change.confirmed:
            raise ValueError(
                f"normalize 变更未确认：P{change.page}/{change.element_id}/{change.target}"
            )
        key = (change.page, change.element_id, change.target)
        if key in seen:
            raise ValueError(
                f"normalize 报告含重复变更：P{change.page}/{change.element_id}/{change.target}"
            )
        seen.add(key)
        _apply_change(result, change, protected_terms)
    result_problems = result.validate()
    if result_problems:
        raise ValueError(
            "应用 normalize 报告后的 ContentIR 校验失败：" + "；".join(result_problems)
        )
    return result
