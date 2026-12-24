"""Refine 只读诊断（RF-003）：基于 ContentIR 产出可复现的 RefineFinding 报告。

只读：不修改源 PPTX、不渲染；仅依赖标准库与 ContentIR / 既有门常量。

规则码（稳定、不复用；与 R3 计划 §3.3 对齐）：
- RD001 模板/主题继承失败或回退（本卡不接收模板；报告标记 not_evaluated）
- RD002 不支持的源对象（kind=other、unsupported_reason 非空或 degradation_note 非空）
- RD003 内容超容量 / 拆页需求（页面内多个文本溢出，或单个文本需求远超框高）
- RD004 重复/冗余内容（跨元素重复的长文本）
- RD005 页数/时长目标偏差（提供 page_limit 且页数超过目标）
- RD006 模板/版式匹配失败（本卡不接收模板；报告标记 not_evaluated）
- RD007 内容保真风险（rewrite/受保护字段；由后续模式卡评估）

版式/字体/字号/越界/溢出/重叠复用静态门规则码 ST001/ST002/ST003/ST005/ST006；
对比度 ST004 与视觉门 VS001/VS002 需要形状填充色/渲染 PNG，本命令如实标记未执行（not_evaluated）。
"""

from __future__ import annotations

import json
import math
from dataclasses import asdict, dataclass, field
from pathlib import Path
from typing import Any

from pptforge.gates.checks import MIN_RUN_SIZE, OVERFLOW_TOL_IN, OVERLAP_MIN_AREA
from pptforge.refine.extract import extract_deck
from pptforge.refine.ir import ContentIR, SourceElement, SourceSlide, TextParagraph
from pptforge.theme import FONT_FAMILY, is_font_family_allowed

_TOL_IN = 0.02
_DUPLICATE_MIN_CHARS = 8
_OVERFLOW_SPLIT_FACTOR = 2.0

RULE_CODES: dict[str, str] = {
    "RD001": "模板/主题继承失败或回退（本卡未评估）",
    "RD002": "不支持的源对象",
    "RD003": "内容超容量 / 拆页需求",
    "RD004": "重复/冗余内容",
    "RD005": "页数/时长目标偏差",
    "RD006": "模板/版式匹配失败（本卡未评估）",
    "RD007": "内容保真风险（rewrite/受保护字段；后续卡评估）",
    "ST001": f"字体非 {FONT_FAMILY}",
    "ST002": f"字号低于投影级下限 {MIN_RUN_SIZE}pt",
    "ST003": "元素越界",
    "ST004": "前景/背景对比度低于 WCAG AA（本卡未评估）",
    "ST005": "文本估算溢出",
    "ST006": "文本框区域重叠",
    "VS001": "疑似空页（需渲染，本卡未评估）",
    "VS002": "存在大片留白（需渲染，本卡未评估）",
}

_SEVERITY_ORDER = {"critical": 0, "warning": 1, "info": 2}


@dataclass
class RefineFinding:
    """一条只读诊断发现：稳定规则码 + 级别 + 页/元素定位 + 事实 + 修复方向 + 证据。"""

    code: str
    severity: str
    message: str
    fix: str
    page: int | None = None
    element_id: str | None = None
    evidence: str = ""
    meta: dict[str, Any] = field(default_factory=dict)

    def to_dict(self) -> dict[str, Any]:
        return asdict(self)


@dataclass
class CheckStatus:
    name: str
    status: str
    reason: str = ""


@dataclass
class DiagnoseReport:
    schema_version: int = 1
    source_path: str = ""
    source_sha256: str = ""
    slide_count: int = 0
    element_count: int = 0
    page_limit: int | None = None
    checks: list[CheckStatus] = field(default_factory=list)
    findings: list[RefineFinding] = field(default_factory=list)

    def counts(self) -> dict[str, int]:
        summary = {"critical": 0, "warning": 0, "info": 0, "total": len(self.findings)}
        for finding in self.findings:
            summary[finding.severity] = summary.get(finding.severity, 0) + 1
        return summary

    def to_dict(self) -> dict[str, Any]:
        return {
            "schema_version": self.schema_version,
            "source": {"path": self.source_path, "sha256": self.source_sha256},
            "slide_count": self.slide_count,
            "element_count": self.element_count,
            "page_limit": self.page_limit,
            "checks": [asdict(check) for check in self.checks],
            "summary": self.counts(),
            "findings": [finding.to_dict() for finding in self.findings],
        }

    def to_json(self, indent: int = 2) -> str:
        return json.dumps(self.to_dict(), ensure_ascii=False, indent=indent)


def _char_em(ch: str) -> float:
    return 0.55 if ord(ch) < 128 else 1.0


def _bbox(element: SourceElement) -> tuple[float, float, float, float] | None:
    if (
        element.left_in is None
        or element.top_in is None
        or element.width_in is None
        or element.height_in is None
    ):
        return None
    return (element.left_in, element.top_in, element.width_in, element.height_in)


def text_box_width_in(element: SourceElement) -> float | None:
    """Text box usable width for overflow estimation (None if geometry is invalid)."""
    box = _bbox(element)
    if box is None:
        return None
    box_w = box[2] - 0.10
    if box_w <= 0.2:
        return None
    return box_w


def _max_run_size(paragraph: TextParagraph) -> float:
    size = 0.0
    for run in paragraph.runs:
        if run.size_pt is not None and run.size_pt > size:
            size = run.size_pt
    return size


def text_need_in(text: str, paragraph: TextParagraph, box_w: float) -> float | None:
    """Estimated rendered height (inches) for a text slice using paragraph run size."""
    size = _max_run_size(paragraph)
    if size <= 0:
        return None
    em_width = sum(_char_em(ch) * size / 72 for ch in text)
    lines = max(1, math.ceil(em_width / box_w))
    return lines * size * 1.28 / 72


def paragraph_need_in(paragraph: TextParagraph, box_w: float) -> float | None:
    return text_need_in(paragraph.text, paragraph, box_w)


def _iter_text_runs(slide: SourceSlide):
    for element in slide.flat_elements():
        if element.kind != "text":
            continue
        for para in element.paragraphs:
            for run in para.runs:
                yield element, run


def _font_findings(slide: SourceSlide) -> list[RefineFinding]:
    findings: list[RefineFinding] = []
    for element, run in _iter_text_runs(slide):
        if run.font_name and not is_font_family_allowed(run.font_name):
            findings.append(
                RefineFinding(
                    code="ST001",
                    severity="critical",
                    page=slide.index,
                    element_id=element.id,
                    message=(
                        f"P{slide.index} 字体非{FONT_FAMILY}：{run.text[:20]!r} "
                        f"-> {run.font_name}"
                    ),
                    fix=f"把 latin/eastAsia/cs 字体统一设为 {FONT_FAMILY}",
                    evidence=(
                        f"{element.id} run.font_name={run.font_name} "
                        f"text={run.text[:20]!r}"
                    ),
                    meta={"font_name": run.font_name},
                )
            )
    return findings


def _size_findings(slide: SourceSlide) -> list[RefineFinding]:
    findings: list[RefineFinding] = []
    for element, run in _iter_text_runs(slide):
        if run.size_pt is not None and run.size_pt < MIN_RUN_SIZE:
            findings.append(
                RefineFinding(
                    code="ST002",
                    severity="critical",
                    page=slide.index,
                    element_id=element.id,
                    message=(
                        f"P{slide.index} 字号 {run.size_pt}pt 低于下限 {MIN_RUN_SIZE}："
                        f"{run.text[:20]!r}"
                    ),
                    fix="提升字号到投影级下限以上（正文建议 ≥18pt）",
                    evidence=f"{element.id} run.size_pt={run.size_pt} text={run.text[:20]!r}",
                    meta={"size_pt": run.size_pt},
                )
            )
    return findings


def _bounds_findings(
    slide: SourceSlide, slide_w: float | None, slide_h: float | None
) -> list[RefineFinding]:
    findings: list[RefineFinding] = []
    if slide_w is None or slide_h is None:
        return findings
    for element in slide.elements:
        box = _bbox(element)
        if box is None:
            continue
        left, top, width, height = box
        right, bottom = left + width, top + height
        if (
            left < -_TOL_IN
            or top < -_TOL_IN
            or right > slide_w + _TOL_IN
            or bottom > slide_h + _TOL_IN
        ):
            findings.append(
                RefineFinding(
                    code="ST003",
                    severity="critical",
                    page=slide.index,
                    element_id=element.id,
                    message=(
                        f"P{slide.index} 元素越界：{element.kind}（{element.id}）"
                        f"({left},{top},{width},{height}) 超出画布 {slide_w}×{slide_h}"
                    ),
                    fix="在骨架/模板版式中重新推导坐标，避免超出画布",
                    evidence=(
                        f"{element.id} bbox=({left},{top},{width},{height}) "
                        f"slide=({slide_w},{slide_h})"
                    ),
                    meta={"bbox": [left, top, width, height]},
                )
            )
    return findings


def _estimate_text_need(element: SourceElement) -> tuple[float, float] | None:
    box = _bbox(element)
    if box is None:
        return None
    _, _, _, height = box
    box_w = text_box_width_in(element)
    if box_w is None or height <= 0:
        return None
    need = 0.0
    measured = False
    for para in element.paragraphs:
        value = paragraph_need_in(para, box_w)
        if value is None:
            continue
        measured = True
        need += value
    if not measured:
        return None
    return need, height


def _overflow_findings(slide: SourceSlide) -> list[RefineFinding]:
    findings: list[RefineFinding] = []
    overflowing: list[tuple[SourceElement, float, float]] = []
    for element in slide.elements:
        if element.kind not in ("text", "autoshape"):
            continue
        if element.kind == "autoshape" and not element.all_text().strip():
            continue
        estimate = _estimate_text_need(element)
        if estimate is None:
            continue
        need, box_h = estimate
        if need <= box_h + OVERFLOW_TOL_IN:
            continue
        snippet = element.all_text().strip().replace("\n", " ")[:24]
        findings.append(
            RefineFinding(
                code="ST005",
                severity="critical",
                page=slide.index,
                element_id=element.id,
                message=(
                    f"P{slide.index} 文本溢出：{snippet!r} 约需 {need:.2f}in "
                    f"超出框高 {box_h:.2f}in"
                ),
                fix="精简文本、提升字号后重排，或改用更合适的骨架/拆页",
                evidence=(
                    f"{element.id} need={need:.2f}in box_h={box_h:.2f}in "
                    f"tol={OVERFLOW_TOL_IN}in"
                ),
                meta={"need_in": round(need, 3), "box_h_in": round(box_h, 3)},
            )
        )
        overflowing.append((element, need, box_h))
    needs_split = len(overflowing) >= 2 or any(
        need > box_h * _OVERFLOW_SPLIT_FACTOR for _, need, box_h in overflowing
    )
    if needs_split:
        findings.append(
            RefineFinding(
                code="RD003",
                severity="warning",
                page=slide.index,
                message=(
                    f"P{slide.index} 内容超容量：{len(overflowing)} 个文本元素溢出，"
                    "建议拆页或精简内容"
                ),
                fix="拆分为多页，或压低内容量/调整骨架后重排",
                evidence=(
                    f"P{slide.index} overflowing={len(overflowing)} "
                    + "; ".join(
                        f"{el.id} need={need:.2f}in box_h={box_h:.2f}in"
                        for el, need, box_h in overflowing
                    )
                ),
                meta={"overflowing": [el.id for el, _, _ in overflowing]},
            )
        )
    return findings


def _overlap_findings(slide: SourceSlide) -> list[RefineFinding]:
    findings: list[RefineFinding] = []
    boxes: list[tuple[SourceElement, float, float, float, float]] = []
    for element in slide.elements:
        if element.kind not in ("text", "autoshape") or not element.all_text().strip():
            continue
        box = _bbox(element)
        if box is None:
            continue
        left, top, width, height = box
        boxes.append((element, left, top, left + width, top + height))
    for i in range(len(boxes)):
        a = boxes[i]
        for j in range(i + 1, len(boxes)):
            b = boxes[j]
            dx = min(a[3], b[3]) - max(a[1], b[1])
            dy = min(a[4], b[4]) - max(a[2], b[2])
            if dx > 0 and dy > 0 and dx * dy > OVERLAP_MIN_AREA:
                text_a = a[0].all_text().strip().replace("\n", " ")[:16]
                text_b = b[0].all_text().strip().replace("\n", " ")[:16]
                findings.append(
                    RefineFinding(
                        code="ST006",
                        severity="critical",
                        page=slide.index,
                        element_id=a[0].id,
                        message=(
                            f"P{slide.index} 文本框重叠：{text_a!r} 与 {text_b!r} "
                            f"相交 {dx * dy:.2f}in²"
                        ),
                        fix="重排文本框位置或调整骨架，消除区域相交",
                        evidence=(
                            f"{a[0].id}∩{b[0].id} dx={dx:.2f}in dy={dy:.2f}in "
                            f"area={dx * dy:.2f}in²"
                        ),
                        meta={"pair": [a[0].id, b[0].id], "area_in2": round(dx * dy, 3)},
                    )
                )
    return findings


def _unsupported_findings(slide: SourceSlide) -> list[RefineFinding]:
    findings: list[RefineFinding] = []
    for element in slide.flat_elements():
        if element.kind == "other" or element.unsupported_reason or element.degradation_note:
            reason = element.unsupported_reason or element.degradation_note or element.kind
            findings.append(
                RefineFinding(
                    code="RD002",
                    severity="warning",
                    page=slide.index,
                    element_id=element.id,
                    message=f"P{slide.index} 存在不支持的源对象：{element.id}（{reason}）",
                    fix="transform 前人工确认该对象的处理方式（保留为图片/忽略/手工重建）",
                    evidence=(
                        f"{element.id} kind={element.kind} "
                        f"reason={element.unsupported_reason}"
                    ),
                    meta={"kind": element.kind, "reason": element.unsupported_reason},
                )
            )
    return findings


def _text_fragments(slide: SourceSlide):
    for element in slide.flat_elements():
        if element.kind in ("text", "autoshape"):
            for para in element.paragraphs:
                yield element, para.text
        elif element.kind == "table":
            for row in element.table_rows:
                for cell in row:
                    yield element, cell


def _normalize(text: str) -> str:
    return " ".join(text.split())


def _duplicate_findings(slides: list[SourceSlide]) -> list[RefineFinding]:
    seen: dict[str, list[tuple[int, str]]] = {}
    for slide in slides:
        for element, text in _text_fragments(slide):
            normalized = _normalize(text)
            if len(normalized) < _DUPLICATE_MIN_CHARS:
                continue
            seen.setdefault(normalized, []).append((slide.index, element.id))
    findings: list[RefineFinding] = []
    for normalized in sorted(seen, key=lambda key: (seen[key][0], key)):
        locations = seen[normalized]
        if len(locations) < 2:
            continue
        first_page, first_element = locations[0]
        where = ", ".join(f"P{page}/{element_id}" for page, element_id in locations)
        findings.append(
            RefineFinding(
                code="RD004",
                severity="warning",
                page=first_page,
                element_id=first_element,
                message=(
                    f"重复内容（{len(locations)} 处）：{normalized[:30]!r}"
                ),
                fix="删除重复内容或改写为更聚焦的表达；保留唯一权威出处",
                evidence=f"locations={where}",
                meta={"count": len(locations), "locations": where},
            )
        )
    return findings


def _page_limit_findings(slide_count: int, page_limit: int | None) -> list[RefineFinding]:
    if page_limit is None:
        return []
    if page_limit < 1:
        raise ValueError("page_limit 必须为正整数")
    if slide_count <= page_limit:
        return []
    return [
        RefineFinding(
            code="RD005",
            severity="warning",
            page=None,
            message=f"页数 {slide_count} 超过目标上限 {page_limit}",
            fix="压缩内容或按优先级拆分/删减页面，使页数落在目标范围内",
            evidence=f"slides={slide_count} page_limit={page_limit}",
            meta={"slides": slide_count, "page_limit": page_limit},
        )
    ]


def _sorted_findings(findings: list[RefineFinding]) -> list[RefineFinding]:
    unique: dict[tuple[object, ...], RefineFinding] = {}
    for finding in findings:
        key = (finding.code, finding.page, finding.element_id, finding.message)
        unique.setdefault(key, finding)
    return sorted(
        unique.values(),
        key=lambda f: (
            f.page if f.page is not None else 0,
            _SEVERITY_ORDER.get(f.severity, 9),
            f.code,
            f.element_id or "",
            f.message,
        ),
    )


def _check_statuses() -> list[CheckStatus]:
    return [
        CheckStatus(
            name="ir_static",
            status="executed",
            reason=(
                "基于 ContentIR 的只读静态规则：ST001/ST002/ST003/ST005/ST006、"
                "RD002–RD005"
            ),
        ),
        CheckStatus(
            name="template_inheritance",
            status="not_evaluated",
            reason="本卡未接收模板/主题 profile；模板继承状态在 RF-004 评估",
        ),
        CheckStatus(
            name="layout_match",
            status="not_evaluated",
            reason="本卡未接收模板；版式匹配在 RF-004/RF-006 评估",
        ),
        CheckStatus(
            name="contrast",
            status="not_evaluated",
            reason="ContentIR 不含背景/填充色，ST004 需形状层或渲染评估",
        ),
        CheckStatus(
            name="visual_gates",
            status="not_evaluated",
            reason="本命令只读 IR、不渲染；VS001/VS002 需渲染 PNG",
        ),
    ]


def diagnose_ir(ir: ContentIR, *, page_limit: int | None = None) -> DiagnoseReport:
    """对 ContentIR 做只读诊断；不修改输入，结果确定性可复现。"""
    problems = ir.validate()
    if problems:
        raise ValueError("ContentIR 校验失败：" + "；".join(problems))
    if page_limit is not None and page_limit < 1:
        raise ValueError("page_limit 必须为正整数")
    findings: list[RefineFinding] = []
    for slide in ir.slides:
        findings.extend(_font_findings(slide))
        findings.extend(_size_findings(slide))
        findings.extend(_bounds_findings(slide, ir.slide_width_in, ir.slide_height_in))
        findings.extend(_overflow_findings(slide))
        findings.extend(_overlap_findings(slide))
        findings.extend(_unsupported_findings(slide))
    findings.extend(_duplicate_findings(ir.slides))
    findings.extend(_page_limit_findings(len(ir.slides), page_limit))
    return DiagnoseReport(
        source_path=ir.source_path,
        source_sha256=ir.source_sha256,
        slide_count=len(ir.slides),
        element_count=len(ir.all_elements()),
        page_limit=page_limit,
        checks=_check_statuses(),
        findings=_sorted_findings(findings),
    )


def diagnose_file(source: str | Path, *, page_limit: int | None = None) -> DiagnoseReport:
    """只读抽取并诊断一个 PPTX 文件；源文件保持不变。"""
    return diagnose_ir(extract_deck(source), page_limit=page_limit)
