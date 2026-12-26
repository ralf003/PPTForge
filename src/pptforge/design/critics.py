"""可插拔视觉评审器：Heuristic（离线确定性）/ Replay（离线回放）/ Composite。

能力边界：
- HeuristicCritic 只做确定性结构/内容/可读性检查与渲染门指标映射，
  不判断纯视觉审美（构图品味、色彩和谐、视觉节奏），因此在 review_deck 中
  默认低置信度且缺少 visual_aesthetics 能力，结论为 needs_human；
- ReplayVisualCritic 只消费离线捕获的 VLM/专家响应，不访问网络，非法/缺字段/
  超时/截断/未知 finding 显式抛 ReplayError（不伪造 pass）；
- CompositeCritic 合并多个 critic，redline 一票否决由 review_deck 统一裁决；
  critic 失败/截断/低置信/维度分歧显式标记，绝不伪造 pass。
"""

from __future__ import annotations

import ast
import hashlib
import json
import math
import re
import statistics
from collections import Counter
from collections.abc import Mapping, Sequence
from pathlib import Path
from typing import Any, Protocol, runtime_checkable

from pptx import Presentation

from pptforge.design.errors import (
    CriticError,
    DesignInputError,
    DesignValidationError,
    ReplayError,
)
from pptforge.design.models import (
    DIMENSIONS,
    REPLAY_SCHEMA_VERSION,
    SEVERITIES,
    BackendInfo,
    ContentContract,
    CriticResult,
    DeckStructure,
    ElementStructure,
    PageStructure,
    RenderFeatures,
    ReviewFinding,
    ReviewRequest,
    finding_sort_key,
)
from pptforge.design.rules import KNOWN_RULE_IDS, RULE_CATALOG
from pptforge.design.structure import extract_structure
from pptforge.design.validation import redact_paths, sanitize_json_value
from pptforge.gates.checks import MIN_RUN_SIZE, run_gates
from pptforge.gates.visual import limits_for
from pptforge.theme import (
    FONT_FAMILY,
    is_font_family_allowed,
    normalize_font_name,
)

AESTHETIC_CAPABILITY = "visual_aesthetics"

_EMOJI_RE = re.compile("[\U0001f000-\U0001faff\u2600-\u26ff\u2700-\u27bf\ufe0f]")
_PAGE_PREFIX_RE = re.compile(r"^P(\d+)\s+(.*)$", re.DOTALL)
_SHA256_RE = re.compile(r"^[0-9a-f]{64}$")

_GATE_PATTERNS: tuple[tuple[str, str], ...] = (
    ("字体非", "TYPO001"),
    ("字号", "TYPO002"),
    ("元素越界", "LAYOUT001"),
    ("文本溢出", "LAYOUT002"),
    ("文本框重叠", "LAYOUT003"),
    ("对比度", "COLOR001"),
)

_DEFAULT_FONT_FAMILIES = frozenset(
    normalize_font_name(name)
    for name in (
        "Calibri",
        "Calibri Light",
        "Arial",
        "Arial Narrow",
        "Times New Roman",
        "DengXian",
        "等线",
        "SimSun",
        "宋体",
        "Aptos",
        "Aptos Display",
        "Helvetica",
        "Segoe UI",
    )
)

_TOL_IN = 0.02
_HEURISTIC_VERSION = "1.0.0"
_COMPOSITE_VERSION = "1.0.0"


def _snippet(text: str, limit: int = 40) -> str:
    collapsed = " ".join(text.split())
    if len(collapsed) <= limit:
        return collapsed
    return collapsed[: limit - 1] + "…"


def _make_finding(
    rule_id: str,
    *,
    page: int | None = None,
    element: str | None = None,
    message: str,
    evidence: str = "",
) -> ReviewFinding:
    info = RULE_CATALOG[rule_id]
    return ReviewFinding(
        severity=info.default_severity,
        dimension=info.dimension,
        rule_id=rule_id,
        message=message,
        actionable_fix=info.actionable_fix,
        page=page,
        element=element,
        evidence=evidence,
    )


def finding_penalty(finding: ReviewFinding, redline_rule_ids: frozenset[str]) -> float:
    """按 profile 红线与 finding 级别计算维度扣分（确定性）。"""
    if finding.severity == "redline" or finding.rule_id in redline_rule_ids:
        return 40.0
    return {"critical": 25.0, "warning": 10.0, "info": 3.0}.get(finding.severity, 3.0)


def score_from_findings(
    findings: Sequence[ReviewFinding], redline_rule_ids: frozenset[str]
) -> dict[str, float]:
    penalties = {dim: 0.0 for dim in DIMENSIONS}
    for finding in findings:
        if finding.dimension in penalties:
            penalties[finding.dimension] += finding_penalty(finding, redline_rule_ids)
    return {
        dim: round(max(0.0, 100.0 - penalties[dim]), 2) for dim in DIMENSIONS
    }


def _bbox(element: ElementStructure) -> tuple[float, float, float, float] | None:
    if (
        element.left_in is None
        or element.top_in is None
        or element.width_in is None
        or element.height_in is None
    ):
        return None
    left = float(element.left_in)
    top = float(element.top_in)
    return (left, top, left + float(element.width_in), top + float(element.height_in))


def _max_font(element: ElementStructure) -> float | None:
    if not element.font_sizes_pt:
        return None
    return max(float(size) for size in element.font_sizes_pt)


_DARK_LUMA_MAX = 90.0
_DARK_STRUCTURE_MIN_INK = 0.05


def _color_luma(hex_color: str) -> float | None:
    raw = hex_color.strip().lstrip("#")
    if len(raw) != 6:
        return None
    try:
        red = int(raw[0:2], 16)
        green = int(raw[2:4], 16)
        blue = int(raw[4:6], 16)
    except ValueError:
        return None
    return 0.299 * red + 0.587 * green + 0.114 * blue


def _structure_dark_full_bleed(
    structure: DeckStructure, page: PageStructure
) -> bool:
    slide_area = float(structure.slide_width_in) * float(structure.slide_height_in)
    if slide_area <= 0:
        return False
    for element in page.elements:
        if not element.fill_color:
            continue
        box = _bbox(element)
        if box is None:
            continue
        area = (box[2] - box[0]) * (box[3] - box[1])
        if area < 0.60 * slide_area:
            continue
        luma = _color_luma(element.fill_color)
        if luma is not None and luma <= _DARK_LUMA_MAX:
            return True
    return False


def _pick_title(
    page: PageStructure,
    *,
    slide_width: float = 13.333,
    slide_height: float = 7.5,
) -> ElementStructure | None:
    """Pick the page title while ignoring toprail/kicker header chrome.

    DOM-leaf native conversions emit toprail, section number and kicker as
    separate small text boxes above the real title. The band is scaled by the
    actual canvas height (20in reading canvases are not 13.333in decks) and
    header chrome is filtered by top position + relative font size.
    """
    _ = slide_width
    texts = [element for element in page.elements if element.text.strip()]
    if not texts:
        return None
    explicit = [element for element in texts if element.is_title]
    if explicit:
        return explicit[0]
    sizes = [font for element in texts if (font := _max_font(element)) is not None]
    median_size = float(statistics.median(sizes)) if sizes else 0.0
    header_zone = 0.10 * float(slide_height)

    def is_header_chrome(element: ElementStructure) -> bool:
        if element.top_in is None:
            return False
        font = _max_font(element) or 0.0
        return 0.0 <= float(element.top_in) <= header_zone and font <= 18.0

    candidates = [element for element in texts if not is_header_chrome(element)] or texts

    def best_in(pool: Sequence[ElementStructure]) -> ElementStructure:
        best = pool[0]
        best_key = (
            _max_font(best) or 0.0,
            -(best.top_in if best.top_in is not None else 1e9),
            0,
        )
        for idx, element in enumerate(pool):
            key = (
                _max_font(element) or 0.0,
                -(element.top_in if element.top_in is not None else 1e9),
                -idx,
            )
            if key > best_key:
                best = element
                best_key = key
        return best

    title_like_size = max(1.5 * median_size, 20.0) if median_size >= 13.0 else 0.0
    for band_ratio in (0.20, 0.32):
        band = band_ratio * float(slide_height)
        pool = [
            element
            for element in candidates
            if element.top_in is not None and 0.0 <= float(element.top_in) <= band
        ]
        if not pool:
            continue
        best = best_in(pool)
        if title_like_size <= 0.0 or (_max_font(best) or 0.0) >= title_like_size:
            return best
    return best_in(candidates)


def _gate_findings(report: Any, slide_count: int) -> list[ReviewFinding]:
    findings: list[ReviewFinding] = []
    for raw_issue in report.issues:
        issue = str(raw_issue)
        rule_id: str | None = None
        for keyword, rid in _GATE_PATTERNS:
            if keyword in issue:
                rule_id = rid
                break
        if rule_id is None:
            continue
        match = _PAGE_PREFIX_RE.match(issue)
        page: int | None = None
        message = issue
        if match is not None:
            parsed = int(match.group(1))
            if 1 <= parsed <= slide_count:
                page = parsed
            message = match.group(2)
        info = RULE_CATALOG[rule_id]
        findings.append(
            ReviewFinding(
                severity=info.default_severity,
                dimension=info.dimension,
                rule_id=rule_id,
                message=redact_paths(message),
                actionable_fix=info.actionable_fix,
                page=page,
                element=None,
                evidence=redact_paths(issue),
            )
        )
    return findings


def _allowed_fonts_normalized(profile: Any) -> frozenset[str]:
    return frozenset(
        normalize_font_name(name)
        for name in profile.typography_constraints.allowed_fonts
    )


def _structure_gate_findings(
    structure: DeckStructure, profile: Any
) -> tuple[list[ReviewFinding], float]:
    """注入结构模式下的确定性字体/字号/越界检查（复用门禁常量）。"""
    allowed = _allowed_fonts_normalized(profile)
    typography = profile.typography_constraints
    if typography.font_size_mode == "reading":
        min_font = float(max(MIN_RUN_SIZE, typography.effective_min_font_pt()))
    else:
        min_font = float(max(MIN_RUN_SIZE, int(typography.min_font_pt)))
    tol = _TOL_IN
    findings: list[ReviewFinding] = []
    for page in structure.pages:
        for element in page.elements:
            for family in element.font_families:
                if normalize_font_name(family) not in allowed:
                    findings.append(
                        _make_finding(
                            "TYPO001",
                            page=page.page,
                            element=element.element_id,
                            message=f"字体不在允许清单：{family}",
                            evidence=(
                                f"element={element.element_id} font={family} "
                                f"allowed={profile.typography_constraints.allowed_fonts}"
                            ),
                        )
                    )
                    break
            if element.font_sizes_pt:
                offending = [s for s in element.font_sizes_pt if s < min_font]
                if offending:
                    smallest = min(float(s) for s in offending)
                    findings.append(
                        _make_finding(
                            "TYPO002",
                            page=page.page,
                            element=element.element_id,
                            message=f"字号 {smallest:g}pt 低于下限 {min_font:g}pt",
                            evidence=f"element={element.element_id} min_size_pt={smallest:g}",
                        )
                    )
            box = _bbox(element)
            if box is not None:
                left, top, right, bottom = box
                if (
                    left < -tol
                    or top < -tol
                    or right > float(structure.slide_width_in) + tol
                    or bottom > float(structure.slide_height_in) + tol
                ):
                    findings.append(
                        _make_finding(
                            "LAYOUT001",
                            page=page.page,
                            element=element.element_id,
                            message="元素几何超出画布边界",
                            evidence=(
                                f"element={element.element_id} bbox=({left:.2f},{top:.2f},"
                                f"{right - left:.2f},{bottom - top:.2f}) "
                                f"slide=({structure.slide_width_in},{structure.slide_height_in})"
                            ),
                        )
                    )
    return findings, 0.05 if findings else 0.0


def _structure_page_observed_fonts(
    structure: DeckStructure, page_no: int
) -> frozenset[str] | None:
    page = next((item for item in structure.pages if item.page == page_no), None)
    if page is None:
        return None
    return frozenset(
        normalize_font_name(family)
        for element in page.elements
        for family in element.font_families
    )


def _finding_offending_font_families(
    finding: ReviewFinding,
) -> frozenset[str] | None:
    """Parse the offending run font names from a gate TYPO001 issue suffix."""
    for text in (finding.evidence, finding.message):
        if "->" not in text:
            continue
        suffix = text.rsplit("->", 1)[1].strip()
        try:
            parsed = ast.literal_eval(suffix)
        except (ValueError, SyntaxError):
            continue
        if isinstance(parsed, (set, frozenset, list, tuple)):
            families = {
                normalize_font_name(item.strip())
                for item in parsed
                if isinstance(item, str) and item.strip()
            }
            if families:
                return frozenset(families)
        elif isinstance(parsed, str) and parsed.strip():
            return frozenset({normalize_font_name(parsed.strip())})
    return None


_SIZE_ISSUE_RE = re.compile(r"字号\s+([0-9]+(?:\.[0-9]+)?)pt\s*低于下限")
_MIN_SIZE_EVIDENCE_RE = re.compile(r"(?:^|\s)min_size_pt=([0-9]+(?:\.[0-9]+)?)")


def _finding_font_size_pt(finding: ReviewFinding) -> float | None:
    for text in (finding.message, finding.evidence):
        match = _SIZE_ISSUE_RE.search(text)
        if match is not None:
            return float(match.group(1))
    match = _MIN_SIZE_EVIDENCE_RE.search(finding.evidence)
    if match is not None:
        return float(match.group(1))
    return None


def _filter_gate_findings_for_profile(
    findings: Sequence[ReviewFinding],
    structure: DeckStructure,
    profile: Any,
) -> list[ReviewFinding]:
    typography = profile.typography_constraints
    reading = typography.font_size_mode == "reading"
    reading_min = float(max(MIN_RUN_SIZE, typography.effective_min_font_pt()))
    allowed = _allowed_fonts_normalized(profile)
    kept: list[ReviewFinding] = []
    for finding in findings:
        if finding.rule_id == "TYPO001":
            if finding.page is not None:
                observed = _structure_page_observed_fonts(structure, finding.page)
                offending = _finding_offending_font_families(finding)
                if (
                    offending
                    and observed is not None
                    and offending <= observed
                    and offending <= allowed
                ):
                    continue
        if finding.rule_id == "TYPO002" and reading:
            size_pt = _finding_font_size_pt(finding)
            if size_pt is not None and size_pt >= reading_min:
                continue
        kept.append(finding)
    return kept


def _is_default_font(family: str) -> bool:
    return normalize_font_name(family) in _DEFAULT_FONT_FAMILIES


def _canonical_family(family: str) -> str:
    if is_font_family_allowed(family):
        return normalize_font_name(FONT_FAMILY)
    return normalize_font_name(family)


def _title_underline_candidate(
    elements: Sequence[ElementStructure],
    title: ElementStructure,
    *,
    slide_width: float = 13.333,
) -> ElementStructure | None:
    title_box = _bbox(title)
    if title_box is None:
        return None
    t_left, _t_top, t_right, t_bottom = title_box
    title_width = max(t_right - t_left, 0.01)
    for element in elements:
        if element.element_id == title.element_id:
            continue
        if element.text.strip() or element.kind not in ("shape", "line", "other"):
            continue
        box = _bbox(element)
        if box is None:
            continue
        left, top, right, bottom = box
        width = right - left
        height = bottom - top
        if width < 0.6 or height <= 0.0 or height > 0.15:
            continue
        # Full-canvas rules (design grid guides/background hairlines) are not
        # localized title underlines.
        if width >= 0.75 * float(slide_width):
            continue
        if top < t_bottom - 0.08 or top > t_bottom + 0.6:
            continue
        overlap = min(right, t_right) - max(left, t_left)
        if overlap <= 0.0 or overlap < 0.4 * min(width, title_width):
            continue
        return element
    return None


def _bar_geometry(
    element: ElementStructure,
    *,
    slide_width: float,
    slide_height: float,
) -> tuple[float, float, float, float, float, float] | None:
    if element.text.strip() or element.kind not in ("shape", "line", "other"):
        return None
    box = _bbox(element)
    if box is None:
        return None
    left, top, right, bottom = box
    width = right - left
    height = bottom - top
    if width >= 0.8 * slide_width and height >= 0.8 * slide_height:
        return None
    is_horizontal = 0.08 <= height <= 0.30 and width >= 1.5
    is_vertical = 0.08 <= width <= 0.30 and height >= 0.8
    if not (is_horizontal or is_vertical):
        return None
    return left, top, right, bottom, width, height


def _is_data_bar(
    element_id: str,
    bars: Sequence[tuple[str, bool, float, float, float, float, float, float]],
) -> bool:
    """Detect chart/ledger data bars from structure (repeated aligned tracks)."""
    current = next((bar for bar in bars if bar[0] == element_id), None)
    if current is None:
        return False
    _, horizontal, left, top, right, bottom, width, height = current
    column_siblings = 0
    stacked_siblings = 0
    for bar in bars:
        other_id, other_h, o_left, o_top, o_right, o_bottom, o_w, o_h = bar
        if other_id == element_id or other_h != horizontal:
            continue
        if horizontal:
            same_column = (
                abs(o_left - left) <= 0.08
                and abs(o_w - width) <= max(0.15, 0.05 * width)
                and abs(o_top - top) > 0.05
            )
            if same_column:
                column_siblings += 1
            same_row = (
                abs(o_top - top) <= 0.03
                and abs(o_h - height) <= 0.03
                and min(o_right, right) - max(o_left, left) > 0.0
                and abs(o_w - width) > 0.03
            )
            if same_row:
                stacked_siblings += 1
        else:
            same_row = (
                abs(o_top - top) <= 0.08
                and abs(o_h - height) <= max(0.15, 0.05 * height)
                and abs(o_left - left) > 0.05
            )
            if same_row:
                column_siblings += 1
            same_column = (
                abs(o_left - left) <= 0.03
                and abs(o_w - width) <= 0.03
                and min(o_bottom, bottom) - max(o_top, top) > 0.0
                and abs(o_h - height) > 0.03
            )
            if same_column:
                stacked_siblings += 1
    return stacked_siblings >= 1 or column_siblings >= 2


def _isolated_bar_candidate(
    elements: Sequence[ElementStructure],
    *,
    slide_width: float,
    slide_height: float,
    exclude_ids: set[str],
) -> ElementStructure | None:
    text_boxes: list[tuple[ElementStructure, tuple[float, float, float, float]]] = []
    for element in elements:
        if not element.text.strip():
            continue
        box = _bbox(element)
        if box is not None:
            text_boxes.append((element, box))
    bars: list[tuple[str, bool, float, float, float, float, float, float]] = []
    for element in elements:
        geometry = _bar_geometry(
            element, slide_width=slide_width, slide_height=slide_height
        )
        if geometry is None:
            continue
        left, top, right, bottom, width, height = geometry
        horizontal = 0.08 <= height <= 0.30 and width >= 1.5
        bars.append(
            (
                element.element_id,
                horizontal,
                left,
                top,
                right,
                bottom,
                width,
                height,
            )
        )
    for element in elements:
        if element.element_id in exclude_ids:
            continue
        geometry = _bar_geometry(
            element, slide_width=slide_width, slide_height=slide_height
        )
        if geometry is None:
            continue
        left, top, right, bottom, width, height = geometry
        is_horizontal = 0.08 <= height <= 0.30 and width >= 1.5
        # Header-band kicker bar: chrome, not decoration.
        if (
            is_horizontal
            and top <= 0.12 * slide_height
            and width <= 0.35 * slide_width
        ):
            continue
        if _is_data_bar(element.element_id, bars):
            continue
        associated = False
        for _text_el, text_box in text_boxes:
            t_left, t_top, t_right, t_bottom = text_box
            if is_horizontal:
                overlap_x = min(right, t_right) - max(left, t_left)
                if overlap_x <= 0.0:
                    continue
                gap = max(top - t_bottom, t_top - bottom, 0.0)
                if gap <= 0.35:
                    associated = True
                    break
            else:
                overlap_y = min(bottom, t_bottom) - max(top, t_top)
                if overlap_y <= 0.0:
                    continue
                gap = max(left - t_right, t_left - right, 0.0)
                if gap <= 0.35:
                    associated = True
                    break
        if not associated:
            return element
    return None


def _non_background_primitives(
    elements: Sequence[ElementStructure],
    *,
    slide_width: float,
    slide_height: float,
) -> int:
    slide_area = max(slide_width * slide_height, 1e-9)
    count = 0
    for element in elements:
        if element.kind not in ("shape", "line", "other") or element.text.strip():
            continue
        box = _bbox(element)
        if box is None:
            continue
        area = max(0.0, box[2] - box[0]) * max(0.0, box[3] - box[1])
        if area >= 0.75 * slide_area:
            continue
        count += 1
    return count


def _empty_rounded_cards(
    elements: Sequence[ElementStructure],
) -> list[ElementStructure]:
    rounded = [element for element in elements if element.is_rounded]
    if len(rounded) < 2:
        return []
    text_elements = [
        element for element in elements if element.text.strip() and _bbox(element) is not None
    ]
    empty: list[ElementStructure] = []
    for card in rounded:
        if card.text.strip():
            continue
        card_box = _bbox(card)
        if card_box is None:
            empty.append(card)
            continue
        c_left, c_top, c_right, c_bottom = card_box
        has_inside_text = False
        for text_element in text_elements:
            if text_element.element_id == card.element_id:
                continue
            box = _bbox(text_element)
            if box is None:
                continue
            overlap_x = min(c_right, box[2]) - max(c_left, box[0])
            overlap_y = min(c_bottom, box[3]) - max(c_top, box[1])
            if overlap_x > 0.02 and overlap_y > 0.02:
                has_inside_text = True
                break
        if not has_inside_text:
            empty.append(card)
    return empty


def _layout_signature(page: PageStructure) -> tuple[tuple[Any, ...], ...]:
    items: list[tuple[Any, ...]] = []
    for element in page.elements:
        box = _bbox(element)
        if box is None:
            continue
        items.append(
            (
                element.kind,
                round(box[0], 1),
                round(box[1], 1),
                round(box[2] - box[0], 1),
                round(box[3] - box[1], 1),
            )
        )
    return tuple(sorted(items))


@runtime_checkable
class VisualCritic(Protocol):
    """可插拔评审器协议：离线/在线实现都返回 CriticResult。"""

    @property
    def name(self) -> str: ...

    def critique(self, request: ReviewRequest) -> CriticResult: ...


class HeuristicCritic:
    """确定性启发式评审：结构/内容/可读性检查 + 既有门禁能力复用。"""

    def __init__(self, *, name: str = "heuristic") -> None:
        if not isinstance(name, str) or not name.strip():
            raise ValueError("critic name 必须是非空字符串")
        self._name = name.strip()

    @property
    def name(self) -> str:
        return self._name

    def critique(self, request: ReviewRequest) -> CriticResult:
        profile = request.profile
        structure = request.structure
        ran_gates = False
        findings: list[ReviewFinding] = []

        if structure is None:
            if request.pptx_path is None:
                raise DesignInputError(
                    "HeuristicCritic 需要 PPTX 路径或注入的 DeckStructure",
                    code="missing_structure",
                )
            structure = extract_structure(request.pptx_path, roles=request.roles)
        if request.pptx_path is not None:
            try:
                presentation = Presentation(str(Path(request.pptx_path)))
            except Exception as exc:
                raise DesignInputError(
                    "无法解析 PPTX 文件（损坏或非 PPTX）", code="pptx_invalid"
                ) from exc
            gate_findings = _gate_findings(
                run_gates(presentation), len(structure.pages)
            )
            findings.extend(
                _filter_gate_findings_for_profile(gate_findings, structure, profile)
            )
            ran_gates = True
        else:
            fallback_findings, _ = _structure_gate_findings(structure, profile)
            findings.extend(fallback_findings)

        slide_count = len(structure.pages)
        if request.roles is not None:
            if len(request.roles) != slide_count:
                raise DesignInputError(
                    f"角色数量（{len(request.roles)}）与幻灯片数（{slide_count}）不一致",
                    code="roles_mismatch",
                )
            for idx, role in enumerate(request.roles):
                if not isinstance(role, str) or not role.strip():
                    raise DesignInputError(
                        f"第 {idx + 1} 个角色必须是非空字符串", code="roles_invalid"
                    )

        role_map: dict[int, str | None] = {}
        for page in structure.pages:
            if request.roles is not None:
                role_map[page.page] = request.roles[page.page - 1]
            else:
                role_map[page.page] = page.role

        contract = request.content_contract
        if not isinstance(contract, ContentContract):
            raise DesignInputError(
                "content_contract 必须是 ContentContract", code="invalid_contract"
            )
        for page_no in contract.expected_notes:
            if page_no < 1 or page_no > slide_count:
                raise DesignInputError(
                    f"expected_notes 页码 {page_no} 超出幻灯片范围 1..{slide_count}",
                    code="invalid_contract",
                )

        findings.extend(self._content_findings(structure, contract))
        for page in structure.pages:
            findings.extend(self._page_findings(page, structure, profile))
        findings.extend(self._consistency_findings(structure, profile, role_map))
        findings.extend(self._render_findings(request.render_features, structure, role_map))

        findings = sorted(findings, key=finding_sort_key)
        redline_ids = profile.redline_rule_ids
        dimension_scores = score_from_findings(findings, redline_ids)
        has_hard = any(f.severity in ("redline", "critical") for f in findings)
        if has_hard:
            confidence = 0.9
        else:
            confidence = 0.55
            if ran_gates:
                confidence += 0.05
            if request.render_features is not None:
                confidence += 0.05
            confidence = round(min(confidence, 0.65), 4)
        capabilities = ["structure", "readability", "content_fidelity"]
        if request.render_features is not None:
            capabilities.append("render_metrics")
        notes = [
            "离线 HeuristicCritic 只做确定性结构/内容/可读性检查，"
            "不判断纯视觉审美（构图品味、色彩和谐、视觉节奏）；"
            "纯审美结论需 ReplayVisualCritic/VLM 或人工确认。"
        ]
        if not ran_gates:
            notes.append(
                "注入结构模式未运行静态门：文本溢出/重叠/对比度等仅能由 PPTX 路径门禁评估。"
            )
        if request.render_features is None:
            notes.append("未提供渲染图：空页/大片留白未评估（仅结构特征）。")
        backend = BackendInfo(
            name=self._name,
            version=_HEURISTIC_VERSION,
            kind="heuristic",
            metadata={
                "deterministic": True,
                "gate_checks": ran_gates,
                "render_metrics": request.render_features is not None,
                "slide_count": slide_count,
            },
        )
        return CriticResult(
            backend=backend,
            findings=findings,
            dimension_scores=dimension_scores,
            confidence=confidence,
            coverage=list(DIMENSIONS),
            capabilities=capabilities,
            needs_human=False,
            needs_human_reasons=[],
            capability_notes=notes,
            errors=[],
            truncated=False,
            disagreements={},
            member_backends=[],
        )

    def _page_findings(
        self,
        page: PageStructure,
        structure: DeckStructure,
        profile: Any,
    ) -> list[ReviewFinding]:
        findings: list[ReviewFinding] = []
        layout = profile.layout_constraints
        typography = profile.typography_constraints
        elements = page.elements
        slide_width = float(structure.slide_width_in)
        slide_height = float(structure.slide_height_in)
        title = _pick_title(
            page, slide_width=slide_width, slide_height=slide_height
        )

        has_text = any(element.text.strip() for element in elements)
        has_visual = any(element.kind in ("picture", "table", "chart") for element in elements)
        if not has_text and not has_visual:
            findings.append(
                _make_finding(
                    "LAYOUT005",
                    page=page.page,
                    message="页面近乎空白：没有可识别文本，也没有图片/表格/图表",
                    evidence=f"page={page.page} element_count={len(elements)}",
                )
            )

        if title is None:
            findings.append(
                _make_finding(
                    "HIER001",
                    page=page.page,
                    message="缺少可识别的页面标题",
                    evidence=f"page={page.page} text_element_count=0",
                )
            )
        else:
            title_text = title.text.strip()
            if not title_text:
                findings.append(
                    _make_finding(
                        "HIER001",
                        page=page.page,
                        element=title.element_id,
                        message="标题文本为空",
                        evidence=f"element={title.element_id}",
                    )
                )
            if len(title_text) > layout.max_title_chars:
                findings.append(
                    _make_finding(
                        "HIER004",
                        page=page.page,
                        element=title.element_id,
                        message=(
                            f"标题 {len(title_text)} 字，超出风格上限 "
                            f"{layout.max_title_chars} 字"
                        ),
                        evidence=f"element={title.element_id} chars={len(title_text)}",
                    )
                )
            title_pt = _max_font(title)
            if title_pt is not None and title_pt < typography.min_title_pt:
                findings.append(
                    _make_finding(
                        "HIER002",
                        page=page.page,
                        element=title.element_id,
                        message=(
                            f"标题字号 {title_pt:g}pt 低于风格下限 "
                            f"{typography.min_title_pt}pt"
                        ),
                        evidence=f"element={title.element_id} title_pt={title_pt:g}",
                    )
                )
            body_sizes: list[float] = []
            for element in elements:
                if element.element_id == title.element_id:
                    continue
                if not element.text.strip():
                    continue
                size = _max_font(element)
                if size is not None:
                    body_sizes.append(size)
            if body_sizes:
                body_median = float(statistics.median(body_sizes))
                if title_pt is not None and title_pt > 0 and body_median > 0:
                    ratio = title_pt / body_median
                    if ratio < typography.min_title_body_ratio:
                        findings.append(
                            _make_finding(
                                "HIER003",
                                page=page.page,
                                element=title.element_id,
                                message=(
                                    f"标题/正文层级比 {ratio:.2f} 低于风格下限 "
                                    f"{typography.min_title_body_ratio:.2f}"
                                ),
                                evidence=(
                                    f"title_pt={title_pt:g} body_median_pt={body_median:g}"
                                ),
                            )
                        )
                body_max = max(body_sizes)
                if body_max < typography.min_body_pt:
                    findings.append(
                        _make_finding(
                            "TYPO004",
                            page=page.page,
                            message=(
                                f"主体正文字号不足：非标题文本最大仅 {body_max:g}pt，"
                                f"低于风格正文下限 {typography.min_body_pt}pt"
                            ),
                            evidence=f"body_max_pt={body_max:g}",
                        )
                    )

        primitive_count = _non_background_primitives(
            elements, slide_width=slide_width, slide_height=slide_height
        )
        diagram_page = primitive_count >= int(layout.diagram_min_primitives)
        density_multiplier = (
            float(layout.diagram_density_multiplier) if diagram_page else 1.0
        )
        element_limit = int(
            math.floor(layout.max_elements_per_page * density_multiplier)
        )
        char_limit = int(
            math.floor(layout.max_text_chars_per_page * density_multiplier)
        )
        content_elements = [
            element
            for element in elements
            if element.kind in ("picture", "table", "chart")
            or len(element.text.strip()) > 2
        ]
        if len(content_elements) > element_limit:
            findings.append(
                _make_finding(
                    "LAYOUT004",
                    page=page.page,
                    message=(
                        f"单页内容元素 {len(content_elements)} 个，超出风格上限 "
                        f"{element_limit} 个"
                    ),
                    evidence=(
                        f"content_elements={len(content_elements)} "
                        f"limit={element_limit} diagram_page={str(diagram_page).lower()} "
                        f"primitives={primitive_count}"
                    ),
                )
            )
        chars = sum(len("".join(element.text.split())) for element in elements)
        if chars > char_limit:
            findings.append(
                _make_finding(
                    "DENSITY001",
                    page=page.page,
                    message=(
                        f"单页可见文本 {chars} 字，超出风格上限 "
                        f"{char_limit} 字"
                    ),
                    evidence=(
                        f"visible_chars={chars} limit={char_limit} "
                        f"diagram_page={str(diagram_page).lower()} "
                        f"primitives={primitive_count}"
                    ),
                )
            )

        # 字体显式设置 / 默认字体敷衍
        text_elements = [element for element in elements if element.text.strip()]
        explicit_families = [
            family for element in text_elements for family in element.font_families
        ]
        if text_elements and not explicit_families:
            findings.append(
                _make_finding(
                    "TYPO003",
                    page=page.page,
                    message="页面文本未显式设置字体，依赖主题/渲染器默认字体",
                    evidence=f"text_elements={len(text_elements)} explicit_fonts=0",
                )
            )
        default_element: ElementStructure | None = None
        default_family = ""
        for element in text_elements:
            for family in element.font_families:
                if _is_default_font(family):
                    default_element = element
                    default_family = family
                    break
            if default_element is not None:
                break
        if default_element is not None:
            findings.append(
                _make_finding(
                    "SLOP003",
                    page=page.page,
                    element=default_element.element_id,
                    message=f"显式使用默认字体敷衍：{default_family}",
                    evidence=(
                        f"element={default_element.element_id} font={default_family}"
                    ),
                )
            )

        # AI-slop：标题下装饰线 / 无意义色条
        underline_ids: set[str] = set()
        if title is not None:
            underline = _title_underline_candidate(
                elements, title, slide_width=slide_width
            )
            if underline is not None:
                underline_ids.add(underline.element_id)
                findings.append(
                    _make_finding(
                        "SLOP001",
                        page=page.page,
                        element=underline.element_id,
                        message="标题下方存在装饰性细横线/色条",
                        evidence=(
                            f"element={underline.element_id} under title="
                            f"{title.element_id}"
                        ),
                    )
                )
        isolated_bar = _isolated_bar_candidate(
            elements,
            slide_width=float(structure.slide_width_in),
            slide_height=float(structure.slide_height_in),
            exclude_ids=underline_ids,
        )
        if isolated_bar is not None:
            findings.append(
                _make_finding(
                    "SLOP002",
                    page=page.page,
                    element=isolated_bar.element_id,
                    message="存在与内容无关联的孤立装饰色条",
                    evidence=f"element={isolated_bar.element_id}",
                )
            )

        empty_cards = _empty_rounded_cards(elements)
        if len(empty_cards) >= 2:
            findings.append(
                _make_finding(
                    "SLOP004",
                    page=page.page,
                    element=empty_cards[0].element_id,
                    message=f"同页存在 {len(empty_cards)} 个不含文本的圆角空卡片",
                    evidence=(
                        "empty_rounded_cards="
                        + ",".join(card.element_id for card in empty_cards)
                    ),
                )
            )

        emoji_element = next(
            (element for element in elements if _EMOJI_RE.search(element.text)), None
        )
        if emoji_element is not None:
            match = _EMOJI_RE.search(emoji_element.text)
            matched = match.group(0) if match is not None else "emoji"
            findings.append(
                _make_finding(
                    "SLOP005",
                    page=page.page,
                    element=emoji_element.element_id,
                    message="页面包含 emoji 图标/表情字符",
                    evidence=f"element={emoji_element.element_id} char={matched!r}",
                )
            )

        return findings

    def _content_findings(
        self, structure: DeckStructure, contract: ContentContract
    ) -> list[ReviewFinding]:
        findings: list[ReviewFinding] = []
        visible_text = "\n".join(
            element.text
            for page in structure.pages
            for element in page.elements
        )
        for token in contract.protected_fields:
            if token not in visible_text:
                findings.append(
                    _make_finding(
                        "CONTENT001",
                        message=f"受保护字段未在页面文本中保真出现：{_snippet(token, 32)}",
                        evidence=f"missing_protected_field={_snippet(token, 48)}",
                    )
                )
        page_by_no = {page.page: page for page in structure.pages}
        for page_no in sorted(contract.expected_notes):
            expected = contract.expected_notes[page_no]
            note = page_by_no[page_no].notes
            if expected not in note:
                findings.append(
                    _make_finding(
                        "CONTENT002",
                        page=page_no,
                        message=f"期望备注内容缺失：{_snippet(expected, 32)}",
                        evidence=f"page={page_no} expected_note_missing=true",
                    )
                )
        if contract.require_notes:
            for page in structure.pages:
                if not page.notes.strip():
                    findings.append(
                        _make_finding(
                            "CONTENT003",
                            page=page.page,
                            message="页面备注为空（require_notes 已启用）",
                            evidence=f"page={page.page} notes_empty=true",
                        )
                    )
        return findings

    def _consistency_findings(
        self,
        structure: DeckStructure,
        profile: Any,
        role_map: Mapping[int, str | None],
    ) -> list[ReviewFinding]:
        findings: list[ReviewFinding] = []
        families = {
            _canonical_family(family)
            for page in structure.pages
            for element in page.elements
            for family in element.font_families
        }
        max_families = int(profile.typography_constraints.max_font_families)
        if len(families) > max_families:
            findings.append(
                _make_finding(
                    "CONSIST002",
                    message=(
                        f"全稿字体家族 {len(families)} 种，超过风格上限 {max_families} 种"
                    ),
                    evidence="families=" + ",".join(sorted(families)),
                )
            )
        roles_present = any(role is not None for role in role_map.values())
        if roles_present:
            considered = [
                page for page in structure.pages if role_map.get(page.page) == "content"
            ]
        else:
            considered = list(structure.pages)
        signatures = []
        for page in considered:
            signature = _layout_signature(page)
            if signature:
                signatures.append(signature)
        if len(signatures) >= 4:
            counts = Counter(signatures)
            most_common_signature, most_common_count = counts.most_common(1)[0]
            ratio = most_common_count / len(signatures)
            limit = float(profile.layout_constraints.max_same_layout_ratio)
            if ratio > limit:
                findings.append(
                    _make_finding(
                        "CONSIST001",
                        message=(
                            f"版式同构度过高：{most_common_count}/{len(signatures)} 页"
                            f"（{ratio:.0%}）超过风格上限 {limit:.0%}"
                        ),
                        evidence=(
                            f"repeated_layout_pages={most_common_count} "
                            f"considered_pages={len(signatures)}"
                        ),
                    )
                )
        return findings

    def _render_findings(
        self,
        render_features: RenderFeatures | None,
        structure: DeckStructure,
        role_map: Mapping[int, str | None],
    ) -> list[ReviewFinding]:
        if render_features is None:
            return []
        findings: list[ReviewFinding] = []
        slide_count = len(structure.pages)
        pages_by_no = {page.page: page for page in structure.pages}
        for page_rf in render_features.pages:
            if page_rf.page < 1 or page_rf.page > slide_count:
                raise DesignInputError(
                    f"渲染特征页码 {page_rf.page} 超出幻灯片范围 1..{slide_count}",
                    code="render_mismatch",
                )
            role = page_rf.role or role_map.get(page_rf.page)
            min_ink, max_empty = limits_for(role)
            structural_dark = (
                page_rf.page in pages_by_no
                and _structure_dark_full_bleed(
                    structure, pages_by_no[page_rf.page]
                )
            )
            structural_dark_relax = bool(
                structural_dark and not page_rf.dark_full_bleed
            )
            if page_rf.dark_full_bleed:
                max_empty = 1.01
                min_ink = min(min_ink, 0.01)
            elif structural_dark:
                # Dark full-bleed pages: background is an element, so judge them
                # against a dark-page ink floor calibrated on NATIVE-001
                # (11.5%-14.8% ink on real dark pages); truly empty dark pages
                # still fail below 5%.
                max_empty = 1.01
                min_ink = min(min_ink, _DARK_STRUCTURE_MIN_INK)
            empty_flag = page_rf.empty_page is True
            below_dark_floor = (
                structural_dark_relax
                and page_rf.ink_ratio is not None
                and page_rf.ink_ratio >= min_ink
            )
            if empty_flag and not below_dark_floor:
                if page_rf.ink_ratio is not None:
                    message = f"疑似空页：非背景像素仅 {page_rf.ink_ratio:.1%}"
                    evidence = f"ink_ratio={page_rf.ink_ratio:.4f} gate_empty_page=true"
                else:
                    message = "疑似空页：渲染门判定墨迹不足"
                    evidence = "gate_empty_page=true"
                findings.append(
                    _make_finding(
                        "VISUAL001",
                        page=page_rf.page,
                        message=message,
                        evidence=evidence,
                    )
                )
            elif (
                not empty_flag
                and page_rf.empty_page is None
                and page_rf.ink_ratio is not None
                and page_rf.ink_ratio < min_ink
            ):
                findings.append(
                    _make_finding(
                        "VISUAL001",
                        page=page_rf.page,
                        message=(
                            f"疑似空页：非背景像素仅 {page_rf.ink_ratio:.1%}"
                            f"（下限 {min_ink:.0%}）"
                        ),
                        evidence=(
                            f"ink_ratio={page_rf.ink_ratio:.4f} min_ink={min_ink:.2f}"
                        ),
                    )
                )
            if page_rf.excess_whitespace is True and not structural_dark_relax:
                if page_rf.max_empty_ratio is not None:
                    message = (
                        f"存在大片留白：最大空白块占 {page_rf.max_empty_ratio:.1%}"
                    )
                    evidence = (
                        f"max_empty_ratio={page_rf.max_empty_ratio:.4f} "
                        "gate_excess_whitespace=true"
                    )
                else:
                    message = "存在大片留白：渲染门判定空白块超限"
                    evidence = "gate_excess_whitespace=true"
                findings.append(
                    _make_finding(
                        "VISUAL002",
                        page=page_rf.page,
                        message=message,
                        evidence=evidence,
                    )
                )
            elif (
                page_rf.excess_whitespace is None
                and page_rf.max_empty_ratio is not None
                and page_rf.max_empty_ratio > max_empty
            ):
                findings.append(
                    _make_finding(
                        "VISUAL002",
                        page=page_rf.page,
                        message=(
                            f"存在大片留白：最大空白块占 {page_rf.max_empty_ratio:.1%}"
                            f"（上限 {max_empty:.0%}）"
                        ),
                        evidence=(
                            f"max_empty_ratio={page_rf.max_empty_ratio:.4f} "
                            f"max_empty={max_empty:.2f}"
                        ),
                    )
                )
        return findings


class ReplayVisualCritic:
    """离线回放 VLM/专家评审响应；严格校验，错误显式失败。"""

    name = "replay_visual"

    def __init__(
        self,
        *,
        response: Mapping[str, Any] | None = None,
        response_path: str | Path | None = None,
    ) -> None:
        if (response is None) == (response_path is None):
            raise ValueError("必须且只能提供 response 或 response_path 之一")
        if response_path is not None:
            path = Path(response_path)
            if not path.is_file():
                raise ReplayError("replay_missing_file", "replay 响应文件不存在")
            try:
                raw_bytes = path.read_bytes()
            except OSError as exc:
                raise ReplayError("replay_missing_file", "replay 响应文件无法读取") from exc
            try:
                data = json.loads(raw_bytes.decode("utf-8"))
            except (UnicodeDecodeError, json.JSONDecodeError) as exc:
                raise ReplayError(
                    "replay_invalid_json", "replay 响应不是合法 UTF-8 JSON"
                ) from exc
            sha = hashlib.sha256(raw_bytes).hexdigest()
        else:
            data = response
            if not isinstance(data, Mapping):
                raise ReplayError("replay_invalid_json", "replay 响应顶层必须是对象")
            try:
                canonical = json.dumps(
                    dict(data),
                    ensure_ascii=False,
                    sort_keys=True,
                    separators=(",", ":"),
                    allow_nan=False,
                )
            except (TypeError, ValueError) as exc:
                raise ReplayError("replay_invalid_json", "replay 响应不可序列化为 JSON") from exc
            sha = hashlib.sha256(canonical.encode("utf-8")).hexdigest()
        if not isinstance(data, Mapping):
            raise ReplayError("replay_invalid_json", "replay 响应顶层必须是对象")
        self._parse(data, sha)

    @classmethod
    def from_file(cls, path: str | Path) -> ReplayVisualCritic:
        return cls(response_path=path)

    @classmethod
    def from_dict(cls, response: Mapping[str, Any]) -> ReplayVisualCritic:
        return cls(response=response)

    def critique(self, request: ReviewRequest) -> CriticResult:
        if (
            self._input_sha256 is not None
            and request.input_sha256 is not None
            and self._input_sha256 != request.input_sha256
        ):
            raise ReplayError(
                "replay_input_mismatch",
                "replay 响应绑定的输入 sha 与当前输入不一致",
            )
        if request.structure is not None:
            slide_count = len(request.structure.pages)
            for finding in self._findings:
                if finding.page is not None and finding.page > slide_count:
                    raise ReplayError(
                        "replay_unknown_finding",
                        f"finding 页码 {finding.page} 超出幻灯片数 {slide_count}",
                    )
        return CriticResult(
            backend=self._backend,
            findings=list(self._findings),
            dimension_scores=dict(self._scores),
            confidence=self._confidence,
            coverage=list(DIMENSIONS),
            capabilities=list(self._capabilities),
            needs_human=self._needs_human,
            needs_human_reasons=list(self._needs_human_reasons),
            capability_notes=[
                "离线 Replay 响应是静态快照：只复现已捕获的专家/VLM 评审结果，"
                "不提供实时视觉推理。"
            ],
            errors=[],
            truncated=False,
            disagreements={},
            member_backends=[],
        )

    def _parse(self, data: Mapping[str, Any], sha: str) -> None:
        if data.get("timed_out") is True:
            raise ReplayError("replay_timeout", "replay 响应标记为超时")
        status = data.get("status")
        error_obj = data.get("error")
        if status == "timeout":
            raise ReplayError("replay_timeout", "replay 响应状态为 timeout")
        if status == "truncated" or data.get("truncated") is True:
            raise ReplayError("replay_truncated", "replay 响应被截断，拒绝形成完整评审")
        if status == "error":
            hint = ""
            if isinstance(error_obj, Mapping):
                hint = str(error_obj.get("code", ""))
            elif error_obj is not None:
                hint = str(error_obj)
            if "timeout" in hint.lower():
                raise ReplayError("replay_timeout", "replay 响应错误类型为 timeout")
            raise ReplayError("replay_error", f"replay 响应状态为 error（{hint or 'unknown'}）")
        if error_obj is not None:
            hint = str(error_obj)
            if "timeout" in hint.lower():
                raise ReplayError("replay_timeout", "replay 响应包含 timeout 错误")
            raise ReplayError("replay_error", "replay 响应包含错误信息")
        for key in (
            "schema_version",
            "status",
            "critic",
            "confidence",
            "dimension_scores",
            "findings",
        ):
            if key not in data:
                raise ReplayError("replay_missing_field", f"缺少字段 {key}")
        schema_version = data["schema_version"]
        if isinstance(schema_version, bool) or not isinstance(schema_version, int):
            raise ReplayError("replay_invalid_field", "schema_version 必须是整数")
        if schema_version != REPLAY_SCHEMA_VERSION:
            raise ReplayError(
                "replay_unsupported_schema",
                f"不支持的 replay schema_version={schema_version}",
            )
        if status != "ok":
            raise ReplayError("replay_invalid_status", f"未知 replay 状态 {status!r}")

        critic = data["critic"]
        if not isinstance(critic, Mapping):
            raise ReplayError("replay_invalid_field", "critic 必须是对象")
        for key in ("name", "version"):
            if key not in critic:
                raise ReplayError("replay_missing_field", f"缺少字段 critic.{key}")
            if not isinstance(critic[key], str) or not critic[key].strip():
                raise ReplayError("replay_invalid_field", f"critic.{key} 必须是非空字符串")
        critic_kind = critic.get("kind", "vlm_replay")
        if not isinstance(critic_kind, str) or not critic_kind.strip():
            raise ReplayError("replay_invalid_field", "critic.kind 必须是非空字符串")

        confidence_raw = data["confidence"]
        if (
            isinstance(confidence_raw, bool)
            or not isinstance(confidence_raw, (int, float))
            or not math.isfinite(float(confidence_raw))
            or not 0.0 <= float(confidence_raw) <= 1.0
        ):
            raise ReplayError("replay_invalid_field", "confidence 必须是 0..1 的有限数值")
        confidence = round(float(confidence_raw), 4)

        scores_raw = data["dimension_scores"]
        if not isinstance(scores_raw, Mapping):
            raise ReplayError("replay_invalid_field", "dimension_scores 必须是对象")
        for dim in scores_raw:
            if dim not in DIMENSIONS:
                raise ReplayError(
                    "replay_invalid_field", f"dimension_scores 包含未知维度 {dim!r}"
                )
        scores: dict[str, float] = {}
        for dim in DIMENSIONS:
            if dim not in scores_raw:
                raise ReplayError(
                    "replay_missing_field", f"缺少字段 dimension_scores.{dim}"
                )
            value = scores_raw[dim]
            if (
                isinstance(value, bool)
                or not isinstance(value, (int, float))
                or not math.isfinite(float(value))
                or not 0.0 <= float(value) <= 100.0
            ):
                raise ReplayError(
                    "replay_invalid_field",
                    f"dimension_scores.{dim} 必须是 0..100 的有限数值",
                )
            scores[dim] = round(float(value), 2)

        raw_findings = data["findings"]
        if not isinstance(raw_findings, list):
            raise ReplayError("replay_invalid_field", "findings 必须是数组")
        required_fields = (
            "severity",
            "dimension",
            "rule_id",
            "page",
            "element",
            "evidence",
            "message",
            "actionable_fix",
        )
        findings: list[ReviewFinding] = []
        for idx, item in enumerate(raw_findings):
            if not isinstance(item, Mapping):
                raise ReplayError("replay_invalid_field", f"findings[{idx}] 必须是对象")
            for key in required_fields:
                if key not in item:
                    raise ReplayError(
                        "replay_missing_field", f"findings[{idx}] 缺少字段 {key}"
                    )
            rule_id = item["rule_id"]
            if not isinstance(rule_id, str) or rule_id not in KNOWN_RULE_IDS:
                raise ReplayError(
                    "replay_unknown_finding",
                    f"findings[{idx}] 含未知规则码 {rule_id!r}",
                )
            info = RULE_CATALOG[rule_id]
            dimension = item["dimension"]
            if not isinstance(dimension, str) or dimension not in DIMENSIONS:
                raise ReplayError(
                    "replay_invalid_field", f"findings[{idx}].dimension 非法"
                )
            if dimension != info.dimension:
                raise ReplayError(
                    "replay_invalid_field",
                    f"findings[{idx}].dimension={dimension!r} 与规则 {rule_id} "
                    f"维度 {info.dimension!r} 不一致",
                )
            severity = item["severity"]
            if not isinstance(severity, str) or severity not in SEVERITIES:
                raise ReplayError(
                    "replay_invalid_field", f"findings[{idx}].severity 非法"
                )
            page = item["page"]
            if page is not None and (
                isinstance(page, bool) or not isinstance(page, int) or page < 1
            ):
                raise ReplayError(
                    "replay_invalid_field", f"findings[{idx}].page 必须是正整数或 null"
                )
            element = item["element"]
            if element is not None and (
                not isinstance(element, str) or not element.strip()
            ):
                raise ReplayError(
                    "replay_invalid_field",
                    f"findings[{idx}].element 必须是非空字符串或 null",
                )
            evidence = item["evidence"]
            if not isinstance(evidence, str):
                raise ReplayError(
                    "replay_invalid_field", f"findings[{idx}].evidence 必须是字符串"
                )
            message = item["message"]
            if not isinstance(message, str) or not message.strip():
                raise ReplayError(
                    "replay_invalid_field", f"findings[{idx}].message 必须是非空字符串"
                )
            fix = item["actionable_fix"]
            if not isinstance(fix, str) or not fix.strip():
                raise ReplayError(
                    "replay_invalid_field",
                    f"findings[{idx}].actionable_fix 必须是非空字符串",
                )
            findings.append(
                ReviewFinding(
                    severity=severity,
                    dimension=dimension,
                    rule_id=rule_id,
                    message=redact_paths(message),
                    actionable_fix=redact_paths(fix),
                    page=page,
                    element=None if element is None else redact_paths(element),
                    evidence=redact_paths(evidence),
                )
            )

        capabilities_raw = data.get("capabilities", ["visual_aesthetics", "visual_craft"])
        if (
            not isinstance(capabilities_raw, list)
            or not capabilities_raw
            or any(not isinstance(cap, str) or not cap.strip() for cap in capabilities_raw)
        ):
            raise ReplayError("replay_invalid_field", "capabilities 必须是非空字符串数组")
        needs_human = data.get("needs_human", False)
        if not isinstance(needs_human, bool):
            raise ReplayError("replay_invalid_field", "needs_human 必须是布尔值")
        reasons_raw = data.get("needs_human_reasons", [])
        if not isinstance(reasons_raw, list) or any(
            not isinstance(reason, str) or not reason.strip() for reason in reasons_raw
        ):
            raise ReplayError("replay_invalid_field", "needs_human_reasons 必须是字符串数组")
        metadata_raw = data.get("metadata", {})
        if not isinstance(metadata_raw, Mapping):
            raise ReplayError("replay_invalid_field", "metadata 必须是对象")
        try:
            metadata = sanitize_json_value(dict(metadata_raw), "metadata")
        except DesignValidationError as exc:
            raise ReplayError("replay_invalid_field", f"metadata 非法：{exc.message}") from exc
        input_sha = data.get("input_sha256")
        if input_sha is not None:
            if not isinstance(input_sha, str) or not _SHA256_RE.match(input_sha):
                raise ReplayError(
                    "replay_invalid_field", "input_sha256 必须是 64 位小写十六进制"
                )
        request_id = data.get("request_id")
        if request_id is not None and (
            not isinstance(request_id, str) or not request_id.strip()
        ):
            raise ReplayError("replay_invalid_field", "request_id 必须是非空字符串")
        summary = data.get("summary")
        if summary is not None and not isinstance(summary, str):
            raise ReplayError("replay_invalid_field", "summary 必须是字符串")

        self._findings = tuple(findings)
        self._scores = scores
        self._confidence = confidence
        self._capabilities = sorted({cap.strip() for cap in capabilities_raw})
        self._needs_human = needs_human
        self._needs_human_reasons = [redact_paths(reason) for reason in reasons_raw]
        self._input_sha256 = input_sha
        backend_metadata: dict[str, Any] = {
            "replay_sha256": sha,
            "schema_version": schema_version,
            "status": "ok",
            "critic_kind": critic_kind,
        }
        if request_id is not None:
            backend_metadata["request_id"] = redact_paths(request_id)
        if input_sha is not None:
            backend_metadata["input_sha256"] = input_sha
        if summary is not None:
            backend_metadata["summary"] = redact_paths(summary)
        if metadata:
            backend_metadata["replay_metadata"] = metadata
        self._backend = BackendInfo(
            name=redact_paths(str(critic["name"]).strip()),
            version=redact_paths(str(critic["version"]).strip()),
            kind="replay",
            metadata=backend_metadata,
        )


class CompositeCritic:
    """组合多个 critic：合并分数/findings；失败/截断/分歧显式降级，不伪造 pass。"""

    def __init__(
        self,
        critics: Sequence[VisualCritic],
        *,
        weights: Sequence[float] | None = None,
        name: str = "composite",
    ) -> None:
        if not isinstance(name, str) or not name.strip():
            raise ValueError("critic name 必须是非空字符串")
        critic_list = list(critics)
        if not critic_list:
            raise ValueError("CompositeCritic 至少需要一个 critic")
        if weights is not None:
            weight_list = list(weights)
            if len(weight_list) != len(critic_list):
                raise ValueError("weights 数量必须与 critics 一致")
            resolved_weights: list[float] = []
            for idx, weight in enumerate(weight_list):
                if isinstance(weight, bool) or not isinstance(weight, (int, float)):
                    raise ValueError(f"weights[{idx}] 必须是数值")
                value = float(weight)
                if not math.isfinite(value) or value <= 0.0:
                    raise ValueError(f"weights[{idx}] 必须是正有限数")
                resolved_weights.append(value)
        else:
            resolved_weights = [1.0] * len(critic_list)
        self._critics = tuple(critic_list)
        self._weights = tuple(resolved_weights)
        self._name = name.strip()

    @property
    def name(self) -> str:
        return self._name

    def critique(self, request: ReviewRequest) -> CriticResult:
        successes: list[tuple[float, CriticResult]] = []
        errors: list[str] = []
        member_statuses: list[dict[str, Any]] = []
        for idx, critic in enumerate(self._critics):
            label = self._critic_label(critic)
            weight = self._weights[idx]
            try:
                result = critic.critique(request)
            except CriticError as exc:
                code = getattr(exc, "code", "critic_error")
                detail = redact_paths(str(exc))
                errors.append(detail)
                member_statuses.append(
                    {"name": label, "status": "failed", "code": code}
                )
                continue
            except TimeoutError as exc:
                detail = redact_paths(f"{label}: timeout: {exc}")
                errors.append(detail)
                member_statuses.append(
                    {"name": label, "status": "failed", "code": "timeout"}
                )
                continue
            if not isinstance(result, CriticResult):
                raise DesignInputError(
                    f"critic {label} 返回类型必须是 CriticResult", code="invalid_critic_result"
                )
            successes.append((weight, result))
            member_statuses.append({"name": label, "status": "ok"})
        backend = BackendInfo(
            name=self._name,
            version=_COMPOSITE_VERSION,
            kind="composite",
            metadata={
                "members": member_statuses,
                "weights": list(self._weights),
                "successful": len(successes),
                "failed": len(errors),
            },
        )
        if not successes:
            return CriticResult(
                backend=backend,
                findings=[],
                dimension_scores={},
                confidence=0.0,
                coverage=[],
                capabilities=[],
                needs_human=True,
                needs_human_reasons=["所有评审器均失败，无法形成有效评审"],
                capability_notes=[],
                errors=errors,
                truncated=True,
                disagreements={},
                member_backends=[],
            )

        dimension_scores: dict[str, float] = {}
        dimension_values: dict[str, list[float]] = {dim: [] for dim in DIMENSIONS}
        for dim in DIMENSIONS:
            weighted: list[tuple[float, float]] = []
            for weight, result in successes:
                if dim in result.dimension_scores:
                    weighted.append((weight, result.dimension_scores[dim]))
            if weighted:
                weight_sum = sum(weight for weight, _ in weighted)
                score = sum(weight * value for weight, value in weighted) / weight_sum
                dimension_scores[dim] = round(min(100.0, max(0.0, score)), 2)
                dimension_values[dim] = [value for _, value in weighted]

        disagreements: dict[str, float] = {}
        disagreement_reasons: list[str] = []
        spread_limit = float(request.profile.thresholds.disagreement_spread)
        for dim in DIMENSIONS:
            dim_values = dimension_values[dim]
            if len(dim_values) >= 2:
                spread = round(max(dim_values) - min(dim_values), 2)
                if spread > 0:
                    disagreements[dim] = spread
                if spread > spread_limit:
                    disagreement_reasons.append(
                        f"评审器分歧：{dim} 分数跨度 {spread:.2f} 超过阈值 "
                        f"{spread_limit:.2f}"
                    )

        findings_by_key: dict[tuple[Any, ...], ReviewFinding] = {}
        for _weight, result in successes:
            for finding in result.findings:
                key = (
                    finding.severity,
                    finding.dimension,
                    finding.rule_id,
                    finding.page,
                    finding.element,
                    finding.evidence,
                    finding.message,
                    finding.actionable_fix,
                )
                findings_by_key.setdefault(key, finding)
        findings = sorted(findings_by_key.values(), key=finding_sort_key)

        weight_sum = sum(weight for weight, _ in successes)
        confidence = (
            sum(weight * result.confidence for weight, result in successes) / weight_sum
        )
        if errors:
            confidence = min(confidence, 0.5)
        confidence = round(confidence, 4)

        capabilities = sorted(
            {
                capability
                for _weight, result in successes
                for capability in result.capabilities
            }
        )
        coverage_set = {
            dim
            for _weight, result in successes
            for dim in result.coverage
            if dim in DIMENSIONS
        }
        coverage = [dim for dim in DIMENSIONS if dim in coverage_set]

        reasons: list[str] = []
        for _weight, result in successes:
            if result.needs_human:
                if result.needs_human_reasons:
                    reasons.extend(result.needs_human_reasons)
                else:
                    reasons.append(f"{result.backend.name} 要求人工确认")
            else:
                reasons.extend(result.needs_human_reasons)
        if errors:
            reasons.append("部分评审器失败，评审结果不完整")
        reasons.extend(disagreement_reasons)
        min_confidence = float(request.profile.thresholds.min_confidence)
        low_confidence = confidence < min_confidence
        if low_confidence:
            reasons.append(
                f"置信度 {confidence:.2f} 低于阈值 {min_confidence:.2f}"
            )
        deduped_reasons: list[str] = []
        for reason in reasons:
            if reason not in deduped_reasons:
                deduped_reasons.append(reason)
        needs_human = (
            bool(errors)
            or bool(disagreement_reasons)
            or low_confidence
            or any(
                result.needs_human or result.needs_human_reasons
                for _weight, result in successes
            )
        )
        if needs_human and not deduped_reasons:
            deduped_reasons.append("评审器要求人工确认")

        notes: list[str] = []
        for _weight, result in successes:
            for note in result.capability_notes:
                if note not in notes:
                    notes.append(note)
        truncated = bool(errors) or any(result.truncated for _weight, result in successes)

        return CriticResult(
            backend=backend,
            findings=findings,
            dimension_scores=dimension_scores,
            confidence=confidence,
            coverage=coverage,
            capabilities=capabilities,
            needs_human=needs_human,
            needs_human_reasons=deduped_reasons,
            capability_notes=notes,
            errors=errors,
            truncated=truncated,
            disagreements=disagreements,
            member_backends=[result.backend for _weight, result in successes],
        )

    @staticmethod
    def _critic_label(critic: VisualCritic) -> str:
        try:
            label = critic.name
        except Exception:
            label = type(critic).__name__
        if not isinstance(label, str) or not label.strip():
            label = type(critic).__name__
        return label.strip()
