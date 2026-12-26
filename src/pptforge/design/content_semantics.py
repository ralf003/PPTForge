"""AESTH-010：PPTX 内容层语义去噪、空间聚类与容量重建。

输入是逐段落文本单元（含字号与源形状几何），输出 STYLE-002 语义元素：
封面/正文标题沿用上游选择；正文按源形状、空间邻近、字号层级与列表标记
聚合为卡片/要点/统计/时间线/结论带，并去除页码、页脚、重复页眉、孤立
编号与装饰符号。无法可靠合并或超量的内容完整保留在 SlideSpec.notes 的
原文归档中，并输出脱敏的结构化统计/警告（不含源正文）。

可选 LLM 语义重构仅通过显式参数 ``semantic_llm=True``（或调用方 CLI flag）开启，
后端使用 ``roles.llm.OpenAICompatibleBackend``（PPTFORGE_LLM_* 环境变量仅作显式启用后的端点配置）；
默认完全离线确定性；LLM 输出经严格 schema/容量/事实保留校验，不通过
即回退确定性结果并记录固定原因码。不写密钥、不落 prompt/正文到报告。
"""

from __future__ import annotations

import json
import math
import os
import re
import unicodedata
from collections import Counter
from collections.abc import Mapping, Sequence
from dataclasses import dataclass, field
from typing import Any

from pptforge.design.errors import DesignValidationError
from pptforge.design.html_template import LabelValue, SlideElement

SEMANTIC_SCHEMA_VERSION = 1
SEMANTIC_ENGINE_VERSION = "1.0.0"
MAX_PAGE_BLOCKS = 6
MAX_CARDS = 6
MAX_BULLETS = 4
MAX_ITEM_CHARS = 300
MAX_CALLOUT_CHARS = 360
MAX_TITLE_CHARS = 120
MAX_ARCHIVE_LINES = 120
MAX_ARCHIVE_CHARS = 6000
MAX_LLM_PROMPT_CHARS = 9000

_NOISE_PAGE_PATTERNS: tuple[re.Pattern[str], ...] = (
    re.compile(r"^\d{1,3}\s*[/／]\s*\d{1,3}$"),
    re.compile(r"^第\s*\d{1,3}\s*页$"),
    re.compile(r"^(?:page|p\.?)\s*\d{1,3}(?:\s*[/／]\s*\d{1,3})?$", re.IGNORECASE),
)
_SHORT_NUMBER_RE = re.compile(r"^(?:[0-3]?\d|0\d{1,3})$")
_PAGE_NUMBER_FULL_RE = re.compile(r"^\d{1,3}\s*[/／]\s*\d{1,3}$")
_LIST_MARKER_RE = re.compile(r"^\s*(?:[·•●▪◦‣]+|[-–—*]\s+)\s*")
_PAIR_RE = re.compile(r"^([^：:\n]{1,24}?)\s*[：:]\s*(.+)$")
_SENTENCE_PUNCT_RE = re.compile(r"[。！？!?，,；;]")
_SENTENCE_END_RE = re.compile(r"[。！？!?]$")
_CONTINUATION_START_RE = re.compile(r"^[，。、；：）)\]】,;:.!?]")
_FRAGMENT_END_RE = re.compile(r"[：:，,、]$")
_HEADING_NUMBER_RE = re.compile(
    r"^(?:[①-⑳]|第[一二三四五六七八九十\d]+[步章节部分]|Tier\s*\d|Phase\s*\d)",
    re.IGNORECASE,
)
_DATE_LABEL_RE = re.compile(
    r"^(?:\d{4}(?:\s*[-/年.]\s*\d{1,2})?(?:\s*Q[1-4])?|\d{4}\s*Q[1-4]|Q[1-4]|Phase\s*\d|阶段\s*\d|Tier\s*\d)$",
    re.IGNORECASE,
)
_NUMBER_TOKEN_RE = re.compile(
    r"\d+(?:[.,:]\d+)*(?:[%％]|(?:MB|GB|KB|TB|ms|s|分钟|小时|步|个|倍|万|亿))?"
)
_CITATION_TOKEN_RE = re.compile(r"\[(?:\d+|[A-Za-z]+)\]")
_TERM_TOKEN_RE = re.compile(
    r"(?:[A-Z]{2,}|[A-Z][a-z]+(?:[A-Z][a-z]*)*|[a-z]+(?:[A-Z][A-Za-z]*)+|"
    r"/[A-Za-z0-9_./-]+|https?://[^\s，。；]+|[A-Za-z0-9_.-]+\.[A-Za-z]{2,}|"
    r"[A-Za-z][A-Za-z0-9_]*(?:[:/][A-Za-z0-9_./{}-]+)+)"
)
_TERM_STOPWORDS = frozenset(
    {"the", "and", "for", "with", "from", "that", "this", "are", "was", "were", "not", "but"}
)


@dataclass(frozen=True)
class SemanticUnit:
    """一个源段落文本单元（带几何与字号，供去噪/聚类）。"""

    element_id: str
    source_kind: str
    order: int
    paragraph_index: int
    text: str
    size: float
    left: float
    top: float
    width: float = 0.0
    height: float = 0.0
    bullet_marked: bool = False


@dataclass(frozen=True)
class NoiseProfile:
    """整稿重复页眉/页脚文本（规范化后）集合。"""

    repeated_texts: frozenset[str] = frozenset()
    repeated_counts: Mapping[str, int] = field(default_factory=dict)


@dataclass
class CleanedSlide:
    """单页去噪结果（保留原文行用于 notes 归档）。"""

    kept: list[SemanticUnit] = field(default_factory=list)
    skipped_counts: dict[str, int] = field(default_factory=dict)
    duplicate_count: int = 0
    raw_lines: list[str] = field(default_factory=list)


@dataclass
class SemanticSlide:
    """单页语义重建结果（可直接转为 SlideSpec 内容元素与脱敏统计）。"""

    elements: tuple[SlideElement, ...] = ()
    title: str = ""
    kicker: str = ""
    role_hint: str = ""
    block_counts: dict[str, int] = field(default_factory=dict)
    stats: dict[str, Any] = field(default_factory=dict)
    warnings: tuple[str, ...] = ()
    archive_lines: tuple[str, ...] = ()
    needs_archive: bool = False
    overflow_count: int = 0


def _norm_text(text: str) -> str:
    return re.sub(r"\s+", " ", text).strip()


def _compact(text: str) -> str:
    return re.sub(r"\s+", "", unicodedata.normalize("NFKC", text)).casefold()


def _is_edge_band(unit: SemanticUnit, slide_height: float) -> bool:
    if slide_height <= 0 or unit.top >= 1e8:
        return False
    if unit.height <= 0 or unit.height > 0.45:
        return False
    if unit.size <= 0 or unit.size > 12.0:
        return False
    top_ratio = unit.top / slide_height
    bottom_ratio = (unit.top + unit.height) / slide_height
    return top_ratio <= 0.13 or bottom_ratio >= 0.87 or top_ratio >= 0.82


def build_noise_profile(
    slides: Sequence[Sequence[SemanticUnit]],
    *,
    slide_width: float,
    slide_height: float,
) -> NoiseProfile:
    """识别跨多页、位于页眉/页脚边带的重复文本。"""
    del slide_width
    if len(slides) < 2:
        return NoiseProfile()
    counts: Counter[str] = Counter()
    for units in slides:
        seen: set[str] = set()
        for unit in units:
            if not _is_edge_band(unit, slide_height):
                continue
            key = _norm_text(unit.text)
            if len(key) < 2 or key in seen:
                continue
            seen.add(key)
            counts[key] += 1
    threshold = max(2, math.ceil(len(slides) * 0.5))
    repeated = frozenset(key for key, count in counts.items() if count >= threshold)
    return NoiseProfile(
        repeated_texts=repeated,
        repeated_counts={key: counts[key] for key in sorted(repeated)},
    )


def _is_page_number(text: str) -> bool:
    candidate = text.strip()
    if any(pattern.match(candidate) for pattern in _NOISE_PAGE_PATTERNS):
        return True
    if _PAGE_NUMBER_FULL_RE.match(candidate):
        return True
    if _SHORT_NUMBER_RE.match(candidate):
        return True
    return False


def _is_isolated_number(unit: SemanticUnit, slide_index: int, slide_height: float) -> bool:
    candidate = unit.text.strip()
    if not re.fullmatch(r"\d{1,3}", candidate):
        return False
    edge = _is_edge_band(unit, slide_height)
    leading_zero = candidate.startswith("0") and len(candidate) > 1
    matches_page = candidate == str(slide_index)
    return edge or leading_zero or (matches_page and edge)


def clean_slide_units(
    units: Sequence[SemanticUnit],
    *,
    slide_index: int,
    profile: NoiseProfile,
    slide_width: float,
    slide_height: float,
) -> CleanedSlide:
    """去噪 + 列表标记归一 + 页内去重（保留原文行归档）。"""
    del slide_width
    skipped: Counter[str] = Counter()
    kept: list[SemanticUnit] = []
    raw_lines: list[str] = []
    seen_shape_text: set[tuple[str, str]] = set()
    duplicate_count = 0
    for unit in units:
        text = unit.text.strip()
        if not text:
            continue
        normalized_key = _norm_text(text)
        if normalized_key in profile.repeated_texts and _is_edge_band(unit, slide_height):
            skipped["repeated_header_footer"] += 1
            raw_lines.append(text)
            continue
        if _is_page_number(text) and _is_edge_band(unit, slide_height):
            skipped["page_number"] += 1
            raw_lines.append(text)
            continue
        if _is_isolated_number(unit, slide_index, slide_height):
            skipped["isolated_number"] += 1
            raw_lines.append(text)
            continue
        has_word = bool(re.search(r"[\w\u4e00-\u9fff]", text))
        has_code_punct = bool(re.search(r"[{}\[\]();=<>]", text))
        if not has_word and not has_code_punct:
            skipped["decorative_symbol"] += 1
            raw_lines.append(text)
            continue
        cleaned = text
        bullet_marked = unit.bullet_marked or bool(_LIST_MARKER_RE.match(cleaned))
        while _LIST_MARKER_RE.match(cleaned):
            cleaned = _LIST_MARKER_RE.sub("", cleaned, count=1).strip()
        if not cleaned:
            skipped["decorative_symbol"] += 1
            raw_lines.append(text)
            continue
        dedupe_key = (unit.element_id, _compact(cleaned))
        if not dedupe_key[1]:
            skipped["decorative_symbol"] += 1
            raw_lines.append(text)
            continue
        if dedupe_key in seen_shape_text:
            duplicate_count += 1
            raw_lines.append(text)
            continue
        seen_shape_text.add(dedupe_key)
        raw_lines.append(text)
        kept.append(
            SemanticUnit(
                element_id=unit.element_id,
                source_kind=unit.source_kind,
                order=unit.order,
                paragraph_index=unit.paragraph_index,
                text=cleaned,
                size=unit.size,
                left=unit.left,
                top=unit.top,
                width=unit.width,
                height=unit.height,
                bullet_marked=bullet_marked,
            )
        )
    return CleanedSlide(
        kept=kept,
        skipped_counts=dict(sorted(skipped.items())),
        duplicate_count=duplicate_count,
        raw_lines=raw_lines,
    )


def is_llm_enabled(explicit: bool | None) -> bool:
    return bool(explicit) if explicit is not None else False


def resolve_llm_backend(
    explicit_backend: Any | None, *, enabled: bool
) -> tuple[Any | None, str | None]:
    """返回 (backend, error_code)；未启用或未配置时不联网。"""
    if not enabled:
        return None, None
    if explicit_backend is not None:
        return explicit_backend, None
    if not (os.environ.get("PPTFORGE_LLM_BASE_URL") and os.environ.get("PPTFORGE_LLM_MODEL")):
        return None, "llm_unavailable"
    try:
        from pptforge.roles.llm import default_backend

        return default_backend(), None
    except Exception:
        return None, "llm_unavailable"


def _join_parts(parts: Sequence[str], sep: str = "；") -> str:
    out: list[str] = []
    seen: set[str] = set()
    for part in parts:
        cleaned = part.strip()
        if not cleaned:
            continue
        key = _compact(cleaned)
        if key in seen:
            continue
        seen.add(key)
        out.append(cleaned)
    joined = ""
    for part in out:
        if not joined:
            joined = part
            continue
        if sep == "；" and _SENTENCE_END_RE.search(joined.rstrip()):
            joined = f"{joined.rstrip()} {part}"
        else:
            joined = f"{joined}{sep}{part}"
    return joined


def _join_fragments(left: str, right: str) -> str:
    left = left.rstrip()
    right = right.lstrip()
    if not left:
        return right
    if not right:
        return left
    if re.search(r"[A-Za-z0-9)]$", left) and re.search(r"^[A-Za-z0-9]", right):
        return f"{left} {right}"
    if re.search(r"[）】\]】]$", left) and re.search(r"^[A-Za-z0-9]", right):
        return f"{left} {right}"
    return f"{left}{right}"


def _split_long_text(text: str, limit: int = MAX_ITEM_CHARS) -> list[str]:
    if len(text) <= limit:
        return [text]
    pieces: list[str] = []
    for line in text.split("\n"):
        line = line.strip()
        if not line:
            continue
        if len(line) <= limit:
            pieces.append(line)
            continue
        segments = re.split(r"(?<=[。！？!?；;，,])", line)
        buffer = ""
        for segment in segments:
            segment = segment.strip()
            if not segment:
                continue
            if len(segment) > limit:
                if buffer:
                    pieces.append(buffer)
                    buffer = ""
                for start in range(0, len(segment), limit):
                    pieces.append(segment[start : start + limit])
                continue
            if buffer and len(buffer) + len(segment) > limit:
                pieces.append(buffer)
                buffer = segment
            else:
                buffer = _join_fragments(buffer, segment)
        if buffer:
            pieces.append(buffer)
    chunks: list[str] = []
    current = ""
    for piece in pieces or [text]:
        if not current:
            current = piece
            continue
        if len(current) + len(piece) + 1 <= limit:
            current = f"{current}\n{piece}" if "\n" in text else _join_fragments(current, piece)
        else:
            chunks.append(current)
            current = piece
    if current:
        chunks.append(current)
    return chunks or [text[:limit]]


def _is_metric_paragraph(text: str) -> bool:
    candidate = text.strip()
    if not candidate or len(candidate) > 24:
        return False
    if not re.search(r"\d", candidate):
        return False
    stripped = re.sub(
        r"[\d\s.,%％+\-−×xX/()（）个步倍万亿分钟小时秒年月日MBGBKBTBmsQq]",
        "",
        candidate,
    )
    return len(stripped) <= 2


def _strong_code_line(line: str) -> bool:
    candidate = line.strip()
    if not candidate:
        return False
    if candidate.startswith(("//", "#", "/*", "*", "{", "}", "}")):
        return True
    if re.match(
        r"^(?:pub\s|fn\s|use\s|struct\s|enum\s|impl\s|def\s|class\s|import\s|from\s|"
        r"const\s|let\s|var\s|return\s|\.\w+\s*\(|[-A-Za-z_][\w.-]*\s*:\s)",
        candidate,
    ):
        return True
    if any(marker in candidate for marker in ("::", "=>", "->", "{", "};")):
        return True
    if candidate.endswith((";", "{", "}")) and not re.search(r"[\u4e00-\u9fff]", candidate):
        return True
    if re.match(r"^[A-Za-z_][\w.]*\s*\(", candidate) and not re.search(
        r"[\u4e00-\u9fff]", candidate
    ):
        return True
    return False


def _looks_like_code(lines: Sequence[str]) -> bool:
    if len(lines) < 2:
        return False
    stripped = [line.strip() for line in lines if line.strip()]
    if len(stripped) < 2:
        return False
    if not _strong_code_line(stripped[0]):
        return False
    strong = sum(1 for line in stripped if _strong_code_line(line))
    if strong < max(2, math.ceil(len(stripped) * 0.5)):
        return False
    if all(len(line) <= 100 for line in stripped):
        return True
    return strong >= math.ceil(len(stripped) * 0.75)


def _parse_pair_strict(text: str) -> tuple[str, str] | None:
    if "\n" in text or len(text) > 120:
        return None
    match = _PAIR_RE.match(text.strip())
    if not match:
        return None
    label = match.group(1).strip()
    value = match.group(2).strip()
    if not label or not value or len(label) > 18 or len(value) > 80:
        return None
    if len(value) > 20 and not re.search(r"\d", value):
        return None
    if _SENTENCE_PUNCT_RE.search(label) or _SENTENCE_PUNCT_RE.search(value):
        return None
    if re.match(r"^[A-Za-z][A-Za-z0-9+.-]*:", label) or re.match(r"^https?$", label, re.I):
        return None
    return label, value


@dataclass
class _Paragraph:
    unit: SemanticUnit
    text: str
    size: float
    bullet: bool


@dataclass
class _Atom:
    kind: str  # card | stat | code | plain | heading
    label: str = ""
    value: str = ""
    note: str = ""
    items: tuple[str, ...] = ()
    left: float = 0.0
    top: float = 0.0
    width: float = 0.0
    height: float = 0.0
    order: int = 0
    element_id: str = ""
    size: float = 0.0
    consumed: bool = False
    group_id: str = ""

    @property
    def right(self) -> float:
        return self.left + self.width

    @property
    def bottom(self) -> float:
        return self.top + self.height

    @property
    def area(self) -> float:
        return max(self.width, 0.0) * max(self.height, 0.0)

    def display_text(self) -> str:
        if self.kind in ("card", "stat", "code"):
            value = self.value
            if self.kind == "code" and value:
                value = _compact_code_value(value, 90)
            if self.label and value:
                if self.label.endswith(("：", ":")):
                    return f"{self.label}{value}"
                return f"{self.label}：{value}"
            return self.label or value
        return _join_parts(self.items, "；")


def _shape_atoms(shape_id: str, paragraphs: list[_Paragraph]) -> list[_Atom]:
    first = paragraphs[0].unit
    left, top = first.left, first.top
    width = max((p.unit.width for p in paragraphs), default=0.0)
    height = max((p.unit.height for p in paragraphs), default=0.0)
    texts = [p.text for p in paragraphs]
    sizes = [p.size for p in paragraphs]
    order = first.order
    element_id = shape_id
    geom: dict[str, Any] = {
        "left": left,
        "top": top,
        "width": width,
        "height": height,
        "order": order,
        "element_id": element_id,
        "size": first.size,
    }
    if len(paragraphs) == 1:
        text = texts[0]
        pair = _parse_pair_strict(text)
        if pair is not None:
            return [_Atom(kind="card", label=pair[0], value=pair[1], **geom)]
        return [_Atom(kind="plain", items=(text,), **geom)]

    if all(_parse_pair_strict(text) is not None for text in texts):
        atoms: list[_Atom] = []
        for paragraph in paragraphs:
            pair = _parse_pair_strict(paragraph.text)
            if pair is None:
                continue
            atoms.append(
                _Atom(
                    kind="card",
                    label=pair[0],
                    value=pair[1],
                    left=paragraph.unit.left,
                    top=paragraph.unit.top,
                    width=width,
                    height=height,
                    order=paragraph.unit.order,
                    element_id=element_id,
                    size=paragraph.size,
                )
            )
        if atoms:
            return atoms

    if _looks_like_code(texts):
        code_label = ""
        if texts[0].startswith(("//", "#")):
            code_label = texts[0].lstrip("/# ").strip()
        return [
            _Atom(
                kind="code",
                label=code_label,
                value="\n".join(texts),
                **geom,
            )
        ]

    dominant_indices = [
        index
        for index, paragraph in enumerate(paragraphs)
        if _is_metric_paragraph(paragraph.text)
        and (
            paragraph.size >= 24.0
            or (
                paragraph.size > 0
                and paragraph.size >= max(sizes) * 0.95
                and paragraph.size >= 20.0
            )
        )
    ]
    if dominant_indices:
        metric_index = max(dominant_indices, key=lambda idx: (sizes[idx], -idx))
        metric_text = texts[metric_index]
        others = [text for idx, text in enumerate(texts) if idx != metric_index]
        label = ""
        note_parts: list[str] = []
        for text in others:
            if not label and len(text) <= 48 and not _SENTENCE_END_RE.search(text):
                label = text
            else:
                note_parts.append(text)
        if not label and others:
            label = others[0]
            note_parts = others[1:]
        return [
            _Atom(
                kind="stat",
                label=label or metric_text,
                value=metric_text,
                note=_join_parts(note_parts, " "),
                **geom,
            )
        ]

    first_sizes_greater = sizes[0] > 0 and (
        sizes[0] > max(sizes[1:]) * 1.05 if len(sizes) > 1 else False
    )
    first_text = texts[0]
    first_is_label = (
        not paragraphs[0].bullet
        and len(first_text) <= 30
        and not _SENTENCE_END_RE.search(first_text)
        and (
            bool(_HEADING_NUMBER_RE.match(first_text))
            or bool(_DATE_LABEL_RE.match(first_text.strip()))
            or (
                len(first_text) <= 16
                and not re.search(r"\d", first_text)
                and not _SENTENCE_PUNCT_RE.search(first_text)
            )
        )
    )
    short_heading = first_is_label and not _FRAGMENT_END_RE.search(first_text)
    has_bullets = any(p.bullet for p in paragraphs)
    if first_sizes_greater or short_heading or (
        has_bullets and any(not p.bullet for p in paragraphs)
    ):
        label = texts[0]
        rest = texts[1:]
        if not rest:
            return [_Atom(kind="plain", items=(label,), **geom)]
        return [_Atom(kind="card", label=label, value=_join_parts(rest, "；"), **geom)]

    return [_Atom(kind="plain", items=tuple(texts), **geom)]


def _bbox_contains(outer: _Atom, inner: _Atom) -> bool:
    if outer.area <= 0 or inner.area <= 0:
        return False
    if outer.area <= inner.area * 1.1:
        return False
    cx = inner.left + inner.width / 2.0
    cy = inner.top + inner.height / 2.0
    margin = 0.05
    return (
        outer.left - margin <= cx <= outer.right + margin
        and outer.top - margin <= cy <= outer.bottom + margin
    )


def _apply_containment(atoms: list[_Atom], *, merged_flag: list[int]) -> list[_Atom]:
    ordered = sorted(atoms, key=lambda atom: (-atom.area, atom.order))
    parent_for: dict[int, int] = {}
    for outer in ordered:
        if outer.consumed or id(outer) in parent_for:
            continue
        contained = [
            inner
            for inner in atoms
            if inner is not outer
            and not inner.consumed
            and id(inner) not in parent_for
            and inner.element_id != outer.element_id
            and _bbox_contains(outer, inner)
        ]
        if not contained:
            continue
        children = sorted(
            contained, key=lambda item: (round(item.top, 2), item.left, item.order)
        )
        active_children: list[_Atom] = []
        for child in children:
            if child.consumed or id(child) in parent_for:
                continue
            active_children.append(child)
        if not active_children:
            continue
        if outer.kind == "plain" and len(outer.items) == 1:
            child_texts = [_atom_bullet_text(child) for child in active_children]
            outer.kind = "card"
            outer.label = outer.items[0]
            outer.value = _join_parts(child_texts, "；")
            for child in active_children:
                parent_for[id(child)] = id(outer)
                child.consumed = True
            merged_flag.append(len(active_children))
        elif outer.kind in ("card", "stat"):
            additions = [
                _atom_bullet_text(child)
                for child in active_children
                if _atom_bullet_text(child)
            ]
            if additions:
                outer.value = _join_parts([outer.value, *additions], "；")
                for child in active_children:
                    parent_for[id(child)] = id(outer)
                    child.consumed = True
                merged_flag.append(len(active_children))
    return [atom for atom in atoms if not atom.consumed]


def _is_heading_atom(atom: _Atom) -> bool:
    if atom.kind == "card" and atom.height > 0 and atom.height <= 0.45 and atom.value:
        text = atom.display_text()
        if len(text) > 64 or _SENTENCE_END_RE.search(text):
            return False
        return True
    if atom.kind != "plain" or len(atom.items) != 1:
        return False
    text = atom.items[0]
    if len(text) > 64 or _SENTENCE_END_RE.search(text):
        return False
    if _FRAGMENT_END_RE.search(text) and len(text) > 24:
        return False
    return atom.size <= 0 or atom.size >= 9.0


def _heading_text(atom: _Atom) -> str:
    if atom.kind == "card":
        return atom.display_text()
    return atom.items[0] if atom.items else ""


def _attach_headings(atoms: list[_Atom], *, merged_flag: list[int]) -> list[_Atom]:
    headings = [atom for atom in atoms if _is_heading_atom(atom) and not atom.consumed]
    heading_ids = {id(atom) for atom in headings}
    targets = [
        atom
        for atom in atoms
        if atom.kind in ("card", "stat", "code", "plain")
        and not atom.consumed
        and id(atom) not in heading_ids
    ]
    if any(atom.kind in ("card", "stat", "code") for atom in targets):
        targets = [atom for atom in targets if atom.kind in ("card", "stat", "code")]
    for heading in headings:
        if heading.consumed:
            continue
        text = _heading_text(heading)
        candidates: list[_Atom] = []
        for atom in targets:
            if atom is heading or atom.consumed:
                continue
            gap = atom.top - heading.bottom
            if gap < -0.08 or gap > 0.55:
                continue
            overlap = min(atom.right, heading.right) - max(atom.left, heading.left)
            if overlap <= 0.15:
                continue
            candidates.append(atom)
        if not candidates:
            continue
        min_top = min(atom.top for atom in candidates)
        row_candidates = [atom for atom in candidates if atom.top - min_top <= 0.35]
        group_key = f"h:{heading.order}:{heading.element_id}"
        if len(row_candidates) > 1:
            left_aligned = abs(heading.left - min(atom.left for atom in row_candidates)) <= 0.5
            chosen = row_candidates if left_aligned else [
                atom
                for atom in row_candidates
                if min(atom.right, heading.right) - max(atom.left, heading.left)
                >= min(atom.width, heading.width) * 0.4
            ] or row_candidates[:1]
            applied = 0
            for atom in chosen:
                if _apply_heading(atom, text):
                    atom.group_id = group_key
                    applied += 1
            if applied:
                heading.consumed = True
                merged_flag.append(applied)
            continue
        target = row_candidates[0]
        if _apply_heading(target, text):
            target.group_id = group_key
            heading.consumed = True
            merged_flag.append(1)
    return [atom for atom in atoms if not atom.consumed]


def _apply_heading(atom: _Atom, heading_text: str) -> bool:
    if atom.kind == "stat":
        old_label = atom.label
        if old_label and old_label != heading_text:
            atom.note = _join_parts([old_label, atom.note], "；")
        atom.label = heading_text
        return True
    if atom.kind == "code":
        atom.label = heading_text
        return True
    if atom.kind == "card":
        old_label = atom.label
        old_value = atom.value
        atom.label = heading_text
        if old_label and old_label != heading_text:
            atom.value = f"{old_label}：{old_value}" if old_value else old_label
        else:
            atom.value = old_value
        return True
    if atom.kind == "plain":
        if not atom.items:
            return False
        atom.kind = "card"
        atom.label = heading_text
        atom.value = _join_parts(atom.items, "；")
        atom.items = ()
        return True
    return False


def _attach_below(atoms: list[_Atom], *, merged_flag: list[int]) -> list[_Atom]:
    plain_atoms = [
        atom
        for atom in atoms
        if atom.kind == "plain" and not atom.consumed and len(atom.items) >= 1
    ]
    card_atoms = [
        atom
        for atom in atoms
        if atom.kind in ("card", "stat", "code") and not atom.consumed
    ]
    for plain in sorted(plain_atoms, key=lambda atom: atom.order):
        if plain.consumed:
            continue
        best: _Atom | None = None
        best_gap = 1e9
        for card in card_atoms:
            if card.consumed:
                continue
            gap = plain.top - card.bottom
            if gap < -0.05 or gap > 0.85:
                continue
            if plain.top <= card.top + 0.1:
                continue
            overlap = min(plain.right, card.right) - max(plain.left, card.left)
            if overlap < min(plain.width, card.width) * 0.45:
                continue
            if plain.width > card.width * 1.45:
                continue
            if gap < best_gap:
                best = card
                best_gap = gap
        if best is None:
            continue
        addition = _join_parts(plain.items, "；")
        if best.kind == "stat":
            best.note = _join_parts([best.note, addition], "；")
        else:
            best.value = _join_parts([best.value, addition], "；")
        plain.consumed = True
        merged_flag.append(1)
    date_cards = [
        atom
        for atom in card_atoms
        if atom.kind == "card"
        and not atom.consumed
        and _DATE_LABEL_RE.match(atom.label.strip())
    ]
    for date_card in date_cards:
        if date_card.consumed:
            continue
        attachment: _Atom | None = None
        best_gap = 1e9
        for lower in sorted(
            [a for a in atoms if a.kind in ("card", "code", "stat") and not a.consumed],
            key=lambda item: (item.top, item.left, item.order),
        ):
            if lower is date_card:
                continue
            if _DATE_LABEL_RE.match(lower.label.strip()):
                continue
            gap = lower.top - date_card.bottom
            if gap < -0.05 or gap > 0.9:
                continue
            overlap = min(lower.right, date_card.right) - max(lower.left, date_card.left)
            if overlap < min(lower.width, date_card.width) * 0.5:
                continue
            if lower.top <= date_card.top + 0.1:
                continue
            if gap < best_gap:
                attachment = lower
                best_gap = gap
        if attachment is not None:
            date_card.value = _join_parts(
                [date_card.value, attachment.display_text()], "；"
            )
            attachment.consumed = True
            merged_flag.append(1)
    return [atom for atom in atoms if not atom.consumed]


def _merge_fragment_atoms(atoms: list[_Atom], *, merged_flag: list[int]) -> list[_Atom]:
    """合并被拆到多个文本框/段落的同句碎片（按阅读顺序）。"""
    plain_atoms = sorted(
        [atom for atom in atoms if atom.kind == "plain" and not atom.consumed],
        key=lambda atom: (atom.top, atom.left, atom.order),
    )
    consumed: set[int] = set()
    merges = 0
    for index, atom in enumerate(plain_atoms):
        if id(atom) in consumed:
            continue
        current = atom
        current_items = list(current.items)
        for nxt in plain_atoms[index + 1 :]:
            if id(nxt) in consumed:
                continue
            if nxt.top < current.top - 0.25:
                continue
            same_row = abs(nxt.top - current.top) <= 0.25 or (
                min(nxt.bottom, current.bottom) - max(nxt.top, current.top)
                > min(nxt.height, current.height) * 0.4
            )
            stacked = (
                abs(nxt.left - current.left) <= 0.35
                and 0 <= nxt.top - current.bottom <= 0.30
            )
            if not (same_row or stacked):
                continue
            if same_row and nxt.left < current.left - 0.2:
                continue
            if same_row and nxt.left - current.right > 1.1:
                continue
            if current.size > 0 and nxt.size > 0 and abs(current.size - nxt.size) > 2.5:
                continue
            prev_text = current_items[-1]
            next_text = nxt.items[0]
            should_merge = bool(_FRAGMENT_END_RE.search(prev_text)) or bool(
                _CONTINUATION_START_RE.match(next_text)
            )
            del same_row
            if not should_merge:
                continue
            current_items[-1] = _join_fragments(prev_text, next_text)
            if len(nxt.items) > 1:
                current_items.extend(nxt.items[1:])
            consumed.add(id(nxt))
            nxt.consumed = True
            current.value = current_items[-1]
            current.items = tuple(current_items)
            merges += 1
            break
    if merges:
        merged_flag.append(merges)
    return [atom for atom in atoms if not atom.consumed]


def _detect_callouts(
    atoms: list[_Atom], *, slide_width: float, slide_height: float
) -> tuple[list[str], list[_Atom]]:
    callout_texts: list[str] = []
    callout_atoms: list[_Atom] = []
    remaining: list[_Atom] = []
    for atom in atoms:
        is_full_width = slide_width > 0 and atom.width >= slide_width * 0.72
        lower_half = slide_height <= 0 or atom.top >= slide_height * 0.30
        is_small = atom.size <= 0 or atom.size <= 13.5
        single_line = atom.kind == "plain" and len(atom.items) == 1
        if (
            single_line
            and is_full_width
            and lower_half
            and is_small
            and len(atom.items[0]) >= 12
            and not _is_heading_atom(atom)
        ):
            callout_texts.append(atom.items[0])
            callout_atoms.append(atom)
            continue
        remaining.append(atom)
    if not remaining:
        return [], list(atoms)
    for atom in callout_atoms:
        atom.consumed = True
    return callout_texts, remaining


def _merge_plain_stacks(atoms: list[_Atom], *, merged_flag: list[int]) -> list[_Atom]:
    plain_atoms = sorted(
        [atom for atom in atoms if atom.kind == "plain" and not atom.consumed],
        key=lambda atom: (atom.left, atom.top, atom.order),
    )
    changed = True
    while changed:
        changed = False
        for index, first in enumerate(plain_atoms):
            if first.consumed:
                continue
            for second in plain_atoms[index + 1 :]:
                if second.consumed:
                    continue
                overlap = min(first.right, second.right) - max(first.left, second.left)
                if overlap < min(first.width, second.width) * 0.6:
                    continue
                gap = second.top - first.bottom
                if gap < -0.05 or gap > 0.4:
                    continue
                if first.size > 0 and second.size > 0 and abs(first.size - second.size) > 2.5:
                    continue
                top_atom, bottom_atom = sorted((first, second), key=lambda a: (a.top, a.left))
                merged = _join_parts([*top_atom.items, *bottom_atom.items], "；")
                top_atom.items = (merged,)
                top_atom.height = max(top_atom.bottom, bottom_atom.bottom) - top_atom.top
                bottom_atom.consumed = True
                merged_flag.append(1)
                changed = True
                break
            if changed:
                break
    return [atom for atom in atoms if not atom.consumed]


def _rows(atoms: Sequence[_Atom]) -> list[list[_Atom]]:
    ordered = sorted(atoms, key=lambda atom: (atom.top, atom.left, atom.order))
    rows: list[list[_Atom]] = []
    for atom in ordered:
        placed = False
        for row in rows:
            ref = row[0]
            if abs(atom.top - ref.top) <= 0.32:
                row.append(atom)
                placed = True
                break
            overlap = min(atom.bottom, ref.bottom) - max(atom.top, ref.top)
            if overlap > min(max(atom.height, 0.01), max(ref.height, 0.01)) * 0.45:
                row.append(atom)
                placed = True
                break
        if not placed:
            rows.append([atom])
    for row in rows:
        row.sort(key=lambda atom: (atom.left, atom.order))
    rows.sort(key=lambda row: (min(atom.top for atom in row), min(atom.left for atom in row)))
    return rows


def _merge_row(atoms: Sequence[_Atom], *, label: str, value_parts: Sequence[str]) -> _Atom:
    left = min(atom.left for atom in atoms)
    top = min(atom.top for atom in atoms)
    right = max(atom.right for atom in atoms)
    bottom = max(atom.bottom for atom in atoms)
    order = min(atom.order for atom in atoms)
    size = max((atom.size for atom in atoms), default=0.0)
    return _Atom(
        kind="card",
        label=label,
        value=_join_parts(value_parts, "；"),
        left=left,
        top=top,
        width=right - left,
        height=bottom - top,
        order=order,
        element_id=atoms[0].element_id,
        size=size,
    )


def _apply_row_grouping(
    atoms: list[_Atom], *, slide_width: float, merged_flag: list[int]
) -> list[_Atom]:
    structural = [atom for atom in atoms if atom.kind in ("card", "stat", "code")]
    output: list[_Atom] = []
    for row in _rows(structural):
        if len(row) < 2:
            output.extend(row)
            continue
        ordered = sorted(row, key=lambda atom: (atom.left, atom.order))
        first, second = ordered[0], ordered[1]
        narrow_heading = (
            first.kind == "card"
            and first.width > 0
            and slide_width > 0
            and first.width <= slide_width * 0.20
            and first.width <= second.width * 0.75
        )
        if narrow_heading:
            if len(ordered) >= 3:
                merged_members = ordered[:-1]
                standalone = ordered[-1]
                parts = [first.value] if first.value else []
                for atom in merged_members[1:]:
                    parts.append(atom.display_text())
                merged = _merge_row(
                    merged_members, label=first.label, value_parts=parts
                )
                merged.note = _join_parts(
                    [atom.note for atom in merged_members if atom.note], "；"
                )
                merged_flag.append(len(merged_members) - 1)
                output.append(merged)
                output.append(standalone)
            else:
                parts = [first.value] if first.value else []
                for atom in ordered[1:]:
                    parts.append(atom.display_text())
                merged = _merge_row(ordered, label=first.label, value_parts=parts)
                merged.note = _join_parts(
                    [atom.note for atom in ordered if atom.note], "；"
                )
                merged_flag.append(len(ordered) - 1)
                output.append(merged)
            continue
        # rows where one heading explicitly renamed multiple cards: merge by heading group
        label_groups: dict[tuple[str, str], list[_Atom]] = {}
        for atom in ordered:
            if atom.kind == "card" and atom.label and atom.group_id:
                label_groups.setdefault((atom.group_id, atom.label), []).append(atom)
        merged_ids: set[int] = set()
        for (_group_key, label), group in label_groups.items():
            if len(group) < 2:
                continue
            values = [atom.value for atom in group if atom.value]
            merged = _merge_row(group, label=label, value_parts=values)
            merged.note = _join_parts([atom.note for atom in group if atom.note], "；")
            merged_flag.append(len(group) - 1)
            merged_ids.update(id(atom) for atom in group)
            output.append(merged)
        for atom in ordered:
            if id(atom) not in merged_ids:
                output.append(atom)
    structural_ids = {id(atom) for atom in structural}
    for atom in atoms:
        if id(atom) not in structural_ids and not atom.consumed:
            output.append(atom)
    output.sort(key=lambda atom: (atom.top, atom.left, atom.order))
    return output


def _merge_vertical_plain_stack_always(
    atoms: list[_Atom], *, merged_flag: list[int]
) -> list[_Atom]:
    return _merge_plain_stacks(atoms, merged_flag=merged_flag)


def _is_timeline(atoms: Sequence[_Atom]) -> bool:
    if len(atoms) < 3 or len(atoms) > MAX_CARDS:
        return False
    if any(atom.kind != "card" for atom in atoms):
        return False
    if not all(_DATE_LABEL_RE.match(atom.label.strip()) for atom in atoms):
        return False
    rows = _rows(atoms)
    return len(rows) == 1


def _compress_blocks_to_bullets(
    atoms: Sequence[_Atom],
) -> tuple[list[str], int]:
    """超量时按空间行带合并为 ≤6 条完整要点，返回 (items, merged_rows)。"""
    cards = [atom for atom in atoms if atom.kind in ("card", "stat", "code")]
    plain_atoms = [atom for atom in atoms if atom.kind == "plain"]
    items: list[str] = []
    merged_count = 0
    code_atoms = [atom for atom in cards if atom.kind == "code"]
    non_code_cards = [atom for atom in cards if atom.kind != "code"]
    for code in code_atoms:
        items.append(_atom_bullet_text(code))
    bands: list[list[_Atom]] = []
    for atom in sorted(
        [*non_code_cards, *plain_atoms], key=lambda a: (a.top, a.left, a.order)
    ):
        placed = False
        for band in bands:
            ref_top = min(member.top for member in band)
            if abs(atom.top - ref_top) <= 0.32:
                band.append(atom)
                placed = True
                break
        if not placed:
            bands.append([atom])
    for band in bands:
        band.sort(key=lambda atom: (atom.left, atom.order))
        if len(band) == 1:
            items.append(_atom_bullet_text(band[0]))
            continue
        parts = [_atom_bullet_text(member) for member in band]
        parts = [part for part in parts if part]
        items.append(_join_parts(parts, "；"))
        merged_count += len(band) - 1
    return items, merged_count


def _split_pairs(
    pairs: Sequence[LabelValue],
) -> list[LabelValue]:
    out: list[LabelValue] = []
    for pair in pairs:
        chunks = _split_long_text(pair.value, MAX_ITEM_CHARS)
        if len(chunks) <= 1:
            out.append(pair)
            continue
        suffix_map = {
            1: "（续二）",
            2: "（续三）",
            3: "（续四）",
            4: "（续五）",
            5: "（续六）",
        }
        for index, chunk in enumerate(chunks):
            if index == 0:
                out.append(LabelValue(label=pair.label, value=chunk, note=pair.note))
            else:
                suffix = suffix_map.get(index, f"（续{index + 1}）")
                out.append(LabelValue(label=f"{pair.label}{suffix}", value=chunk))
    return out


def _split_items(items: Sequence[str]) -> list[str]:
    out: list[str] = []
    for item in items:
        out.extend(_split_long_text(item, MAX_ITEM_CHARS))
    return out



CARD_LABEL_UNITS = 18
CALLOUT_UNITS = 60
TIMELINE_VALUE_UNITS = 60
STAT_LABEL_UNITS = 70
STAT_NOTE_UNITS = 24
STAT_TEXT_UNITS = 80


def _display_width(text: str) -> int:
    total = 0
    for ch in text:
        if ch == "\n":
            total += 10
        elif unicodedata.east_asian_width(ch) in ("W", "F"):
            total += 2
        else:
            total += 1
    return total


def _split_top_level(text: str, delimiters: str) -> list[str]:
    """按顶层分隔符切分（忽略括号/引号内分隔符），保留分隔符。"""
    pieces: list[str] = []
    buffer: list[str] = []
    depth = 0
    quote_close = ""
    closer_map = {"“": "”", "‘": "’", '"': '"', "'": "'"}
    for ch in text:
        buffer.append(ch)
        if quote_close:
            if ch == quote_close:
                quote_close = ""
            continue
        if ch in ("（", "(", "【", "[", "《"):
            depth += 1
        elif ch in ("）", ")", "】", "]", "》"):
            depth = max(0, depth - 1)
        elif ch in closer_map:
            quote_close = closer_map[ch]
        if depth == 0 and not quote_close and ch in delimiters:
            pieces.append("".join(buffer))
            buffer = []
    if buffer:
        pieces.append("".join(buffer))
    return [piece for piece in pieces if piece.strip()]


def _bounded_grapheme_prefix(text: str, limit: int, *, char_mode: bool = False) -> tuple[str, str]:
    if not text or limit <= 0:
        return "", text
    clusters: list[str] = []
    for ch in text:
        if clusters and (unicodedata.combining(ch) or ch in ("\ufe0e", "\ufe0f")):
            clusters[-1] += ch
        else:
            clusters.append(ch)
    result = ""
    for cluster in clusters:
        candidate = result + cluster
        size = len(candidate) if char_mode else _display_width(candidate)
        if result and size > limit:
            break
        result = candidate
        if size > limit and result:
            break
    return result, text[len(result) :]


def _complete_prefix(
    text: str, limit: int, *, char_mode: bool = False, split_colon: bool = True
) -> tuple[str, str]:
    """保留完整分句/短语前缀（不生成机械省略号）；返回 (可见文本, 余下文本)。"""
    cleaned = text.strip()

    def size(value: str) -> int:
        return len(value) if char_mode else _display_width(value)

    if not cleaned or limit <= 0 or size(cleaned) <= limit:
        return cleaned, ""
    units = _split_top_level(cleaned, "\n。！？!?；;|｜")
    pieces: list[str] = []
    sub_delimiters = "，,、：:" if split_colon else "，,、"
    for unit in units:
        if size(unit) <= limit:
            pieces.append(unit)
            continue
        sub_parts = _split_top_level(unit, sub_delimiters)
        if len(sub_parts) == 1:
            pieces.append(unit)
        else:
            pieces.extend(sub_parts)
    visible = ""
    rest: list[str] = []
    for piece in pieces:
        if not rest and size(visible + piece) <= limit:
            visible += piece
        else:
            rest.append(piece)
    visible = visible.strip()
    remainder = "".join(rest).strip()
    if not visible and pieces:
        first = pieces[0].strip()
        if size(first) > limit:
            bounded, tail = _bounded_grapheme_prefix(
                first, limit, char_mode=char_mode
            )
            visible = bounded
            remainder = (tail + "".join(pieces[1:])).strip()
        else:
            visible = first
            remainder = "".join(pieces[1:]).strip()
    if remainder:
        visible = visible.rstrip().rstrip("，,、；;：:|｜")
    return visible or cleaned, remainder


def _trim_to_width(
    text: str, limit: int, *, split_colon: bool = True
) -> tuple[str, str]:
    return _complete_prefix(text, limit, char_mode=False, split_colon=split_colon)


def _compact_code_value(value: str, limit: int) -> str:
    lines = [line.strip() for line in value.split("\n") if line.strip()]
    if not lines:
        return ""
    candidates = [line for line in lines if not line.startswith(("//", "#"))] or lines

    def score(line: str) -> int:
        points = 0
        if re.search(r"\d", line):
            points += 3
        if re.search(
            r"https?://|127\.0\.0\.1|baseurl|providers?|apikey|models|endpoint", line, re.I
        ):
            points += 4
        if any(
            token in line
            for token in ("pub trait", "fn ", "PluginManifest", ".provides", ".requires", "struct ")
        ):
            points += 3
        if re.search(r"[:=]", line):
            points += 1
        return points

    ranked = sorted(candidates, key=lambda line: (-score(line), candidates.index(line)))
    picked: list[str] = []
    for line in ranked:
        if picked and score(line) <= 0:
            continue
        trial = "；".join([*picked, line])
        if _display_width(trial) <= limit or not picked:
            picked.append(line)
        if len(picked) >= 2:
            break
    compact = "；".join(picked) if picked else candidates[0]
    visible, _ = _trim_to_width(compact, limit)
    return visible or compact


def _card_value_limit(count: int) -> int:
    del count
    return 26


def _bullet_limit(count: int) -> int:
    if count >= 5:
        return 52
    if count == 4:
        return 82
    return 86 if count >= 2 else 150


def _split_brackets(text: str) -> list[str]:
    """在顶层括号边界切分（括号内容保持完整）。"""
    pieces: list[str] = []
    buffer: list[str] = []
    depth = 0
    opens = "（(【[《"
    closes = "）)】]》"
    for ch in text:
        if depth == 0 and ch in opens and buffer:
            pieces.append("".join(buffer))
            buffer = [ch]
            depth = 1
            continue
        buffer.append(ch)
        if ch in opens:
            depth += 1
        elif ch in closes:
            depth = max(0, depth - 1)
            if depth == 0:
                pieces.append("".join(buffer))
                buffer = []
    if buffer:
        pieces.append("".join(buffer))
    return [piece for piece in pieces if piece.strip()]


def _split_ws_chunks(text: str, limit: int) -> list[str]:
    tokens = re.findall(r"\S+\s*", text)
    if not tokens:
        return [text] if text.strip() else []
    merged_tokens: list[str] = []
    index = 0
    while index < len(tokens):
        token = tokens[index]
        if index + 1 < len(tokens) and (
            (
                re.search(r"[\d%％]$", token.rstrip())
                and re.match(r"^[\u4e00-\u9fff]", tokens[index + 1].lstrip())
            )
            or (
                re.search(r"[\u4e00-\u9fff]$", token.rstrip())
                and re.match(r"^\d", tokens[index + 1].lstrip())
            )
        ):
            merged_tokens.append(token + tokens[index + 1])
            index += 2
            continue
        merged_tokens.append(token)
        index += 1
    tokens = merged_tokens
    out: list[str] = []
    current = ""
    for token in tokens:
        if not current:
            current = token
        elif _display_width(current + token) <= limit:
            current += token
        else:
            out.append(current)
            current = token
    if current.strip():
        out.append(current)
    return out


def _expand_complete_units(text: str, limit: int) -> list[str]:
    units: list[str] = []
    openers = "（(【[《"
    closers = "）)】]》"
    normalized = text.replace("\n", "；")
    urls = re.findall(r"https?://[A-Za-z0-9._~:/?#@!$&*+;=%-]+", normalized)
    placeholders: dict[str, str] = {}
    for idx, url in enumerate(urls):
        placeholder = f"U{idx:02d}" + ("x" * max(0, len(url) - 3))
        placeholders[placeholder] = url
        normalized = normalized.replace(url, placeholder, 1)

    def restore(value: str) -> str:
        for placeholder, url in placeholders.items():
            if placeholder in value:
                value = value.replace(placeholder, url)
        return value

    for unit in _split_top_level(normalized, "。！？!?；;|｜"):
        if _display_width(unit) <= limit:
            units.append(unit)
            continue
        expanded: list[str] = []
        for part in _split_top_level(unit, "，,：:、"):
            if _display_width(part) <= limit:
                expanded.append(part)
            elif part[:1] in openers and part[-1:] in closers:
                expanded.append(part)
            else:
                for piece in _split_brackets(part):
                    if _display_width(piece) <= limit:
                        expanded.append(piece)
                    elif piece[:1] in openers and piece[-1:] in closers:
                        expanded.append(piece)
                    else:
                        expanded.extend(_split_ws_chunks(piece, limit))
        for piece in expanded:
            if (
                _display_width(piece) <= limit
                or (piece[:1] in openers and piece[-1:] in closers)
            ):
                units.append(piece)
            else:
                units.extend(_split_ws_chunks(piece, limit))
    return [restore(unit) for unit in units if unit.strip()]


def _fit_card_value(text: str, limit: int, max_lines: int) -> tuple[str, str]:
    """把卡片值排成 ≤max_lines 个完整分句行（每行≤limit 显示宽度），不生成省略号。"""
    cleaned = text.strip()
    if not cleaned:
        return "", ""
    units = _expand_complete_units(cleaned, limit)
    lines: list[str] = []
    remainder_parts: list[str] = []
    stopped = False
    for unit in units:
        if stopped:
            remainder_parts.append(unit)
            continue
        width = _display_width(unit)
        if width > limit:
            bounded, tail = _bounded_grapheme_prefix(unit.strip(), limit)
            if not lines:
                lines.append(bounded)
                if tail:
                    remainder_parts.append(tail)
                if max_lines <= 1:
                    stopped = True
                continue
            if len(lines) < max_lines:
                lines.append(bounded)
                if tail:
                    remainder_parts.append(tail)
                if len(lines) >= max_lines:
                    stopped = True
                continue
            stopped = True
            remainder_parts.append(unit)
            continue
        if not lines:
            lines = [unit]
        elif _display_width(lines[-1] + unit) <= limit:
            lines[-1] += unit
        elif len(lines) < max_lines:
            lines.append(unit)
        else:
            stopped = True
            remainder_parts.append(unit)
    if not lines and units:
        lines = [units[0]]
        remainder_parts = units[1:]
    remainder = "".join(remainder_parts).strip()
    normalized_lines = [line.strip() for line in lines if line.strip()]
    if len(normalized_lines) > 1 or remainder:
        normalized_lines = [
            line.rstrip("，,、；;：:|｜+＋&·") for line in normalized_lines
        ]
    if remainder and normalized_lines:
        last_line = normalized_lines[-1]
        sentence_matches = list(re.finditer(r"[。！？!?]", last_line))
        if sentence_matches and sentence_matches[-1].end() < len(last_line):
            sentence_end = sentence_matches[-1].end()
            remainder = (last_line[sentence_end:] + " " + remainder).strip()
            normalized_lines[-1] = last_line[:sentence_end]
    for index in range(len(normalized_lines) - 1):
        line = normalized_lines[index]
        if line.endswith("/"):
            nxt = normalized_lines[index + 1].lstrip()
            candidate = "/" + nxt if nxt else "/"
            if _display_width(candidate) <= limit:
                normalized_lines[index] = line[:-1].rstrip()
                normalized_lines[index + 1] = candidate
    normalized_lines = [line.strip() for line in normalized_lines if line.strip()]
    if remainder and normalized_lines:
        normalized_lines[-1] = normalized_lines[-1].rstrip("，,、；;：:|｜+＋&·")
    return "\n".join(normalized_lines), remainder


def _fit_card_pairs(
    pairs: Sequence[LabelValue],
    *,
    label_limit: int,
    value_limit: int,
    max_value_lines: int,
    trimmed_notes: list[str] | None = None,
) -> tuple[list[LabelValue], int]:
    out: list[LabelValue] = []
    trimmed = 0
    for pair in pairs:
        label, label_tail = _fit_card_value(pair.label, label_limit, 1)
        value, value_tail = _fit_card_value(pair.value, value_limit, max_value_lines)
        note = pair.note
        note_tail = ""
        if note and _display_width(note) > STAT_NOTE_UNITS:
            note, note_tail = _trim_to_width(note, STAT_NOTE_UNITS)
        if label_tail or value_tail or note_tail:
            trimmed += 1
            if trimmed_notes is not None:
                for tail in (label_tail, value_tail, note_tail):
                    if tail:
                        trimmed_notes.append(tail)
        out.append(
            LabelValue(
                label=label or pair.label,
                value=value or pair.value,
                note=note,
            )
        )
    return out, trimmed


def _trim_pair_budget(
    pairs: Sequence[LabelValue],
    *,
    label_limit: int = CARD_LABEL_UNITS,
    value_limit: int,
    trimmed_notes: list[str] | None = None,
) -> tuple[list[LabelValue], int]:
    out: list[LabelValue] = []
    trimmed = 0
    for pair in pairs:
        label, label_tail = _trim_to_width(pair.label, label_limit, split_colon=True)
        value, value_tail = _trim_to_width(pair.value, value_limit, split_colon=False)
        note = pair.note
        note_tail = ""
        if note and _display_width(note) > STAT_NOTE_UNITS:
            note, note_tail = _trim_to_width(note, STAT_NOTE_UNITS)
        if label_tail or value_tail or note_tail:
            trimmed += 1
            if trimmed_notes is not None:
                for tail in (label_tail, value_tail, note_tail):
                    if tail:
                        trimmed_notes.append(tail)
        out.append(
            LabelValue(
                label=label or pair.label,
                value=value or pair.value,
                note=note,
            )
        )
    return out, trimmed


def _trim_items_budget(
    items: Sequence[str],
    count_hint: int | None = None,
    trimmed_notes: list[str] | None = None,
) -> tuple[list[str], int]:
    count = count_hint if count_hint is not None else len(items)
    limit = _bullet_limit(count)
    out: list[str] = []
    trimmed = 0
    for item in items:
        visible, tail = _fit_card_value(item, limit, 1)
        if tail:
            trimmed += 1
            if trimmed_notes is not None:
                trimmed_notes.append(tail)
        out.append(visible or item)
    return out, trimmed


def _pair_bullet_text(pair: LabelValue) -> str:
    text = f"{pair.label}：{pair.value}" if pair.label and pair.value else (
        pair.label or pair.value
    )
    if pair.note:
        text = _join_parts([text, pair.note], "；")
    return text


def _atom_bullet_text(atom: _Atom) -> str:
    if atom.kind in ("card", "stat", "code"):
        return _pair_bullet_text(
            LabelValue(label=atom.label, value=atom.value, note=atom.note)
        )
    return atom.display_text()


def _fallback_bullet_items(
    pairs: Sequence[LabelValue],
    *,
    overflow_notes: list[str],
    extra_items: Sequence[str] = (),
) -> tuple[list[str], int, int]:
    items = [item for item in extra_items if item.strip()] + [
        _pair_bullet_text(pair) for pair in pairs
    ]
    items = _split_items(items)
    overflow = 0
    if len(items) > MAX_BULLETS:
        overflow = len(items) - MAX_BULLETS
        overflow_notes.extend(items[MAX_BULLETS:])
        items = items[:MAX_BULLETS]
    items, trimmed = _trim_items_budget(items, trimmed_notes=overflow_notes)
    return items, overflow, trimmed


def _extract_archive_lines(
    raw_lines: Sequence[str], *, extra: Sequence[str] = ()
) -> tuple[str, ...]:
    seen: set[str] = set()
    selected_extra: list[str] = []
    selected_raw: list[str] = []
    total_lines = 0
    total_chars = 0

    def consume(source: Sequence[str], target: list[str]) -> None:
        nonlocal total_lines, total_chars
        for line in source:
            if total_lines >= MAX_ARCHIVE_LINES:
                return
            cleaned = line.strip()
            if not cleaned:
                continue
            key = _compact(cleaned)
            if key in seen:
                continue
            if total_chars + len(cleaned) + 1 > MAX_ARCHIVE_CHARS:
                continue
            seen.add(key)
            target.append(cleaned)
            total_lines += 1
            total_chars += len(cleaned) + 1

    consume(extra, selected_extra)
    consume(raw_lines, selected_raw)
    return tuple([*selected_raw, *selected_extra])

def archive_lines_from_raw(raw_lines: Sequence[str]) -> tuple[str, ...]:
    return _extract_archive_lines(raw_lines)


def _semantic_warning_lines(
    slide_index: int, stats: Mapping[str, Any]
) -> list[str]:
    lines: list[str] = []
    skipped = stats.get("skipped") or {}
    if isinstance(skipped, Mapping) and skipped:
        parts = ",".join(f"{code}={int(count)}" for code, count in sorted(skipped.items()))
        lines.append(f"P{slide_index}: noise_skipped[{parts}]")
    duplicate_count = int(stats.get("duplicate_units", 0) or 0)
    if duplicate_count:
        lines.append(f"P{slide_index}: duplicate_units={duplicate_count}")
    merged = int(stats.get("merged_units", 0) or 0)
    if merged:
        lines.append(f"P{slide_index}: merged_units={merged}")
    overflow = int(stats.get("overflow_units", 0) or 0)
    if overflow:
        lines.append(f"P{slide_index}: overflow_to_notes={overflow}")
    trimmed = int(stats.get("trimmed_units", 0) or 0)
    if trimmed:
        lines.append(f"P{slide_index}: trimmed_to_notes={trimmed}")
    llm_status = stats.get("llm_status")
    if llm_status and llm_status != "not_used":
        reason = stats.get("llm_reason") or ""
        if reason:
            lines.append(f"P{slide_index}: llm_{llm_status}({reason})")
        else:
            lines.append(f"P{slide_index}: llm_{llm_status}")
    return lines


def semantic_warning_lines(slide_index: int, stats: Mapping[str, Any]) -> list[str]:
    """脱敏的结构化语义警告（仅页号/固定码/计数，不含源正文）。"""
    return _semantic_warning_lines(slide_index, stats)


def _split_callout_label_value(text: str) -> tuple[str, str]:
    match = re.match(r"^([^：:\n]{1,16})\s*[：:]\s*(.+)$", text.strip())
    if match:
        return match.group(1).strip(), match.group(2).strip()
    return "补充结论", text.strip()


def _base_result(
    *,
    elements: tuple[SlideElement, ...],
    title: str,
    kicker: str,
    role_hint: str,
    block_counts: dict[str, int],
    stats: dict[str, Any],
    archive_lines: tuple[str, ...],
    needs_archive: bool,
    overflow_count: int,
) -> SemanticSlide:
    warnings = tuple(_semantic_warning_lines(int(stats.get("slide", 0)), stats))
    return SemanticSlide(
        elements=elements,
        title=title,
        kicker=kicker,
        role_hint=role_hint,
        block_counts=block_counts,
        stats=stats,
        warnings=warnings,
        archive_lines=archive_lines,
        needs_archive=needs_archive,
        overflow_count=overflow_count,
    )


def reconstruct_slide_body(
    units: Sequence[SemanticUnit],
    *,
    slide_index: int,
    slide_width: float,
    slide_height: float,
    title: str,
    kicker: str,
    raw_lines: Sequence[str] = (),
    skipped_counts: Mapping[str, int] | None = None,
    duplicate_count: int = 0,
    llm_enabled: bool = False,
    llm_backend: Any | None = None,
) -> SemanticSlide:
    """把正文文本单元重建为 ≤6 个语义块（+ 可选结论带）。"""
    skipped = dict(sorted((skipped_counts or {}).items()))
    merged_flag: list[int] = []
    shapes: dict[str, list[_Paragraph]] = {}
    for unit in sorted(units, key=lambda item: item.order):
        shapes.setdefault(unit.element_id, []).append(
            _Paragraph(unit=unit, text=unit.text, size=unit.size, bullet=unit.bullet_marked)
        )
    atoms: list[_Atom] = []
    for shape_id, paragraphs in shapes.items():
        atoms.extend(_shape_atoms(shape_id, paragraphs))

    atoms = _merge_fragment_atoms(atoms, merged_flag=merged_flag)
    callout_texts, atoms = _detect_callouts(
        atoms, slide_width=slide_width, slide_height=slide_height
    )
    atoms = _apply_containment(atoms, merged_flag=merged_flag)
    atoms = _merge_vertical_plain_stack_always(atoms, merged_flag=merged_flag)
    atoms = _attach_headings(atoms, merged_flag=merged_flag)
    atoms = _attach_below(atoms, merged_flag=merged_flag)
    atoms = _apply_row_grouping(atoms, slide_width=slide_width, merged_flag=merged_flag)

    overflow_notes: list[str] = []
    trimmed_count = 0
    cards = [atom for atom in atoms if atom.kind in ("card", "stat", "code")]
    plain_atoms = [atom for atom in atoms if atom.kind == "plain"]
    plain_items: list[str] = []
    for atom in plain_atoms:
        plain_items.extend(atom.items)

    # plain-only item cap before/after split
    cards_sorted = sorted(cards, key=lambda atom: (atom.top, atom.left, atom.order))
    visible_callout_texts = list(callout_texts)
    if len(cards_sorted) == 3 and not plain_items and len(callout_texts) >= 2:
        for extra in callout_texts[1:]:
            label, value = _split_callout_label_value(extra)
            cards_sorted.append(
                _Atom(
                    kind="card",
                    label=label,
                    value=value,
                    left=0.0,
                    top=999.0,
                    width=1.0,
                    height=0.1,
                    order=9999,
                    element_id="callout-extra",
                    size=10.0,
                )
            )
        visible_callout_texts = callout_texts[:1]
    callout_text = ""
    if visible_callout_texts:
        joined_callout = " ".join(visible_callout_texts)
        chunks = _split_long_text(joined_callout, MAX_CALLOUT_CHARS)
        joined_callout = chunks[0]
        overflow_notes.extend(chunks[1:])
        callout_text, callout_tail = _complete_prefix(
            joined_callout, CALLOUT_UNITS, split_colon=False
        )
        if callout_tail:
            trimmed_count += 1
            overflow_notes.append(callout_tail)

    elements: list[SlideElement] = []
    role_hint = "content"
    block_counts: dict[str, int] = {}
    overflow_count = len(overflow_notes)
    compressed = False
    used_timeline = False
    stats_atoms = [atom for atom in cards_sorted if atom.kind == "stat"]
    non_stat_cards = [atom for atom in cards_sorted if atom.kind != "stat"]

    total_blocks = len(cards_sorted) + len(plain_items)
    stats_dominant = (
        len(stats_atoms) >= 2
        and (
            len(stats_atoms) >= len(cards_sorted) - len(stats_atoms)
            or total_blocks <= MAX_PAGE_BLOCKS
        )
        and len(stats_atoms) >= total_blocks * 0.5
    )

    if total_blocks == 0:
        pass
    elif stats_dominant:
        pairs: list[LabelValue] = []
        for atom in stats_atoms:
            pairs.append(
                LabelValue(label=atom.label or "数值", value=atom.value, note=atom.note)
            )
        pairs = _split_pairs(pairs)
        pairs, trimmed = _trim_pair_budget(
            pairs,
            label_limit=STAT_LABEL_UNITS,
            value_limit=60,
            trimmed_notes=overflow_notes,
        )
        trimmed_count += trimmed
        if len(pairs) > MAX_CARDS:
            overflow_count += len(pairs) - MAX_CARDS
            overflow_notes.extend(f"{p.label}：{p.value}" for p in pairs[MAX_CARDS:])
            pairs = pairs[:MAX_CARDS]
        context_parts = [atom.display_text() for atom in non_stat_cards]
        context_parts.extend(plain_items)
        context = _join_parts(context_parts, "；")
        context_chunks = _split_long_text(context, MAX_ITEM_CHARS) if context else []
        element_text = context_chunks[0] if context_chunks else ""
        if len(context_chunks) > 1:
            overflow_count += len(context_chunks) - 1
            overflow_notes.extend(context_chunks[1:])
        if element_text:
            element_text, context_tail = _trim_to_width(element_text, STAT_TEXT_UNITS)
            if context_tail:
                trimmed_count += 1
                overflow_notes.append(context_tail)
        try:
            elements.append(
                SlideElement(kind="stat", text=element_text, pairs=tuple(pairs))
            )
            block_counts["stat"] = len(pairs)
            role_hint = "content"
        except DesignValidationError:
            elements = []
            compressed = True
            fallback_items, added_overflow, added_trimmed = _fallback_bullet_items(
                pairs,
                overflow_notes=overflow_notes,
                extra_items=(element_text,) if element_text else (),
            )
            overflow_count += added_overflow
            trimmed_count += added_trimmed
            if fallback_items:
                try:
                    elements.append(
                        SlideElement(kind="bullets", items=tuple(fallback_items))
                    )
                    block_counts["bullets"] = len(fallback_items)
                    role_hint = "key-points" if len(fallback_items) >= 2 else "content"
                except DesignValidationError:
                    elements = []
    elif _is_timeline(cards_sorted) and not plain_items:
        pairs = [
            LabelValue(
                label=atom.label,
                value=_join_parts([atom.value, atom.note], "；") if atom.value else atom.note,
            )
            for atom in cards_sorted[:MAX_CARDS]
        ]
        pairs, trimmed = _trim_pair_budget(
            pairs,
            label_limit=CARD_LABEL_UNITS,
            value_limit=TIMELINE_VALUE_UNITS,
            trimmed_notes=overflow_notes,
        )
        trimmed_count += trimmed
        try:
            elements.append(SlideElement(kind="timeline", pairs=tuple(pairs)))
            block_counts["timeline"] = len(pairs)
            role_hint = "timeline"
            used_timeline = True
        except DesignValidationError:
            elements = []
            compressed = True
            fallback_items, added_overflow, added_trimmed = _fallback_bullet_items(
                pairs, overflow_notes=overflow_notes
            )
            overflow_count += added_overflow
            trimmed_count += added_trimmed
            if fallback_items:
                try:
                    elements.append(
                        SlideElement(kind="bullets", items=tuple(fallback_items))
                    )
                    block_counts["bullets"] = len(fallback_items)
                    role_hint = "key-points" if len(fallback_items) >= 2 else "content"
                except DesignValidationError:
                    elements = []
    elif not plain_items and 1 <= len(cards_sorted) <= MAX_CARDS:
        pairs = []
        for atom in cards_sorted:
            label = atom.label or "要点"
            value = atom.value or atom.note
            if atom.kind == "code" and value:
                value = _compact_code_value(value, _card_value_limit(len(cards_sorted)) + 20)
            pairs.append(
                LabelValue(
                    label=label,
                    value=value,
                    note=atom.note if atom.value else "",
                )
            )
        pairs = _split_pairs(pairs)
        if len(pairs) > MAX_CARDS:
            overflow_count += len(pairs) - MAX_CARDS
            overflow_notes.extend(_pair_bullet_text(pair) for pair in pairs[MAX_CARDS:])
            pairs = pairs[:MAX_CARDS]
        pair_count = len(pairs)
        pairs, trimmed = _fit_card_pairs(
            pairs,
            label_limit=CARD_LABEL_UNITS,
            value_limit=_card_value_limit(pair_count),
            max_value_lines=2 if pair_count >= 5 else 3,
            trimmed_notes=overflow_notes,
        )
        trimmed_count += trimmed
        all_cards = all(atom.kind in ("card", "code") for atom in cards_sorted)
        if all_cards:
            try:
                elements.append(SlideElement(kind="cards", pairs=tuple(pairs)))
                block_counts["cards"] = len(pairs)
                role_hint = "cards" if len(pairs) >= 2 else "content"
            except DesignValidationError:
                elements = []
        if not elements:
            compressed = True
            pair_items = [_pair_bullet_text(pair) for pair in pairs]
            pair_items = _split_items(pair_items)
            if len(pair_items) > MAX_BULLETS:
                overflow_count += len(pair_items) - MAX_BULLETS
                overflow_notes.extend(pair_items[MAX_BULLETS:])
                pair_items = pair_items[:MAX_BULLETS]
            pair_items, trimmed = _trim_items_budget(
                pair_items, trimmed_notes=overflow_notes
            )
            trimmed_count += trimmed
            try:
                elements.append(SlideElement(kind="bullets", items=tuple(pair_items)))
                block_counts["bullets"] = len(pair_items)
                role_hint = "key-points" if len(pair_items) >= 2 else "content"
            except DesignValidationError:
                elements = []
    elif not cards_sorted and plain_items:
        plain_out = _split_items(plain_items)
        if len(plain_out) > MAX_BULLETS:
            overflow_count += len(plain_out) - MAX_BULLETS
            overflow_notes.extend(plain_out[MAX_BULLETS:])
            plain_out = plain_out[:MAX_BULLETS]
        plain_out, trimmed = _trim_items_budget(
            plain_out, trimmed_notes=overflow_notes
        )
        trimmed_count += trimmed
        if len(plain_out) == 1:
            try:
                elements.append(SlideElement(kind="text", text=plain_out[0]))
                block_counts["text"] = 1
                role_hint = "content"
            except DesignValidationError:
                elements = []
        elif plain_out:
            try:
                elements.append(SlideElement(kind="bullets", items=tuple(plain_out)))
                block_counts["bullets"] = len(plain_out)
                role_hint = "key-points" if len(plain_out) >= 2 else "content"
            except DesignValidationError:
                elements = []
    else:
        # mixed or over capacity: compress to ≤6 complete bullets
        compressed = True
        mixed_items: list[str]
        if total_blocks <= MAX_PAGE_BLOCKS:
            ordered = sorted(
                [*cards, *plain_atoms], key=lambda atom: (atom.top, atom.left, atom.order)
            )
            mixed_items = []
            for atom in ordered:
                if atom.kind == "plain":
                    mixed_items.extend(atom.items)
                else:
                    text = _atom_bullet_text(atom)
                    if text:
                        mixed_items.append(text)
            mixed_items = _split_items(mixed_items)
        else:
            mixed_items, merged_rows = _compress_blocks_to_bullets(atoms)
            merged_flag.append(merged_rows)
            mixed_items = _split_items(mixed_items)
        if len(mixed_items) > MAX_BULLETS:
            overflow_count += len(mixed_items) - MAX_BULLETS
            overflow_notes.extend(mixed_items[MAX_BULLETS:])
            mixed_items = mixed_items[:MAX_BULLETS]
        mixed_items, trimmed = _trim_items_budget(
            mixed_items, trimmed_notes=overflow_notes
        )
        trimmed_count += trimmed
        if len(mixed_items) == 1:
            try:
                elements.append(SlideElement(kind="text", text=mixed_items[0]))
                block_counts["text"] = 1
            except DesignValidationError:
                elements = []
        elif mixed_items:
            try:
                elements.append(SlideElement(kind="bullets", items=tuple(mixed_items)))
                block_counts["bullets"] = len(mixed_items)
                role_hint = "key-points" if len(mixed_items) >= 2 else "content"
            except DesignValidationError:
                elements = []

    if callout_text:
        try:
            elements.append(SlideElement(kind="callout", text=callout_text))
            block_counts["callout"] = 1
        except DesignValidationError:
            overflow_notes.append(callout_text)

    archive_lines = _extract_archive_lines(raw_lines)
    merged_units = sum(merged_flag)
    overflow_count = max(overflow_count, len(overflow_notes))
    needs_archive = bool(
        skipped
        or duplicate_count
        or merged_units
        or overflow_count
        or trimmed_count
        or stats_dominant
        or used_timeline
        or compressed
    )
    stats: dict[str, Any] = {
        "slide": slide_index,
        "source_units": len(units),
        "kept_units": len(units),
        "skipped": skipped,
        "duplicate_units": duplicate_count,
        "merged_units": merged_units,
        "overflow_units": overflow_count,
        "trimmed_units": trimmed_count,
        "blocks": dict(block_counts),
        "llm_status": "not_used",
        "llm_reason": "",
    }

    result = _base_result(
        elements=tuple(elements),
        title=title,
        kicker=kicker,
        role_hint=role_hint,
        block_counts=dict(block_counts),
        stats=stats,
        archive_lines=archive_lines,
        needs_archive=needs_archive,
        overflow_count=overflow_count,
    )
    if overflow_notes:
        result.archive_lines = _extract_archive_lines(
            result.archive_lines, extra=overflow_notes
        )
    if overflow_count or trimmed_count:
        result.needs_archive = True
        result.stats["overflow_units"] = overflow_count
        result.stats["trimmed_units"] = trimmed_count
        result.warnings = tuple(
            _semantic_warning_lines(slide_index, result.stats)
        )

    if not llm_enabled:
        return result
    if llm_backend is None:
        result.stats["llm_status"] = "fallback"
        result.stats["llm_reason"] = "llm_unavailable"
        result.warnings = tuple(_semantic_warning_lines(slide_index, result.stats))
        return result
    return _apply_llm_refinement(
        result,
        units=units,
        raw_lines=raw_lines,
        slide_index=slide_index,
        llm_backend=llm_backend,
    )


# ---------------------------------------------------------------------------
# Optional LLM semantic refinement (strict schema + fact preservation checks)
# ---------------------------------------------------------------------------


def _allowed_llm_payload(payload: Mapping[str, Any]) -> tuple[dict[str, Any] | None, str]:
    if not isinstance(payload, Mapping):
        return None, "schema_invalid"
    allowed_top = {"title", "kicker", "elements", "notes"}
    if not set(payload) <= allowed_top:
        return None, "schema_invalid"
    raw_title = payload.get("title", "")
    if not isinstance(raw_title, str):
        return None, "schema_invalid"
    title = _norm_text(raw_title)
    if not title or len(title) > MAX_TITLE_CHARS:
        return None, "title_invalid"
    raw_kicker = payload.get("kicker", "")
    if not isinstance(raw_kicker, str) or len(raw_kicker) > 80:
        return None, "schema_invalid"
    kicker = _norm_text(raw_kicker)
    raw_notes = payload.get("notes", "")
    if not isinstance(raw_notes, str) or len(raw_notes) > 600:
        return None, "schema_invalid"
    raw_elements = payload.get("elements")
    if not isinstance(raw_elements, list) or not raw_elements or len(raw_elements) > 3:
        return None, "schema_invalid"
    elements: list[dict[str, Any]] = []
    primary_count = 0
    callout_count = 0
    block_total = 0
    for item in raw_elements:
        if not isinstance(item, Mapping):
            return None, "schema_invalid"
        kind = item.get("kind")
        if kind == "cards":
            if primary_count:
                return None, "too_many_elements"
            if not {"kind", "pairs"} <= set(item) <= {"kind", "pairs", "title"}:
                return None, "schema_invalid"
            primary_count += 1
            raw_pairs = item.get("pairs")
            if not isinstance(raw_pairs, list) or not raw_pairs:
                return None, "schema_invalid"
            pairs: list[dict[str, str]] = []
            for pair in raw_pairs:
                if not isinstance(pair, Mapping) or not {"label", "value"} <= set(pair) <= {
                    "label",
                    "value",
                    "note",
                }:
                    return None, "schema_invalid"
                raw_label = pair.get("label")
                raw_value = pair.get("value")
                raw_note = pair.get("note", "")
                if (
                    not isinstance(raw_label, str)
                    or not isinstance(raw_value, str)
                    or not isinstance(raw_note, str)
                ):
                    return None, "schema_invalid"
                label = _norm_text(raw_label)
                value = _norm_text(raw_value)
                note = _norm_text(raw_note)
                if (
                    not label
                    or not value
                    or _display_width(label) > CARD_LABEL_UNITS
                    or _display_width(value) > _card_value_limit(4) * 3
                    or _display_width(note) > STAT_NOTE_UNITS
                ):
                    return None, "item_invalid"
                pairs.append({"label": label, "value": value, "note": note})
            block_total += len(pairs)
            if len(pairs) > MAX_CARDS:
                return None, "capacity_exceeded"
            card_title = item.get("title", "")
            if not isinstance(card_title, str):
                return None, "schema_invalid"
            card_title_norm = _norm_text(card_title)
            if len(card_title_norm) > MAX_TITLE_CHARS:
                return None, "title_invalid"
            elements.append(
                {
                    "kind": "cards",
                    "pairs": pairs,
                    "title": card_title_norm,
                }
            )
        elif kind == "bullets":
            if primary_count:
                return None, "too_many_elements"
            if not {"kind", "items"} <= set(item) <= {"kind", "items", "title"}:
                return None, "schema_invalid"
            primary_count += 1
            raw_items = item.get("items")
            if not isinstance(raw_items, list) or not raw_items:
                return None, "schema_invalid"
            items_out: list[str] = []
            for entry in raw_items:
                if not isinstance(entry, str):
                    return None, "schema_invalid"
                text = _norm_text(entry)
                if not text or _display_width(text) > _bullet_limit(MAX_BULLETS):
                    return None, "item_invalid"
                items_out.append(text)
            block_total += len(items_out)
            if len(items_out) > MAX_BULLETS:
                return None, "capacity_exceeded"
            bullet_title = item.get("title", "")
            if not isinstance(bullet_title, str):
                return None, "schema_invalid"
            bullet_title_norm = _norm_text(bullet_title)
            if len(bullet_title_norm) > MAX_TITLE_CHARS:
                return None, "title_invalid"
            elements.append(
                {
                    "kind": "bullets",
                    "items": items_out,
                    "title": bullet_title_norm,
                }
            )
        elif kind == "callout":
            if primary_count == 0:
                return None, "element_order_invalid"
            if callout_count:
                return None, "too_many_elements"
            if set(item) != {"kind", "text"}:
                return None, "schema_invalid"
            callout_count += 1
            callout_raw = item.get("text")
            if not isinstance(callout_raw, str):
                return None, "schema_invalid"
            callout_text = _norm_text(callout_raw)
            if not callout_text or _display_width(callout_text) > CALLOUT_UNITS:
                return None, "item_invalid"
            elements.append({"kind": "callout", "text": callout_text})
        else:
            return None, "unsupported_element"
    if primary_count != 1:
        return None, "schema_invalid"
    if block_total < 1 or block_total > MAX_PAGE_BLOCKS:
        return None, "capacity_exceeded"
    return {
        "title": title,
        "kicker": kicker,
        "elements": elements,
        "notes": _norm_text(raw_notes),
        "block_total": block_total,
    }, ""


def _fact_tokens(text: str) -> set[str]:
    normalized = unicodedata.normalize("NFKC", text)
    tokens: set[str] = set()
    for match in _CITATION_TOKEN_RE.findall(normalized):
        tokens.add(_compact(match))
    for match in _NUMBER_TOKEN_RE.findall(normalized):
        token = _compact(match)
        if token and (len(re.sub(r"\D", "", token)) >= 1):
            tokens.add(token)
    for match in _TERM_TOKEN_RE.findall(normalized):
        token = _compact(match)
        if len(token) < 3:
            continue
        if token.casefold() in _TERM_STOPWORDS:
            continue
        tokens.add(token)
    return tokens


def _fact_check(source_text: str, output_text: str) -> str:
    source_tokens = _fact_tokens(source_text)
    output_tokens = _fact_tokens(output_text)
    source_numbers = {token for token in source_tokens if re.search(r"\d", token)}
    output_numbers = {token for token in output_tokens if re.search(r"\d", token)}
    source_terms = source_tokens - source_numbers
    output_terms = output_tokens - output_numbers
    missing_numbers = sorted(source_numbers - output_numbers)
    missing_terms = sorted(source_terms - output_terms)
    if missing_numbers or missing_terms:
        return "facts_missing"
    invented_numbers = sorted(output_numbers - source_numbers)
    invented_terms = sorted(output_terms - source_terms)
    if invented_numbers or invented_terms:
        return "facts_invented"
    return ""


def _build_llm_prompt(
    *,
    title: str,
    kicker: str,
    units: Sequence[SemanticUnit],
    deterministic: SemanticSlide,
) -> str:
    lines = [unit.text for unit in sorted(units, key=lambda item: item.order)]
    payload = {
        "source_title": title,
        "source_kicker": kicker,
        "source_lines": lines[:80],
        "deterministic_blocks": [
            element.to_dict() for element in deterministic.elements
        ],
    }
    blob = json.dumps(payload, ensure_ascii=False, sort_keys=True)
    if len(blob) > MAX_LLM_PROMPT_CHARS:
        blob = blob[: MAX_LLM_PROMPT_CHARS - 1] + "…"
    return (
        "你是演示文稿内容编辑。把一页源 PPT 的碎片文本重构为适合 16:9 投影的语义大纲。\n"
        "严格只输出一个 JSON 对象，不要 markdown/解释。\n"
        "JSON schema: {\"title\": str, \"kicker\": str, "
        "\"elements\": [{\"kind\": \"cards\", \"pairs\": [{\"label\": str, \"value\": str}]} "
        "| {\"kind\": \"bullets\", \"items\": [str]} "
        "| {\"kind\": \"callout\", \"text\": str}], \"notes\": str}\n"
        "规则：\n"
        "1. elements 必须恰好包含 1 个主元素（cards 或 bullets）和可选 1 个 callout。\n"
        "2. 主元素条目数：cards 的 pairs 1–6，bullets 的 items 1–4（合计不超过 6）；"
        "callout 可选 1 个且必须放在主元素之后。\n"
        "3. 所有数字、单位、百分比、英文术语、接口/路径、引用标记必须原样保留，"
        "禁止编造新数字或事实。\n"
        "4. 标题改写为一句行动/结论句（<=40 字）；合并碎片为完整中文要点，"
        "不保留页码、页脚、孤立编号。\n"
        "5. 长度上限：卡片 label <=18 显示宽度，卡片 value <=78 显示宽度，"
        "要点每条 <=82 显示宽度，callout <=60 显示宽度；"
        "代码/配置块可概括但要保留关键标识符与数字。\n"
        f"源页信息（JSON）：{blob}"
    )


def _apply_llm_refinement(
    deterministic: SemanticSlide,
    *,
    units: Sequence[SemanticUnit],
    raw_lines: Sequence[str],
    slide_index: int,
    llm_backend: Any,
) -> SemanticSlide:
    source_text = "\n".join(
        part
        for part in [deterministic.title, deterministic.kicker, *(u.text for u in units)]
        if part
    )
    prompt = _build_llm_prompt(
        title=deterministic.title,
        kicker=deterministic.kicker,
        units=units,
        deterministic=deterministic,
    )
    try:
        raw_response = llm_backend.complete(prompt)
    except Exception as exc:
        deterministic.stats["llm_status"] = "fallback"
        deterministic.stats["llm_reason"] = f"request_error_{type(exc).__name__}"
        deterministic.warnings = tuple(
            _semantic_warning_lines(slide_index, deterministic.stats)
        )
        return deterministic
    try:
        from pptforge.roles.llm import extract_json

        payload = extract_json(str(raw_response))
    except Exception:
        deterministic.stats["llm_status"] = "fallback"
        deterministic.stats["llm_reason"] = "json_invalid"
        deterministic.warnings = tuple(
            _semantic_warning_lines(slide_index, deterministic.stats)
        )
        return deterministic
    validated, reason = _allowed_llm_payload(payload)
    if validated is None:
        deterministic.stats["llm_status"] = "rejected"
        deterministic.stats["llm_reason"] = reason
        deterministic.warnings = tuple(
            _semantic_warning_lines(slide_index, deterministic.stats)
        )
        return deterministic
    visible_parts: list[str] = [validated["title"], validated["kicker"]]
    for element in validated["elements"]:
        if element["kind"] == "cards":
            visible_parts.append(element.get("title", ""))
            for pair in element["pairs"]:
                visible_parts.extend([pair["label"], pair["value"], pair.get("note", "")])
        elif element["kind"] == "bullets":
            visible_parts.append(element.get("title", ""))
            visible_parts.extend(element["items"])
        else:
            visible_parts.append(element["text"])
    visible_text = "\n".join(part for part in visible_parts if part)
    fact_issue = _fact_check(source_text, visible_text)
    if fact_issue:
        deterministic.stats["llm_status"] = "rejected"
        deterministic.stats["llm_reason"] = fact_issue
        deterministic.warnings = tuple(
            _semantic_warning_lines(slide_index, deterministic.stats)
        )
        return deterministic
    new_elements: list[SlideElement] = []
    block_counts: dict[str, int] = {}
    llm_tails: list[str] = []
    try:
        for element in validated["elements"]:
            if element["kind"] == "cards":
                raw_pairs = [
                    LabelValue(
                        label=pair["label"],
                        value=pair["value"],
                        note=pair.get("note", ""),
                    )
                    for pair in element["pairs"]
                ]
                raw_pairs, _ = _fit_card_pairs(
                    raw_pairs,
                    label_limit=CARD_LABEL_UNITS,
                    value_limit=_card_value_limit(len(raw_pairs)),
                    max_value_lines=2 if len(raw_pairs) >= 5 else 3,
                    trimmed_notes=llm_tails,
                )
                pairs = tuple(raw_pairs)
                title_text = element.get("title", "")
                new_elements.append(
                    SlideElement(
                        kind="cards",
                        title=title_text,
                        pairs=pairs,
                    )
                )
                block_counts["cards"] = len(pairs)
            elif element["kind"] == "bullets":
                fitted_items, _ = _trim_items_budget(
                    list(element["items"]), trimmed_notes=llm_tails
                )
                items = tuple(fitted_items)
                title_text = element.get("title", "")
                new_elements.append(
                    SlideElement(
                        kind="bullets",
                        title=title_text,
                        items=items,
                    )
                )
                block_counts["bullets"] = len(items)
            else:
                callout_visible, callout_tail = _complete_prefix(
                    element["text"], CALLOUT_UNITS, split_colon=False
                )
                if callout_tail:
                    llm_tails.append(callout_tail)
                new_elements.append(
                    SlideElement(kind="callout", text=callout_visible or element["text"])
                )
                block_counts["callout"] = block_counts.get("callout", 0) + 1
    except DesignValidationError:
        deterministic.stats["llm_status"] = "rejected"
        deterministic.stats["llm_reason"] = "validation_failed"
        deterministic.warnings = tuple(
            _semantic_warning_lines(slide_index, deterministic.stats)
        )
        return deterministic
    primary = next(e for e in validated["elements"] if e["kind"] != "callout")
    role_hint = (
        "cards"
        if primary["kind"] == "cards" and len(primary["pairs"]) >= 2
        else (
            "key-points"
            if primary["kind"] == "bullets" and len(primary["items"]) >= 2
            else "content"
        )
    )
    stats = dict(deterministic.stats)
    stats["llm_status"] = "applied"
    stats["llm_reason"] = ""
    stats["blocks"] = dict(block_counts)
    archive_lines = _extract_archive_lines(raw_lines, extra=tuple(llm_tails))
    result = SemanticSlide(
        elements=tuple(new_elements),
        title=validated["title"],
        kicker=validated["kicker"] or deterministic.kicker,
        role_hint=role_hint,
        block_counts=block_counts,
        stats=stats,
        warnings=(),
        archive_lines=archive_lines,
        needs_archive=True,
        overflow_count=deterministic.overflow_count,
    )
    result.warnings = tuple(_semantic_warning_lines(slide_index, result.stats))
    return result


__all__ = [
    "MAX_BULLETS",
    "MAX_CALLOUT_CHARS",
    "MAX_CARDS",
    "MAX_ITEM_CHARS",
    "MAX_PAGE_BLOCKS",
    "MAX_TITLE_CHARS",
    "SEMANTIC_ENGINE_VERSION",
    "SEMANTIC_SCHEMA_VERSION",
    "CleanedSlide",
    "NoiseProfile",
    "SemanticSlide",
    "SemanticUnit",
    "build_noise_profile",
    "clean_slide_units",
    "is_llm_enabled",
    "archive_lines_from_raw",
    "reconstruct_slide_body",
    "resolve_llm_backend",
    "semantic_warning_lines",
]
