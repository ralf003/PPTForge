"""AESTH-010a 内容层语义重构基础库（Part A：清洗 / 文本宽度 / 拟合预算 / 归档）。

纯离线确定性原语，供后续 Part B/C 聚类/重建与 content_outline 集成复用：
- 去噪清污：严格边缘带页眉页脚、页码、孤立编号、装饰符号、同 shape 去重；
- 文本处理：grapheme 宽度、完整分句/有界 grapheme 前缀、长文本切分、卡片/要点拟合预算；
- 归档：skipped/trimmed/overflow 原文按行/字符预算归档（extra 优先）。
"""

from __future__ import annotations

import math
import re
import unicodedata
from collections import Counter
from collections.abc import Mapping, Sequence
from dataclasses import dataclass, field
from types import MappingProxyType
from typing import TYPE_CHECKING, Any

if TYPE_CHECKING:
    from pptforge.design.html_template import LabelValue

SEMANTIC_SCHEMA_VERSION = 1


SEMANTIC_ENGINE_VERSION = "1.0.0"


MAX_BULLETS = 4


MAX_ITEM_CHARS = 300


MAX_CALLOUT_CHARS = 360


MAX_ARCHIVE_LINES = 120


MAX_ARCHIVE_CHARS = 6000


_NOISE_PAGE_PATTERNS: tuple[re.Pattern[str], ...] = (
    re.compile(r"^\d{1,3}\s*[/／]\s*\d{1,3}$"),
    re.compile(r"^第\s*\d{1,3}\s*页$"),
    re.compile(r"^(?:page|p\.?)\s*\d{1,3}(?:\s*[/／]\s*\d{1,3})?$", re.IGNORECASE),
)


_SHORT_NUMBER_RE = re.compile(r"^\d{1,3}$")


_PAGE_NUMBER_FULL_RE = re.compile(r"^\d{1,3}\s*[/／]\s*\d{1,3}$")


_LIST_MARKER_RE = re.compile(r"^\s*[·•●▪◦‣]+\s*")


_DASH_MARKER_RE = re.compile(r"^\s*([-–—*])\s+(.+)$")


_SENTENCE_END_RE = re.compile(r"[。！？!?]$")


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
    """整稿重复页眉/页脚文本（规范化后）集合；repeated_counts 为只读 mapping（实例不可哈希）。"""

    repeated_texts: frozenset[str] = frozenset()
    repeated_counts: Mapping[str, int] = field(
        default_factory=lambda: MappingProxyType({})
    )


@dataclass
class CleanedSlide:
    """单页去噪结果（保留原文行用于 notes 归档）。"""

    kept: list[SemanticUnit] = field(default_factory=list)
    skipped_counts: dict[str, int] = field(default_factory=dict)
    duplicate_count: int = 0
    raw_lines: list[str] = field(default_factory=list)


def _compact(text: str) -> str:
    return re.sub(r"\s+", "", unicodedata.normalize("NFKC", text)).casefold()


def _strip_list_markers(text: str) -> tuple[str, bool]:
    """剥离列表标记；保留叙事破折号（—/– 及数字/百分比开头的 dash）。"""
    cleaned = text.strip()
    marked = False
    while True:
        match = _LIST_MARKER_RE.match(cleaned)
        if match:
            cleaned = cleaned[match.end() :].strip()
            marked = True
            continue
        dash_match = _DASH_MARKER_RE.match(cleaned)
        if dash_match:
            dash, rest = dash_match.group(1), dash_match.group(2).strip()
            if dash in "-*" and rest and not re.match(r"^[\d%％¥$€£]", rest):
                cleaned = rest
                marked = True
                continue
        break
    return cleaned, marked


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
            key = _compact(_strip_list_markers(unit.text)[0])
            if len(key) < 2 or key in seen:
                continue
            seen.add(key)
            counts[key] += 1
    threshold = max(2, math.ceil(len(slides) * 0.5))
    repeated = frozenset(key for key, count in counts.items() if count >= threshold)
    return NoiseProfile(
        repeated_texts=repeated,
        repeated_counts=MappingProxyType(
            {key: counts[key] for key in sorted(repeated)}
        ),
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
    del slide_index
    edge = _is_edge_band(unit, slide_height)
    leading_zero = candidate.startswith("0") and len(candidate) > 1
    return edge or leading_zero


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
        cleaned, marker_removed = _strip_list_markers(text)
        bullet_marked = unit.bullet_marked or marker_removed
        if not cleaned:
            skipped["decorative_symbol"] += 1
            raw_lines.append(text)
            continue
        compact_text = _compact(cleaned)
        if not compact_text:
            skipped["decorative_symbol"] += 1
            raw_lines.append(text)
            continue
        if compact_text in profile.repeated_texts and _is_edge_band(unit, slide_height):
            skipped["repeated_header_footer"] += 1
            raw_lines.append(text)
            continue
        if _is_page_number(cleaned) and _is_edge_band(unit, slide_height):
            skipped["page_number"] += 1
            raw_lines.append(text)
            continue
        probe_unit = unit
        if cleaned != text:
            probe_unit = SemanticUnit(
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
        if _is_isolated_number(probe_unit, slide_index, slide_height):
            skipped["isolated_number"] += 1
            raw_lines.append(text)
            continue
        has_word = bool(re.search(r"[\w\u4e00-\u9fff]", cleaned))
        has_code_punct = bool(re.search(r"[{}\[\]();=<>]", cleaned))
        if not has_word and not has_code_punct:
            skipped["decorative_symbol"] += 1
            raw_lines.append(text)
            continue
        dedupe_key = (unit.element_id, compact_text)
        if dedupe_key in seen_shape_text:
            duplicate_count += 1
            raw_lines.append(text)
            continue
        seen_shape_text.add(dedupe_key)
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
    if not text.strip():
        return []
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
                clusters = _grapheme_clusters(segment)
                chunk: list[str] = []
                chunk_chars = 0
                for cluster in clusters:
                    cluster_len = len(cluster)
                    if chunk and chunk_chars + cluster_len > limit:
                        pieces.append("".join(chunk))
                        chunk = []
                        chunk_chars = 0
                    chunk.append(cluster)
                    chunk_chars += cluster_len
                if chunk:
                    pieces.append("".join(chunk))
                continue
            if buffer and len(buffer) + len(segment) > limit:
                pieces.append(buffer)
                buffer = segment
            else:
                buffer = _join_fragments(buffer, segment)
        if buffer:
            pieces.append(buffer)
    if not pieces:
        return []
    chunks: list[str] = []
    current = ""
    for piece in pieces:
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
    return chunks


def _split_items(items: Sequence[str]) -> list[str]:
    out: list[str] = []
    for item in items:
        out += [item] if not item.strip() else _split_long_text(item, MAX_ITEM_CHARS)
    return out


CARD_LABEL_UNITS = 18


CALLOUT_UNITS = 60


TIMELINE_VALUE_UNITS = 60


STAT_LABEL_UNITS = 70


STAT_NOTE_UNITS = 24


STAT_TEXT_UNITS = 80


_NEWLINE_DISPLAY_WIDTH = 2


def _grapheme_clusters(text: str) -> list[str]:
    clusters: list[str] = []
    join_next = False
    for ch in text:
        codepoint = ord(ch)
        regional_pair = (
            bool(clusters)
            and len(clusters[-1]) == 1
            and 0x1F1E6 <= ord(clusters[-1]) <= 0x1F1FF
            and 0x1F1E6 <= codepoint <= 0x1F1FF
        )
        if clusters and (
            join_next
            or ch == "\u200d"
            or unicodedata.combining(ch)
            or unicodedata.category(ch) in ("Mn", "Me")
            or ch in ("\ufe0e", "\ufe0f")
            or 0x1F3FB <= codepoint <= 0x1F3FF
            or regional_pair
        ):
            clusters[-1] += ch
        else:
            clusters.append(ch)
        join_next = ch == "\u200d"
    return clusters


def _cluster_width(cluster: str) -> int:
    if not cluster:
        return 0
    first = cluster[0]
    if first == "\n":
        return _NEWLINE_DISPLAY_WIDTH
    codepoint = ord(first)
    if (
        unicodedata.category(first) in ("Mn", "Me", "Cf")
        or first in ("\ufe0e", "\ufe0f")
        or 0x1F3FB <= codepoint <= 0x1F3FF
    ):
        return 0
    if 0x1F1E6 <= codepoint <= 0x1F1FF:
        return 2
    if 0x1F000 <= codepoint <= 0x1FAFF:
        return 2
    if "\ufe0f" in cluster or "\u200d" in cluster or "\u20e3" in cluster:
        return 2
    if unicodedata.east_asian_width(first) in ("W", "F"):
        return 2
    return 1


def _display_width(text: str) -> int:
    return sum(_cluster_width(cluster) for cluster in _grapheme_clusters(text))


def _split_top_level(
    text: str, delimiters: str, *, keep_whitespace: bool = False
) -> list[str]:
    """按顶层分隔符切分（忽略括号/成对引号内分隔符），保留分隔符。"""
    pieces: list[str] = []
    buffer: list[str] = []
    stack: list[str] = []
    quote_close = ""
    brackets = {"（": "）", "(": ")", "【": "】", "[": "]", "《": "》"}
    closer_map = {"“": "”", "‘": "’", '"': '"', "'": "'"}
    last_occurrence = {
        closing: text.rfind(closing) for closing in set(closer_map.values())
    }
    for index, ch in enumerate(text):
        buffer.append(ch)
        if quote_close:
            if ch == quote_close:
                quote_close = ""
            continue
        if ch in brackets:
            stack.append(brackets[ch])
        elif stack and ch == stack[-1]:
            stack.pop()
        elif ch in closer_map:
            closing = closer_map[ch]
            if ch == "'":
                previous = text[index - 1] if index > 0 else ""
                following = text[index + 1] if index + 1 < len(text) else ""
                if previous and (previous.isalnum() or previous == "_"):
                    continue
                if not following or following.isspace():
                    continue
            if last_occurrence.get(closing, -1) > index:
                quote_close = closing
        if not stack and not quote_close and ch in delimiters:
            pieces.append("".join(buffer))
            buffer = []
    if buffer:
        pieces.append("".join(buffer))
    if keep_whitespace:
        return pieces
    return [piece for piece in pieces if piece.strip()]


def _bounded_grapheme_prefix(text: str, limit: int, *, char_mode: bool = False) -> tuple[str, str]:
    if not text or limit <= 0:
        return "", text
    clusters = _grapheme_clusters(text)
    parts: list[str] = []
    total = 0
    consumed = 0
    for cluster in clusters:
        width = len(cluster) if char_mode else _cluster_width(cluster)
        if total + width > limit:
            if char_mode and consumed == 0:
                parts.append(cluster)
                consumed += len(cluster)
            break
        parts.append(cluster)
        total += width
        consumed += len(cluster)
    return "".join(parts), text[consumed:]


def _can_join_boundary(left: str, right: str) -> bool:
    if not left or not right:
        return False
    a, b = left[-1], right[0]
    return (
        a == "\u200d"
        or b == "\u200d"
        or unicodedata.combining(b) != 0
        or unicodedata.category(b) in ("Mn", "Me")
        or b in ("\ufe0e", "\ufe0f")
        or 0x1F3FB <= ord(b) <= 0x1F3FF
        or (0x1F1E6 <= ord(a) <= 0x1F1FF and 0x1F1E6 <= ord(b) <= 0x1F1FF)
    )


def _complete_prefix(
    text: str, limit: int, *, char_mode: bool = False, split_colon: bool = True
) -> tuple[str, str]:
    """保留完整分句/短语前缀（不生成机械省略号）；返回 (可见文本, 余下文本)。"""
    cleaned = text

    def size(value: str) -> int:
        return len(value) if char_mode else _display_width(value)

    if not cleaned:
        return "", ""
    if limit <= 0:
        return "", cleaned
    if size(cleaned) <= limit:
        return cleaned, ""
    units = _split_top_level(
        cleaned, "\n。！？!?；;|｜", keep_whitespace=True
    )
    pieces: list[str] = []
    sub_delimiters = "，,、：:" if split_colon else "，,、"
    for unit in units:
        if size(unit) <= limit:
            pieces.append(unit)
            continue
        sub_parts = _split_top_level(unit, sub_delimiters, keep_whitespace=True)
        if len(sub_parts) == 1:
            pieces.append(unit)
        else:
            pieces.extend(sub_parts)
    visible_parts: list[str] = []
    visible_width = 0
    rest: list[str] = []
    for piece in pieces:
        piece_width = size(piece)
        if not rest:
            joined = "".join(visible_parts)
            if _can_join_boundary(joined, piece):
                candidate = joined + piece
                candidate_width = size(candidate)
                fits = candidate_width <= limit
            else:
                candidate_width = visible_width + piece_width
                fits = candidate_width <= limit
            if fits:
                visible_parts.append(piece)
                visible_width = candidate_width
                continue
        rest.append(piece)
    visible = "".join(visible_parts)
    remainder = "".join(rest)
    if not visible and pieces:
        first = pieces[0]
        if size(first) > limit:
            bounded, tail = _bounded_grapheme_prefix(
                first, limit, char_mode=char_mode
            )
            if not bounded:
                return "", cleaned
            visible = bounded
            remainder = tail + "".join(pieces[1:])
        else:
            visible = first
            remainder = "".join(pieces[1:])
    if remainder:
        stripped = visible.rstrip(" \t\r\n，,、；;：:|｜")
        if stripped:
            suffix = visible[len(stripped) :]
            visible = stripped
            if suffix:
                remainder = suffix + remainder
    if not visible:
        return "", remainder or cleaned
    return visible, remainder


def _trim_to_width(
    text: str, limit: int, *, split_colon: bool = True
) -> tuple[str, str]:
    return _complete_prefix(text, limit, char_mode=False, split_colon=split_colon)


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
                break
            cleaned = line.strip()
            if not cleaned:
                continue
            key = _compact(cleaned)
            if key in seen:
                continue
            if total_chars + len(cleaned) + 1 > MAX_ARCHIVE_CHARS:
                remaining = MAX_ARCHIVE_CHARS - total_chars - 1
                if remaining <= 0:
                    break
                prefix, _ = _bounded_grapheme_prefix(
                    cleaned, remaining, char_mode=True
                )
                if not prefix or len(prefix) > remaining:
                    continue
                cleaned = prefix
                key = _compact(cleaned)
                if key in seen:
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


def _safe_int(value: Any) -> int:
    try:
        return int(value)
    except (TypeError, ValueError, OverflowError):
        return 0


def _semantic_warning_lines(
    slide_index: int, stats: Mapping[str, Any]
) -> list[str]:
    lines: list[str] = []
    safe_slide = _safe_int(slide_index)
    skipped = stats.get("skipped") or {}
    if isinstance(skipped, Mapping) and skipped:
        parts: list[str] = []
        for code, count in sorted(skipped.items(), key=lambda item: str(item[0])):
            safe_code = re.sub(r"[^A-Za-z0-9_]", "_", str(code))
            safe_count = _safe_int(count)
            if safe_count:
                parts.append(f"{safe_code}={safe_count}")
        if parts:
            lines.append(f"P{safe_slide}: noise_skipped[{','.join(parts)}]")
    duplicate_count = _safe_int(stats.get("duplicate_units", 0))
    if duplicate_count:
        lines.append(f"P{safe_slide}: duplicate_units={duplicate_count}")
    merged = _safe_int(stats.get("merged_units", 0))
    if merged:
        lines.append(f"P{safe_slide}: merged_units={merged}")
    overflow = _safe_int(stats.get("overflow_units", 0))
    if overflow:
        lines.append(f"P{safe_slide}: overflow_to_notes={overflow}")
    trimmed = _safe_int(stats.get("trimmed_units", 0))
    if trimmed:
        lines.append(f"P{safe_slide}: trimmed_to_notes={trimmed}")
    return lines


def semantic_warning_lines(slide_index: int, stats: Mapping[str, Any]) -> list[str]:
    """脱敏的结构化语义警告（仅页号/固定码/计数，不含源正文）。"""
    return _semantic_warning_lines(slide_index, stats)



def _split_brackets(text: str) -> list[str]:
    """在顶层括号边界切分（括号内容保持完整；类型不匹配 closer 按普通字符）。"""
    pieces: list[str] = []
    buffer: list[str] = []
    pairs = {"（": "）", "(": ")", "【": "】", "[": "]", "《": "》"}
    stack: list[str] = []
    for ch in text:
        if not stack and ch in pairs and buffer:
            pieces.append("".join(buffer))
            buffer = [ch]
            stack.append(pairs[ch])
            continue
        buffer.append(ch)
        if ch in pairs:
            stack.append(pairs[ch])
        elif stack and ch == stack[-1]:
            stack.pop()
            if not stack:
                pieces.append("".join(buffer))
                buffer = []
    if buffer:
        pieces.append("".join(buffer))
    return [piece for piece in pieces if piece]


def _split_ws_chunks(text: str, limit: int) -> list[str]:
    tokens: list[str] = []
    buf = pend = quote = ""
    brackets = {"（": "）", "(": ")", "【": "】", "[": "]", "《": "》"}
    qmap = {"“": "”", "‘": "’", '"': '"', "'": "'"}
    stack: list[str] = []
    for i, ch in enumerate(text):
        if quote:
            buf += pend + ch
            pend = ""
            if ch == quote:
                quote = ""
            continue
        close = qmap.get(ch, "")
        if close:
            prev = text[i - 1] if i else ""
            nxt = text[i + 1] if i + 1 < len(text) else ""
            if (
                ch == "'"
                and ((prev and (prev.isalnum() or prev == "_")) or not nxt or nxt.isspace())
            ) or text.rfind(close) <= i:
                close = ""
            if close:
                quote = close
                buf += pend + ch
                pend = ""
                continue
        if ch in brackets:
            stack.append(brackets[ch])
        elif stack and ch == stack[-1]:
            stack.pop()
        if not stack and ch.isspace():
            if buf:
                tokens.append(buf)
                buf = ""
            pend += ch
        else:
            buf += pend + ch
            pend = ""
    if buf:
        tokens.append(buf)
    if pend:
        tokens.append(pend)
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
    if current:
        out.append(current)
    return out


def _expand_complete_units(text: str, limit: int) -> list[str]:
    units: list[str] = []
    normalized = text
    urls = re.findall(r"https?://[A-Za-z0-9._~:/?#@!$&*+;=%-]+", normalized)
    placeholders: dict[str, str] = {}
    nonce = "U"
    while nonce in normalized:
        nonce += "Z"
    idx_width = max(2, len(str(max(len(urls) - 1, 0))))
    for idx, url in enumerate(urls):
        base = f"{nonce}{idx:0{idx_width}d}"
        placeholder = base + ("x" * max(0, len(url) - len(base)))
        placeholders[placeholder] = url
        normalized = normalized.replace(url, placeholder, 1)

    def restore(value: str) -> str:
        for placeholder, url in placeholders.items():
            if placeholder in value:
                value = value.replace(placeholder, url)
        return value

    for unit in _split_top_level(normalized, "\n。！？!?；;|｜", keep_whitespace=True):
        if not unit.strip() or _display_width(unit) <= limit:
            units.append(unit)
            continue
        expanded: list[str] = []
        for part in _split_top_level(unit, "，,：:、", keep_whitespace=True):
            if not part.strip() or _display_width(part) <= limit or _is_protected_span(part):
                expanded.append(part)
            else:
                for piece in _split_brackets(part):
                    if _display_width(piece) <= limit or _is_protected_span(piece):
                        expanded.append(piece)
                    else:
                        expanded.extend(_split_ws_chunks(piece, limit))
        for piece in expanded:
            if _display_width(piece) <= limit or _is_protected_span(piece):
                units.append(piece)
            else:
                units.extend(_split_ws_chunks(piece, limit))
    combined: list[str] = []
    pending = ""
    for unit in units:
        if not unit:
            continue
        if not unit.strip():
            if combined:
                combined[-1] += unit
            else:
                pending += unit
            continue
        combined.append(pending + unit)
        pending = ""
    if pending:
        if combined:
            combined[-1] += pending
        else:
            combined.append(pending)
    return [restore(unit) for unit in combined]


def _bullet_limit(count: int) -> int:
    if count >= 5:
        return 52
    if count == 4:
        return 82
    return 86 if count >= 2 else 150


_SPAN_PAIRS = {
    "（": "）", "(": ")", "【": "】", "[": "]", "《": "》",
    "“": "”", "‘": "’", '"': '"',
}


def _is_protected_span(text: str) -> bool:
    s = text.strip()
    return len(s) >= 2 and s[0] in _SPAN_PAIRS and s[-1] == _SPAN_PAIRS[s[0]]


def _fit_card_value(text: str, limit: int, max_lines: int) -> tuple[str, str]:
    """排成 ≤max_lines 行，保留换行/边界空白；span 不拆且两侧平衡。"""
    if not text.strip():
        return "", text
    if max_lines <= 0:
        return "", text
    source_balanced = _spans_balanced(text)
    lines: list[str] = [""]
    soft_breaks: list[bool] = []
    remainder_parts: list[str] = []
    stopped = False
    for hard_index, hard_line in enumerate(text.split("\n")):
        if hard_index:
            if stopped:
                remainder_parts.append("\n")
            elif len(lines) < max_lines:
                lines.append("")
                soft_breaks.append(False)
            else:
                remainder_parts.append("\n")
                stopped = True
        if stopped:
            remainder_parts.append(hard_line)
            continue
        units = (
            [hard_line]
            if hard_line and not hard_line.strip()
            else _expand_complete_units(hard_line, limit)
        )
        for unit in units:
            if stopped:
                remainder_parts.append(unit)
                continue
            width = _display_width(unit)
            if width <= limit:
                if _display_width(lines[-1] + unit) <= limit:
                    lines[-1] += unit
                elif len(lines) < max_lines:
                    lines.append(unit)
                    soft_breaks.append(True)
                else:
                    remainder_parts.append(unit)
                    stopped = True
                continue
            if _is_protected_span(unit):
                remainder_parts.append(unit)
                stopped = True
                continue
            options: list[tuple[int | None, int]] = []
            if (space := limit - _display_width(lines[-1])) > 0:
                options.append((len(lines) - 1, space))
            if len(lines) < max_lines:
                options.append((None, limit))
            placed = False
            for target, space in options:
                bounded, tail = _bounded_grapheme_prefix(unit, space)
                balanced = not source_balanced or (
                    _spans_balanced(bounded, unit)
                    and _spans_balanced(tail, unit)
                )
                if not bounded or not balanced:
                    continue
                if target is None:
                    lines.append(bounded)
                    soft_breaks.append(True)
                else:
                    lines[target] += bounded
                if tail:
                    remainder_parts.append(tail)
                    stopped = True
                placed = True
                break
            if not placed:
                remainder_parts.append(unit)
                stopped = True
    remainder = "".join(remainder_parts)
    if remainder:
        last_line = lines[-1]
        sentence_matches = list(re.finditer(r"[。！？!?]", last_line))
        if sentence_matches and sentence_matches[-1].end() < len(last_line):
            sentence_end = sentence_matches[-1].end()
            prefix = last_line[:sentence_end]
            suffix = last_line[sentence_end:]
            if not source_balanced or (
                _spans_balanced(prefix, last_line) and _spans_balanced(suffix, last_line)
            ):
                remainder = suffix + remainder
                lines[-1] = prefix
    for index in range(len(lines) - 1):
        line = lines[index]
        if line.endswith("/") and line != "/" and soft_breaks[index]:
            moved = "/" + lines[index + 1]
            if _display_width(moved) <= limit:
                lines[index] = line[:-1]
                lines[index + 1] = moved
    if remainder:
        last_line = lines[-1]
        stripped_line = last_line.rstrip("，,、；;：:|｜")
        suffix = last_line[len(stripped_line) :]
        if stripped_line and suffix:
            lines[-1] = stripped_line
            remainder = suffix + remainder
    return "\n".join(lines), remainder


def _new_label_value(label: str, value: str, note: str = "") -> Any:
    from pptforge.design.html_template import LabelValue as PairValue

    return PairValue(label=label, value=value, note=note)


def _rebuild_pair(pair: Any, label: str, value: str, note: str) -> Any:
    from pptforge.design.html_template import LabelValue as PairValue

    if label and value:
        return _new_label_value(label=label, value=value, note=note)
    if isinstance(pair, PairValue):
        fresh = object.__new__(PairValue)
        for key, val in (("label", label), ("value", value), ("note", note)):
            object.__setattr__(fresh, key, val)
        return fresh
    return type(pair)(label=label, value=value, note=note)


def _double_quote_delims(text: str) -> int:
    count, opened = 0, False
    for i, ch in enumerate(text):
        if ch == '"' and (opened or not (i and text[i - 1].isdigit())):
            opened = not opened
            count += 1
    return count


def _spans_balanced(text: str, source: str | None = None) -> bool:
    ref = text if source is None else source
    stack: list[str] = []
    pairs = {"（": "）", "(": ")", "【": "】", "[": "]", "《": "》"}
    closing = set(pairs.values())
    for ch in text:
        if ch in pairs:
            stack.append(pairs[ch])
        elif ch in closing:
            if not stack or stack.pop() != ch:
                return False
    if stack:
        return False
    if "“" in ref and "”" in ref and text.count("“") != text.count("”"):
        return False
    if "‘" in ref and "’" in ref and text.count("‘") != text.count("’"):
        return False
    if _double_quote_delims(ref) >= 2 and _double_quote_delims(text) % 2:
        return False
    return True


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
        if label == pair.label and value == pair.value and note == pair.note:
            out.append(pair)
            continue
        if (
            not (pair.label or pair.value)
            or (pair.label and not label)
            or (pair.value and not value)
        ):
            if not (label_tail or value_tail or note_tail):
                trimmed += 1
            if trimmed_notes is not None:
                for part in (label, value, note):
                    if part:
                        trimmed_notes.append(part)
            continue
        out.append(_rebuild_pair(pair, label, value, note))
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
        if label == pair.label and value == pair.value and note == pair.note:
            out.append(pair)
            continue
        if (
            not (pair.label or pair.value)
            or (pair.label and not label)
            or (pair.value and not value)
        ):
            if not (label_tail or value_tail or note_tail):
                trimmed += 1
            if trimmed_notes is not None:
                for part in (label, value, note):
                    if part:
                        trimmed_notes.append(part)
            continue
        out.append(_rebuild_pair(pair, label, value, note))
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
        if not item.strip():
            trimmed += 1
            if trimmed_notes is not None and item:
                trimmed_notes.append(item)
            continue
        visible, tail = _fit_card_value(item, limit, 1)
        if tail:
            trimmed += 1
            if trimmed_notes is not None:
                trimmed_notes.append(tail)
        if visible:
            out.append(visible)
    return out, trimmed


def _pair_bullet_text(pair: LabelValue) -> str:
    text = f"{pair.label}：{pair.value}" if pair.label and pair.value else (
        pair.label or pair.value
    )
    if pair.note:
        text = _join_parts([text, pair.note], "；")
    return text


def _fallback_bullet_items(
    pairs: Sequence[LabelValue],
    *,
    overflow_notes: list[str],
    extra_items: Sequence[str] = (),
) -> tuple[list[str], int, int]:
    blank_extras = [item for item in extra_items if not item.strip()]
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
    if blank_extras:
        overflow_notes.extend(item for item in blank_extras if item)
        trimmed += len(blank_extras)
    return items, overflow, trimmed

__all__ = [
    "SEMANTIC_SCHEMA_VERSION",
    "SEMANTIC_ENGINE_VERSION",
    "MAX_BULLETS",
    "MAX_ITEM_CHARS",
    "MAX_CALLOUT_CHARS",
    "MAX_ARCHIVE_LINES",
    "MAX_ARCHIVE_CHARS",
    "SemanticUnit",
    "NoiseProfile",
    "CleanedSlide",
    "build_noise_profile",
    "clean_slide_units",
    "CARD_LABEL_UNITS",
    "CALLOUT_UNITS",
    "TIMELINE_VALUE_UNITS",
    "STAT_LABEL_UNITS",
    "STAT_NOTE_UNITS",
    "STAT_TEXT_UNITS",
    "archive_lines_from_raw",
    "semantic_warning_lines",
]
