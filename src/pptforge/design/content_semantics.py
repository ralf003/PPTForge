"""AESTH-010a Part A 基础原语。

纯离线确定性原语，供 B/C 复用：
- 去噪清污：严格边缘带页眉页脚、页码、孤立编号、装饰符号、同 shape 去重；
- 文本处理：宽度/分句/前缀/长文本/卡片拟合；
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

from pptforge.design.errors import DesignValidationError

if TYPE_CHECKING:
    from pptforge.design.html_template import LabelValue, SlideElement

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
        out.extend(_split_long_text(item, MAX_ITEM_CHARS))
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
    """顶层括号切分；不匹配 closer 按字面。"""
    ps: list[str] = []
    buf: list[str] = []
    pairs = {"（": "）", "(": ")", "【": "】", "[": "]", "《": "》"}
    st: list[str] = []
    for ch in text:
        if ch in pairs:
            if not st and buf:
                ps.append("".join(buf))
                buf = []
            buf.append(ch)
            st.append(pairs[ch])
            continue
        buf.append(ch)
        if st and ch == st[-1]:
            st.pop()
            if not st:
                ps.append("".join(buf))
                buf = []
    if buf:
        ps.append("".join(buf))
    return [p for p in ps if p]


def _split_ws_chunks(text: str, limit: int) -> list[str]:
    ts: list[str] = []
    buf = pend = quote = ""
    br = {"（": "）", "(": ")", "【": "】", "[": "]", "《": "》"}
    qm = {"“": "”", "‘": "’", '"': '"', "'": "'"}
    stack: list[str] = []
    for i, ch in enumerate(text):
        if quote:
            buf += pend + ch
            pend = ""
            if ch == quote:
                quote = ""
            continue
        close = qm.get(ch, "")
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
        if ch in br:
            stack.append(br[ch])
        elif stack and ch == stack[-1]:
            stack.pop()
        if not stack and ch.isspace():
            if buf:
                ts.append(buf)
                buf = ""
            pend += ch
        else:
            buf += pend + ch
            pend = ""
    if buf:
        ts.append(buf)
    if pend:
        ts.append(pend)
    mt: list[str] = []
    i = 0
    while i < len(ts):
        a = ts[i]
        if i + 1 < len(ts):
            b = ts[i + 1]
            if (
                re.search(r"[\d%％]$", a.rstrip())
                and re.match(r"^[\u4e00-\u9fff]", b.lstrip())
            ) or (
                re.search(r"[\u4e00-\u9fff]$", a.rstrip())
                and re.match(r"^\d", b.lstrip())
            ):
                mt.append(a + b)
                i += 2
                continue
        mt.append(a)
        i += 1
    out: list[str] = []
    cur = ""
    for tok in mt:
        if cur and _display_width(cur + tok) > limit:
            out.append(cur)
            cur = tok
        else:
            cur += tok
    if cur:
        out.append(cur)
    return out


def _expand_complete_units(text: str, limit: int) -> list[str]:
    us: list[str] = []
    s = text
    urls = re.findall(r"https?://[A-Za-z0-9._~:/?#@!$&*+;=%-]+", s)
    ph: dict[str, str] = {}
    nonce = "U"
    while nonce in s:
        nonce += "Z"
    w = max(2, len(str(max(len(urls) - 1, 0))))
    for i, u in enumerate(urls):
        b = f"{nonce}{i:0{w}d}"
        p = b + ("x" * max(0, len(u) - len(b)))
        ph[p] = u
        s = s.replace(u, p, 1)

    def rest(v: str) -> str:
        for p, u in ph.items():
            if p in v:
                v = v.replace(p, u)
        return v

    for u in _split_top_level(s, "\n。！？!?；;|｜", keep_whitespace=True):
        if not u.strip() or _display_width(u) <= limit:
            us.append(u)
            continue
        ex: list[str] = []
        for part in _split_top_level(u, "，,：:、", keep_whitespace=True):
            if not part.strip() or _display_width(part) <= limit or _is_protected_span(part):
                ex.append(part)
            else:
                for piece in _split_brackets(part):
                    if _display_width(piece) <= limit or _is_protected_span(piece):
                        ex.append(piece)
                    else:
                        ex.extend(_split_ws_chunks(piece, limit))
        for piece in ex:
            if _display_width(piece) <= limit or _is_protected_span(piece):
                us.append(piece)
            else:
                us.extend(_split_ws_chunks(piece, limit))
    cb: list[str] = []
    pend = ""
    for u in us:
        if not u:
            continue
        if not u.strip():
            if cb:
                cb[-1] += u
            else:
                pend += u
            continue
        cb.append(pend + u)
        pend = ""
    if pend:
        if cb:
            cb[-1] += pend
        else:
            cb.append(pend)
    return [rest(u) for u in cb]


def bullet_limit(count: int) -> int:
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
    """≤max_lines 行；平衡源不拆 span。"""
    if not text.strip() or max_lines <= 0:
        return "", text
    bl = _spans_balanced(text)
    o = [""]
    sf = [True]
    rm = []
    st = False

    def ok(s: str) -> bool:
        return not bl or _spans_balanced(s, text)

    def rj(u: str) -> None:
        nonlocal st
        if len(o) > 1 and not o[-1] and not sf[-1]:
            o.pop()
            sf.pop()
            rm.append("\n")
        rm.append(u)
        st = True

    for ix, ln in enumerate(text.split("\n")):
        if ix:
            if st:
                rm.append("\n")
            elif len(o) < max_lines:
                o.append("")
                sf.append(False)
            else:
                rm.append("\n")
                st = True
        if st:
            rm.append(ln)
            continue
        us = [ln] if ln and not ln.strip() else _expand_complete_units(ln, limit)
        for u in us:
            if st:
                rm.append(u)
                continue
            if _display_width(u) <= limit:
                cd = o[-1] + u
                if _display_width(cd) <= limit:
                    if ok(cd):
                        o[-1] = cd
                    else:
                        rj(u)
                    continue
                if len(o) < max_lines and ok(u):
                    o.append(u)
                    sf.append(True)
                else:
                    rj(u)
                continue
            if _is_protected_span(u):
                rj(u)
                continue
            op: list[tuple[int | None, int]] = []
            if (spc := limit - _display_width(o[-1])) > 0:
                op.append((len(o) - 1, spc))
            if len(o) < max_lines:
                op.append((None, limit))
            for tg, spc in op:
                a, b = _bounded_grapheme_prefix(u, spc)
                if not a:
                    continue
                li = a if tg is None else o[tg] + a
                if not ok(li) or (b and not ok(b)):
                    continue
                if tg is None:
                    o.append(a)
                    sf.append(True)
                else:
                    o[tg] = li
                if b:
                    rm.append(b)
                    st = True
                break
            else:
                rj(u)
    rs = "".join(rm)
    if rs:
        ll = o[-1]
        ms = list(re.finditer(r"[。！？!?]", ll))
        if ms and ms[-1].end() < len(ll):
            pos = ms[-1].end()
            a, b = ll[:pos], ll[pos:]
            if (not bl or (ok(a) and ok(b))) and _spans_balanced(a, ll) and _spans_balanced(b, ll):
                rs = b + rs
                o[-1] = a
    for i in range(len(o) - 1):
        if o[i].endswith("/") and o[i] != "/" and sf[i + 1]:
            mv = "/" + o[i + 1]
            if _display_width(mv) <= limit and (not bl or (ok(o[i][:-1]) and ok(mv))):
                o[i] = o[i][:-1]
                o[i + 1] = mv
    if rs:
        ll = o[-1]
        s = ll.rstrip("，,、；;：:|｜")
        if s and len(s) < len(ll) and (not bl or (ok(s) and ok(ll[len(s) :]))):
            rs = ll[len(s) :] + rs
            o[-1] = s
    while len(o) > 1 and not o[-1]:
        o.pop()
        sf.pop()
        rs = "\n" + rs
    vs = "\n".join(o)
    if bl and vs and not (ok(vs) and ok(rs)):
        return "", text
    return vs, rs


def _new_label_value(label: str, value: str, note: str = "") -> LabelValue:
    from pptforge.design.html_template import LabelValue as PairValue

    return PairValue(label=label, value=value, note=note)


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
    for lo, hi in (("“", "”"), ("‘", "’")):
        if lo in ref and hi in ref and text.count(lo) != text.count(hi):
            return False
    if _double_quote_delims(ref) >= 2 and _double_quote_delims(text) % 2:
        return False
    return True


def _pair_process(
    pairs: Sequence[LabelValue],
    label_limit: int,
    value_limit: int,
    max_value_lines: int,
    trimmed_notes: list[str] | None,
    fit: bool,
) -> tuple[list[LabelValue], int]:
    from pptforge.design.html_template import LabelValue as PairValue

    o = []
    tr = 0
    for p in pairs:
        if not isinstance(p, PairValue):
            raise DesignValidationError("需要 LabelValue", field="pairs")
        p.validate()
        if fit:
            lb, lt = _fit_card_value(p.label, label_limit, 1)
            vl, vt = _fit_card_value(p.value, value_limit, max_value_lines)
        else:
            lb, lt = _trim_to_width(p.label, label_limit, split_colon=True)
            vl, vt = _trim_to_width(p.value, value_limit, split_colon=False)
        ntx, nt = p.note, ""
        if ntx and _display_width(ntx) > STAT_NOTE_UNITS:
            ntx, nt = _trim_to_width(ntx, STAT_NOTE_UNITS)
        if lt or vt or nt:
            tr += 1
            if trimmed_notes is not None:
                trimmed_notes.extend(x for x in (lt, vt, nt) if x.strip())
        if lb == p.label and vl == p.value and ntx == p.note:
            o.append(p)
            continue
        if not lb.strip() or not vl.strip():
            if not (lt or vt or nt):
                tr += 1
            if trimmed_notes is not None:
                trimmed_notes.extend(x for x in (lb, vl, ntx) if x.strip())
            continue
        o.append(_new_label_value(label=lb, value=vl, note=ntx))
    return o, tr


def fit_card_pairs(
    pairs: Sequence[LabelValue],
    *,
    label_limit: int,
    value_limit: int,
    max_value_lines: int,
    trimmed_notes: list[str] | None = None,
) -> tuple[list[LabelValue], int]:
    return _pair_process(pairs, label_limit, value_limit, max_value_lines, trimmed_notes, True)


def trim_pair_budget(
    pairs: Sequence[LabelValue],
    *,
    label_limit: int = CARD_LABEL_UNITS,
    value_limit: int,
    trimmed_notes: list[str] | None = None,
) -> tuple[list[LabelValue], int]:
    return _pair_process(pairs, label_limit, value_limit, 1, trimmed_notes, False)


def trim_items_budget(
    items: Sequence[str],
    count_hint: int | None = None,
    trimmed_notes: list[str] | None = None,
) -> tuple[list[str], int]:
    count = count_hint if count_hint is not None else len(items)
    limit = bullet_limit(count)
    out = []
    trimmed = 0
    for item in items:
        if not item.strip():
            trimmed += 1
            continue
        visible, tail = _fit_card_value(item, limit, 1)
        if tail:
            trimmed += 1
            if trimmed_notes is not None:
                trimmed_notes.append(tail)
        if visible:
            out.append(visible)
    return out, trimmed


def pair_bullet_text(pair: LabelValue) -> str:
    text = f"{pair.label}：{pair.value}" if pair.label and pair.value else (
        pair.label or pair.value
    )
    return _join_parts([text, pair.note], "；") if pair.note else text


def fallback_bullet_items(
    pairs: Sequence[LabelValue],
    *,
    overflow_notes: list[str],
    extra_items: Sequence[str] = (),
) -> tuple[list[str], int, int]:
    blank_extras = [item for item in extra_items if not item.strip()]
    items = _split_items(
        [item for item in extra_items if item.strip()] + [pair_bullet_text(p) for p in pairs]
    )
    overflow = 0
    if len(items) > MAX_BULLETS:
        overflow = len(items) - MAX_BULLETS
        overflow_notes.extend(items[MAX_BULLETS:])
        items = items[:MAX_BULLETS]
    items, trimmed = trim_items_budget(items, trimmed_notes=overflow_notes)
    trimmed += len(blank_extras)
    return items, overflow, trimmed


_bullet_limit = bullet_limit
_fit_card_pairs = fit_card_pairs
_trim_pair_budget = trim_pair_budget
_trim_items_budget = trim_items_budget
_pair_bullet_text = pair_bullet_text
_fallback_bullet_items = fallback_bullet_items

MAX_PAGE_BLOCKS, MAX_CARDS = 6, 6
_jp, _nlv, _ti, _pb = _join_parts, _new_label_value, _trim_items_budget, _pair_bullet_text
_sw, _slt = _semantic_warning_lines, _split_long_text
_ea, _si = _extract_archive_lines, _split_items
_fbi, _tpb = _fallback_bullet_items, _trim_pair_budget
_PAIR_RE = re.compile(r"^([^：:\n]{1,24}?)\s*[：:]\s*(.+)$")
_SENTENCE_PUNCT_RE = re.compile(r"[。！？!?，,；;]")
_CONTINUATION_START_RE = re.compile(r"^[，。、；：）)\]】,;:.!?]")
_FRAGMENT_END_RE = re.compile(r"[：:，,、]$")
_HEADING_NUMBER_RE = re.compile(
    r"^(?:[①-⑳]|第[一二三四五六七八九十\d]+[步章节部分]|Tier\s*\d|Phase\s*\d)", re.IGNORECASE )
_DATE_LABEL_RE = _DL = re.compile(
    r"^(?:\d{4}(?:\s*[-/年.]\s*\d{1,2})?(?:\s*Q[1-4])?|\d{4}\s*Q[1-4]|Q[1-4]|Phase\s*\d|阶段\s*\d|Tier\s*\d)$",
    re.IGNORECASE, )


@dataclass
class SemanticSlide:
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


def _imp(text: str) -> bool:
    s = text.strip()
    if not s or len(s) > 24 or not re.search(r"\d", s):
        return False
    stripped = re.sub(r"[\d\s.,%％+\-−×xX/()（）个步倍万亿分钟小时秒年月日MBGBKBTBmsQq]", "", s)
    return len(stripped) <= 2


def _scl(line: str) -> bool:
    s = line.strip()
    if not s:
        return False
    if re.match(r"^(?:#+\s|\*\s)", s):
        return False
    if s.startswith(("//", "#", "/*", "*", "{", "}")):
        return True
    if re.match(
        r"^(?:pub\s|fn\s|use\s|struct\s|enum\s|impl\s|def\s|class\s|import\s|from\s|const\s|"
        r"let\s|var\s|return\s|\.\w+\s*\(|[-A-Za-z_][\w.-]*\s*:\s)", s, ):
        return True
    if any(m in s for m in ("::", "=>", "->", "{", "};")):
        return True
    if s.endswith((";", "{", "}")) and not re.search(r"[\u4e00-\u9fff]", s):
        return True
    return bool(re.match(r"^[A-Za-z_][\w.]*\s*\(", s)) and not re.search(r"[\u4e00-\u9fff]", s)


def _llc(lines: Sequence[str]) -> bool:
    xs = [x.strip() for x in lines if x.strip()]
    if len(xs) < 2 or not _scl(xs[0]):
        return False
    strong = sum(map(_scl, xs))
    if strong < max(2, math.ceil(len(xs) * 0.5)):
        return False
    return all(len(x) <= 100 for x in xs) or strong >= math.ceil(len(xs) * 0.75)


def _pps(text: str) -> tuple[str, str] | None:
    if "\n" in text or len(text) > 120:
        return None
    m = _PAIR_RE.match(text.strip())
    if not m:
        return None
    lab, val = m.group(1).strip(), m.group(2).strip()
    if not lab or not val or len(lab) > 18 or len(val) > 80:
        return None
    if (len(val) > 20 and not re.search(r"\d", val)) or _SENTENCE_PUNCT_RE.search( lab
    ) or _SENTENCE_PUNCT_RE.search(val):
        return None
    if re.match(r"^[A-Za-z][A-Za-z0-9+.-]*:", lab) or re.match(r"^https?$", lab, re.I):
        return None
    return lab, val


@dataclass
class _P:
    unit: SemanticUnit
    text: str
    size: float
    bullet: bool


@dataclass
class _Atom:
    kind: str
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
        if self.kind not in ("card", "stat", "code"):
            return _jp(self.items, "；")
        v = self.value
        if self.label and v:
            sep = "" if self.label.endswith(("：", ":")) else "："
            return f"{self.label}{sep}{v}"
        return self.label or v


_At = _Atom


def _shape_atoms(sid: str, ps: list[_P]) -> list[_At]:
    f = ps[0].unit
    w = max((p.unit.width for p in ps), default=0.0)
    h = max((p.unit.height for p in ps), default=0.0)
    xs, sz = [p.text for p in ps], [p.size for p in ps]
    g: dict[str, Any] = dict(
        left=f.left, top=f.top, width=w, height=h, order=f.order, element_id=sid, size=f.size )
    if len(ps) == 1:
        pr = _pps(xs[0])
        return [_At("card", pr[0], pr[1], **g)] if pr else [_At("plain", items=(xs[0],), **g)]
    if all(_pps(x) is not None for x in xs):
        oo = []
        for p in ps:
            pr = _pps(p.text)
            if pr:
                oo.append(_At("card", pr[0], pr[1], left=p.unit.left, top=p.unit.top, width=w,
                                 height=h, order=p.unit.order, element_id=sid, size=p.size))
        if oo:
            return oo
    if not any(p.bullet for p in ps) and _llc(xs):
        lab = xs[0].lstrip("/# ").strip() if xs[0].startswith(("//", "#")) else ""
        return [_At("code", label=lab, value="\n".join(xs), **g)]
    ii = [i for i, p in enumerate(ps) if _imp(p.text) and (
        p.size >= 24.0 or (p.size > 0 and p.size >= max(sz) * 0.95 and p.size >= 20.0))]
    if ii:
        mi = max(ii, key=lambda i: (sz[i], -i))
        mt = xs[mi]
        oth = [x for i, x in enumerate(xs) if i != mi]
        lab, nts = "", []
        for x in oth:
            if not lab and len(x) <= 48 and not _SENTENCE_END_RE.search(x):
                lab = x
            else:
                nts.append(x)
        if not lab and oth:
            lab, nts = oth[0], nts[1:]
        return [_At("stat", label=lab or mt, value=mt, note=_jp(nts, " "), **g)]
    fg = sz[0] > 0 and (sz[0] > max(sz[1:]) * 1.05 if len(sz) > 1 else False)
    x0 = xs[0]
    fl = (not ps[0].bullet and len(x0) <= 30 and not _SENTENCE_END_RE.search(x0)
                 and (bool(_HEADING_NUMBER_RE.match(x0)) or bool(_DL.match(x0.strip()))
                      or (len(x0) <= 16 and not re.search(r"\d", x0)
                          and not _SENTENCE_PUNCT_RE.search(x0))))
    sh = fl and not _FRAGMENT_END_RE.search(x0)
    if fg or sh or (any(p.bullet for p in ps) and any(not p.bullet for p in ps)):
        return [_At("plain", items=(x0,), **g)] if len(xs) == 1 else [
            _At("card", label=x0, value=_jp(xs[1:], "；"), **g) ]
    return [_At("plain", items=tuple(xs), **g)]


def _bc(o: _At, i: _At) -> bool:
    if o.area <= 0 or i.area <= 0 or o.area <= i.area * 1.1:
        return False
    cx, cy = i.left + i.width / 2.0, i.top + i.height / 2.0
    return o.left - 0.05 <= cx <= o.right + 0.05 and o.top - 0.05 <= cy <= o.bottom + 0.05


def _ac(at: list[_At], *, merged_flag: list[int]) -> list[_At]:
    for o in sorted(at, key=lambda a: (-a.area, a.order)):
        if o.consumed:
            continue
        kd = [i for i in at if i is not o and not i.consumed
                and i.element_id != o.element_id and _bc(o, i)]
        if not kd:
            continue
        kd.sort(key=lambda a: (round(a.top, 2), a.left, a.order))
        if o.kind == "plain" and len(o.items) == 1:
            o.kind, o.label = "card", o.items[0]
            o.value = _jp([_atom_bullet_text(c) for c in kd], "；")
            for c in kd:
                c.consumed = True
            merged_flag.append(len(kd))
        elif o.kind in ("card", "stat"):
            ad = [t for c in kd if (t := _atom_bullet_text(c))]
            if ad:
                o.value = _jp([o.value, *ad], "；")
                for c in kd:
                    c.consumed = True
                merged_flag.append(len(kd))
    return [a for a in at if not a.consumed]


def _iha(a: _At) -> bool:
    if a.kind == "card" and 0 < a.height <= 0.45 and a.value:
        t = a.display_text()
        return len(t) <= 64 and not _SENTENCE_END_RE.search(t)
    if a.kind != "plain" or len(a.items) != 1:
        return False
    t = a.items[0]
    if len(t) > 64 or _SENTENCE_END_RE.search(t):
        return False
    return not (_FRAGMENT_END_RE.search(t) and len(t) > 24) and (a.size <= 0 or a.size >= 9.0)


def _ah(at: list[_At], *, merged_flag: list[int]) -> list[_At]:
    hs = [a for a in at if _iha(a) and not a.consumed]
    hi = {id(a) for a in hs}
    ts = [a for a in at if a.kind in ("card", "stat", "code", "plain")
          and not a.consumed and id(a) not in hi]
    if any(a.kind in ("card", "stat", "code") for a in ts):
        ts = [a for a in ts if a.kind in ("card", "stat", "code")]
    for h in hs:
        if h.consumed:
            continue
        tx = h.display_text() if h.kind == "card" else (h.items[0] if h.items else "")
        cs = [a for a in ts if a is not h and not a.consumed and -0.08 <= a.top - h.bottom <= 0.55
              and min(a.right, h.right) - max(a.left, h.left) > 0.15]
        if not cs:
            continue
        mt = min(a.top for a in cs)
        rw = [a for a in cs if a.top - mt <= 0.35]
        gi = f"h:{h.order}:{h.element_id}"
        if len(rw) > 1:
            if abs(h.left - min(a.left for a in rw)) <= 0.5:
                ch = rw
            else:
                ch = [a for a in rw if min(a.right, h.right) - max(a.left, h.left)
                          >= min(a.width, h.width) * 0.4] or rw[:1]
            n = 0
            for a in ch:
                if _apply_heading(a, tx):
                    a.group_id = gi
                    n += 1
            if n:
                h.consumed = True
                merged_flag.append(n)
            continue
        if _apply_heading(rw[0], tx):
            rw[0].group_id = gi
            h.consumed = True
            merged_flag.append(1)
    return [a for a in at if not a.consumed]


def _apply_heading(a: _At, h: str) -> bool:
    if a.kind == "stat":
        if a.label and a.label != h:
            a.note = _jp([a.label, a.note], "；")
        a.label = h
        return True
    if a.kind == "code":
        a.label = h
        return True
    if a.kind == "card":
        ol, ov = a.label, a.value
        a.label = h
        a.value = (f"{ol}：{ov}" if ov else ol) if ol and ol != h else ov
        return True
    if a.kind == "plain":
        if not a.items:
            return False
        a.kind, a.label = "card", h
        a.value = _jp(a.items, "；")
        a.items = ()
        return True
    return False


def _ab(at: list[_At], *, merged_flag: list[int]) -> list[_At]:
    ps = [a for a in at if a.kind == "plain" and not a.consumed and len(a.items) >= 1]
    cs = [a for a in at if a.kind in ("card", "stat", "code") and not a.consumed]
    for p in sorted(ps, key=lambda a: a.order):
        if p.consumed:
            continue
        bt, bg = None, 1e9
        for c in cs:
            if c.consumed:
                continue
            gp = p.top - c.bottom
            if gp < -0.05 or gp > 0.85 or p.top <= c.top + 0.1:
                continue
            if (min(p.right, c.right) - max(p.left, c.left) < min(p.width, c.width) * 0.45
                    or p.width > c.width * 1.45):
                continue
            if gp < bg:
                bt, bg = c, gp
        if bt is None:
            continue
        ad = _jp(p.items, "；")
        if bt.kind == "stat":
            bt.note = _jp([bt.note, ad], "；")
        else:
            bt.value = _jp([bt.value, ad], "；")
        p.consumed = True
        merged_flag.append(1)
    dts = [a for a in cs if a.kind == "card" and not a.consumed and _DL.match(a.label.strip())]
    for dc in dts:
        if dc.consumed:
            continue
        ac, bg = None, 1e9
        for lo in sorted([a for a in at if a.kind in ("card", "code", "stat")
                          and not a.consumed], key=lambda a: (a.top, a.left, a.order)):
            if lo is dc or _DL.match(lo.label.strip()):
                continue
            gp = lo.top - dc.bottom
            if gp < -0.05 or gp > 0.9 or lo.top <= dc.top + 0.1:
                continue
            if min(lo.right, dc.right) - max(lo.left, dc.left) < min(lo.width, dc.width) * 0.5:
                continue
            if gp < bg:
                ac, bg = lo, gp
        if ac is not None:
            dc.value = _jp([dc.value, ac.display_text()], "；")
            ac.consumed = True
            merged_flag.append(1)
    return [a for a in at if not a.consumed]


def _mfa(at: list[_At], *, merged_flag: list[int]) -> list[_At]:
    ps = sorted([a for a in at if a.kind == "plain" and not a.consumed],
                key=lambda a: (a.top, a.left, a.order))
    ud: set[int] = set()
    mg = 0
    for i, a in enumerate(ps):
        if id(a) in ud:
            continue
        cr, it = a, list(a.items)
        for nx in ps[i + 1 :]:
            if id(nx) in ud or nx.top < cr.top - 0.25:
                continue
            sm = abs(nx.top - cr.top) <= 0.25 or ( min(nx.bottom, cr.bottom) - max(nx.top, cr.top)
                > min(nx.height, cr.height) * 0.4 )
            sk = abs(nx.left - cr.left) <= 0.35 and 0 <= nx.top - cr.bottom <= 0.30
            if not (sm or sk):
                continue
            if sm and (nx.left < cr.left - 0.2 or nx.left - cr.right > 1.1):
                continue
            if cr.size > 0 and nx.size > 0 and abs(cr.size - nx.size) > 2.5:
                continue
            pv, nxt = it[-1], nx.items[0]
            if not (_FRAGMENT_END_RE.search(pv) or _CONTINUATION_START_RE.match(nxt)):
                break
            it[-1] = _join_fragments(pv, nxt)
            if len(nx.items) > 1:
                it.extend(nx.items[1:])
            ud.add(id(nx))
            nx.consumed = True
            cr.value, cr.items = it[-1], tuple(it)
            bot = max(cr.bottom, nx.bottom)
            cr.top = min(cr.top, nx.top)
            cr.height = bot - cr.top
            mg += 1
            break
    if mg:
        merged_flag.append(mg)
    return [a for a in at if not a.consumed]


def _dco( at: list[_At], *, slide_width: float, slide_height: float
) -> tuple[list[str], list[_At]]:
    tx, ca, rs = [], [], []
    for a in at:
        if (a.kind == "plain" and len(a.items) == 1 and slide_width > 0
                and a.width >= slide_width * 0.72
                and (slide_height <= 0 or a.top >= slide_height * 0.30)
                and (a.size <= 0 or a.size <= 13.5) and len(a.items[0]) >= 12 and not _iha(a)):
            tx.append(a.items[0])
            ca.append(a)
        else:
            rs.append(a)
    if not rs:
        return [], list(at)
    for a in ca:
        a.consumed = True
    return tx, rs


def _mpl(at: list[_At], *, merged_flag: list[int]) -> list[_At]:
    ps = sorted([a for a in at if a.kind == "plain" and not a.consumed],
                key=lambda a: (a.left, a.top, a.order))
    chg = True
    while chg:
        chg = False
        for i, f in enumerate(ps):
            if f.consumed:
                continue
            for s in ps[i + 1 :]:
                if s.consumed:
                    continue
                if min(f.right, s.right) - max(f.left, s.left) < min(f.width, s.width) * 0.6:
                    continue
                gp = s.top - f.bottom
                if gp < -0.05 or gp > 0.4:
                    continue
                if f.size > 0 and s.size > 0 and abs(f.size - s.size) > 2.5:
                    continue
                top, bot = sorted((f, s), key=lambda a: (a.top, a.left))
                top.items = (_jp([*top.items, *bot.items], "；"),)
                top.height = max(top.bottom, bot.bottom) - top.top
                bot.consumed = True
                merged_flag.append(1)
                chg = True
                break
            if chg:
                break
    return [a for a in at if not a.consumed]


def _rws(at: Sequence[_At]) -> list[list[_At]]:
    rw: list[list[_At]] = []
    for a in sorted(at, key=lambda a: (a.top, a.left, a.order)):
        for r in rw:
            f = r[0]
            if abs(a.top - f.top) <= 0.32 or min(a.bottom, f.bottom) - max(a.top, f.top) > min(
                max(a.height, 0.01), max(f.height, 0.01) ) * 0.45:
                r.append(a)
                break
        else:
            rw.append([a])
    for r in rw:
        r.sort(key=lambda a: (a.left, a.order))
    rw.sort(key=lambda r: (min(a.top for a in r), min(a.left for a in r)))
    return rw


def _mrow(at: Sequence[_At], *, label: str, value_parts: Sequence[str]) -> _At:
    x0, y0 = min(a.left for a in at), min(a.top for a in at)
    x1, y1 = max(a.right for a in at), max(a.bottom for a in at)
    return _At("card", label=label, value=_jp(value_parts, "；"), left=x0, top=y0,
                 width=x1 - x0, height=y1 - y0, order=min(a.order for a in at),
                 element_id=at[0].element_id, size=max((a.size for a in at), default=0.0))


def _apply_row_grouping( at: list[_At], *, slide_width: float, merged_flag: list[int]
) -> list[_At]:
    stt = [a for a in at if a.kind in ("card", "stat", "code")]
    oo: list[_At] = []
    for rw in _rws(stt):
        if len(rw) < 2:
            oo.extend(rw)
            continue
        od = sorted(rw, key=lambda a: (a.left, a.order))
        f, s = od[0], od[1]
        if (f.kind == "card" and f.width > 0 and slide_width > 0
                and f.width <= slide_width * 0.20 and f.width <= s.width * 0.75
                and 0 <= s.left - f.right <= 0.6 and f.group_id == s.group_id):
            mm = [f]
            for a in od[1:]:
                if 0 <= a.left - mm[-1].right <= 0.6 and f.group_id == a.group_id:
                    mm.append(a)
                else:
                    break
            if len(mm) >= 2:
                m = _mrow(mm, label=f.label, value_parts=([f.value] if f.value else []) +
                               [a.display_text() for a in mm[1:]])
                m.note = _jp([a.note for a in mm if a.note], "；")
                merged_flag.append(len(mm) - 1)
                oo.append(m)
                oo.extend(od[len(mm):])
                continue
        gs: dict[tuple[str, str], list[_At]] = {}
        for a in od:
            if a.kind == "card" and a.label and a.group_id:
                gs.setdefault((a.group_id, a.label), []).append(a)
        ms: set[int] = set()
        for (_gk, lab), grp in gs.items():
            if len(grp) < 2:
                continue
            m = _mrow(grp, label=lab, value_parts=[a.value for a in grp if a.value])
            m.note = _jp([a.note for a in grp if a.note], "；")
            merged_flag.append(len(grp) - 1)
            ms.update(id(a) for a in grp)
            oo.append(m)
        oo.extend(a for a in od if id(a) not in ms)
    ss = {id(a) for a in stt}
    oo.extend(a for a in at if id(a) not in ss and not a.consumed)
    oo.sort(key=lambda a: (a.top, a.left, a.order))
    return oo


def _compress_blocks_to_bullets(at: Sequence[_At]) -> tuple[list[str], int]:
    cd = [a for a in at if a.kind in ("card", "stat", "code")]
    it: list[str] = []
    bs: list[list[_At]] = []
    rs = [*cd, *[a for a in at if a.kind == "plain"]]
    for a in sorted(rs, key=lambda a: (a.top, a.left, a.order)):
        for b in bs:
            if abs(a.top - min(m.top for m in b)) <= 0.32:
                b.append(a)
                break
        else:
            bs.append([a])
    mg = 0
    for b in bs:
        b.sort(key=lambda a: (a.left, a.order))
        if len(b) == 1:
            it.append(_atom_bullet_text(b[0]))
        else:
            it.append(_jp([t for m in b if (t := _atom_bullet_text(m))], "；"))
            mg += len(b) - 1
    return it, mg


def _spl(pairs: Sequence[LabelValue]) -> list[LabelValue]:
    oo: list[LabelValue] = []
    for p in pairs:
        chunks = _slt(p.value, MAX_ITEM_CHARS)
        if len(chunks) <= 1:
            oo.append(p)
            continue
        for i, ch in enumerate(chunks):
            if i == 0:
                oo.append(_nlv(label=p.label, value=ch, note=p.note))
            else:
                z = "二三四五六"[i - 1] if 1 <= i <= 5 else str(i + 1)
                oo.append(_nlv(label=f"{p.label}（续{z}）", value=ch))
    return oo


def _ccv(value: str, limit: int) -> tuple[str, list[str]]:
    ln = [x.strip() for x in value.split("\n") if x.strip()]
    if not ln:
        return "", []
    vs = [x for x in ln if not x.startswith(("//", "#"))] or ln

    def score(x: str) -> int:
        n = 3 if re.search(r"\d", x) else 0
        if re.search(r"https?://|127\.0\.0\.1|baseurl|providers?|apikey|models|endpoint", x, re.I):
            n += 4
        if any( t in x
            for t in ("pub trait", "fn ", "PluginManifest", ".provides", ".requires", "struct ") ):
            n += 3
        return n + (1 if re.search(r"[:=]", x) else 0)

    rk = sorted(vs, key=lambda x: (-score(x), vs.index(x)))
    pk: list[str] = []
    for x in rk:
        if pk and score(x) <= 0:
            continue
        if _display_width("；".join([*pk, x])) <= limit or not pk:
            pk.append(x)
        if len(pk) >= 2:
            break
    cp = "；".join(pk) if pk else vs[0]
    vw, tail = _trim_to_width(cp, limit)
    if not vw:
        return "", list(ln)
    if len(ln) == 1 and vw == ln[0] and not tail:
        return vw, []
    return vw, list(ln)


def _atom_bullet_text(a: _At) -> str:
    if a.kind not in ("card", "stat", "code"):
        return a.display_text()
    if a.label.strip() and a.value.strip():
        return _pb(_nlv(label=a.label, value=a.value, note=a.note))
    return _jp([a.label or a.value, a.note], "；")


def _new_slide_element(**kwargs: Any) -> Any:
    from pptforge.design.html_template import SlideElement as Element

    return Element(**kwargs)


def _add( els: list[Any], bl: dict[str, int], kind: str, *, items: Sequence[str] | None = None,
    pairs: Sequence[Any] | None = None, text: str | None = None, ) -> bool:
    kw: dict[str, Any] = {"kind": kind}
    if items is not None:
        kw["items"] = tuple(items)
    if pairs is not None:
        kw["pairs"] = tuple(pairs)
    if text is not None:
        kw["text"] = text
    try:
        els.append(_new_slide_element(**kw))
    except DesignValidationError:
        return False
    bl[kind] = 1 if kind == "text" else len(kw.get("pairs", kw.get("items", ())))
    return True


def _bul(els: list[Any], bl: dict[str, int], items: Sequence[str],
         fail: list[str] | None = None, lost: list[int] | None = None) -> str:
    if not items:
        return ""
    if not _add(els, bl, "bullets", items=items):
        if fail is not None:
            fail.extend(items)
        if lost is not None:
            lost[0] += len(items)
        return ""
    return "key-points" if len(items) >= 2 else "content"


def _one(els: list[Any], bl: dict[str, int], text: str, fail: list[str],
         lost: list[int]) -> str:
    if _add(els, bl, "text", text=text):
        return "content"
    return _bul(els, bl, [text], fail, lost)


def _cap_items(items: list[str], over: list[str]) -> tuple[list[str], int]:
    mb = MAX_BULLETS
    if len(items) > mb:
        over.extend(items[mb:])
        return items[:mb], len(items) - mb
    return items, 0


def reconstruct_slide_body( units: Sequence[SemanticUnit], *, slide_index: int, slide_width: float,
    slide_height: float, title: str, kicker: str, raw_lines: Sequence[str] = (),
    skipped_counts: Mapping[str, int] | None = None, duplicate_count: int = 0, ) -> SemanticSlide:
    sk = dict(sorted((skipped_counts or {}).items()))
    mc, mp = MAX_CARDS, MAX_PAGE_BLOCKS
    mf: list[int] = []
    sh: dict[str, list[_P]] = {}
    for u in sorted(units, key=lambda x: x.order):
        sh.setdefault(u.element_id, []).append(_P(u, u.text, u.size, u.bullet_marked))
    ag = [a for sid, ps in sh.items() for a in _shape_atoms(sid, ps)]
    ag = _mfa(ag, merged_flag=mf)
    cl, ag = _dco(ag, slide_width=slide_width, slide_height=slide_height)
    ag = _ac(ag, merged_flag=mf)
    ag = _mpl(ag, merged_flag=mf)
    ag = _ah(ag, merged_flag=mf)
    ag = _ab(ag, merged_flag=mf)
    ag = _apply_row_grouping(ag, slide_width=slide_width, merged_flag=mf)
    vl: list[str] = []
    ls: list[int] = [0]
    tr = 0
    ov = 0
    cd = sorted([a for a in ag if a.kind in ("card", "stat", "code")],
                   key=lambda a: (a.top, a.left, a.order))
    pl = [a for a in ag if a.kind == "plain"]
    p0 = [x for a in pl for x in a.items]
    vc = list(cl)
    if len(cd) == 3 and not p0 and 2 <= len(cl) <= mc - 2:
        for ex in cl[1:]:
            m = re.match(r"^([^：:\n]{1,16})\s*[：:]\s*(.+)$", ex.strip())
            lab, val = (
                (m.group(1).strip(), m.group(2).strip()) if m else ("补充结论", ex.strip()) )
            cd.append(_At("card", label=lab, value=val, left=0.0, top=999.0, width=1.0,
                             height=0.1, order=9999, element_id="callout-extra", size=10.0))
        vc = cl[:1]
    ct = ""
    if vc:
        jd = " ".join(vc)
        ch = _slt(jd, MAX_CALLOUT_CHARS) if jd.strip() else []
        if ch:
            vl.extend(ch[1:])
            ov += len(ch) - 1
            ct, tail = _complete_prefix(ch[0], CALLOUT_UNITS, split_colon=False)
            if tail:
                tr += 1
                vl.append(tail)
    el: list[SlideElement] = []
    rl = "content"
    bl: dict[str, int] = {}
    sa = [a for a in cd if a.kind == "stat"]
    ns = [a for a in cd if a.kind != "stat"]
    tot = len(cd) + len(p0)
    sd = (len(sa) >= 2 and (len(sa) >= len(cd) - len(sa) or tot <= mp) and len(sa) >= tot * 0.5)
    if tot == 0:
        pass
    elif sd:
        ps = _spl([_nlv(label=a.label or "数值", value=a.value, note=a.note) for a in sa])
        ps, t = _tpb(ps, label_limit=STAT_LABEL_UNITS, value_limit=60, trimmed_notes=vl)
        tr += t
        if len(ps) > mc:
            ov += len(ps) - mc
            vl.extend(_pb(p) for p in ps[mc:])
            ps = ps[:mc]
        cx = _jp([*[a.display_text() for a in ns], *p0], "；")
        cc = _slt(cx, MAX_ITEM_CHARS) if cx else []
        et = cc[0] if cc else ""
        if len(cc) > 1:
            ov += len(cc) - 1
            vl.extend(cc[1:])
        if et:
            et, cq = _trim_to_width(et, STAT_TEXT_UNITS)
            if cq:
                tr += 1
                vl.append(cq)
        if not _add(el, bl, "stat", pairs=ps, text=et):
            fi, ao, at = _fbi(ps, overflow_notes=vl, extra_items=(et,) if et else ())
            ov += ao
            tr += at
            rh = _bul(el, bl, fi, vl, ls)
            if rh:
                rl = rh
    elif (not p0 and 3 <= len(cd) <= mc
          and all(a.kind == "card" and _DL.match(a.label.strip()) for a in cd)
          and len(_rws(cd)) == 1):
        ps = [_nlv(label=a.label, value=_jp([a.value, a.note], "；") if a.value else a.note)
                 for a in cd[:mc]]
        ps, t = _tpb(ps, label_limit=CARD_LABEL_UNITS,
                                     value_limit=TIMELINE_VALUE_UNITS, trimmed_notes=vl)
        tr += t
        if _add(el, bl, "timeline", pairs=ps):
            rl = "timeline"
        else:
            fi, ao, at = _fbi(ps, overflow_notes=vl)
            ov += ao
            tr += at
            rh = _bul(el, bl, fi, vl, ls)
            if rh:
                rl = rh
    elif not p0 and 1 <= len(cd) <= mc:
        ps = []
        for a in cd:
            v = a.value or a.note
            if a.kind == "code" and v:
                v, dr = _ccv(v, 46)
                vl.extend(dr)
                ov += len(dr)
            if not v.strip():
                vl.extend(x for x in (a.label, a.note) if x.strip())
                ov += 1
                continue
            ps.append(_nlv(label=a.label.strip() or "要点", value=v,
                                       note=a.note.strip() if a.value else ""))
        ps = _spl(ps)
        if len(ps) > mc:
            ov += len(ps) - mc
            vl.extend(_pb(p) for p in ps[mc:])
            ps = ps[:mc]
        pc = len(ps)
        ps, t = _fit_card_pairs(ps, label_limit=CARD_LABEL_UNITS, value_limit=26,
                                max_value_lines=2 if pc >= 5 else 3, trimmed_notes=vl)
        tr += t
        if all(a.kind in ("card", "code") for a in cd) and _add(el, bl, "cards", pairs=ps):
            rl = "cards" if len(ps) >= 2 else "content"
        if not el:
            pi = _si([_pb(p) for p in ps])
            pi, o = _cap_items(pi, vl)
            ov += o
            pi, t = _ti(pi, trimmed_notes=vl)
            tr += t
            rh = _bul(el, bl, pi, vl, ls)
            if rh:
                rl = rh
    elif not cd and p0:
        po = _si(p0)
        po, o = _cap_items(po, vl)
        ov += o
        po, t = _ti(po, trimmed_notes=vl)
        tr += t
        if len(po) == 1:
            rh = _one(el, bl, po[0], vl, ls)
            if rh:
                rl = rh
        elif po:
            rh = _bul(el, bl, po, vl, ls)
            if rh:
                rl = rh
    else:
        if tot <= mp:
            mi: list[str] = []
            for a in sorted([*cd, *pl], key=lambda a: (a.top, a.left, a.order)):
                if a.kind == "plain":
                    mi.extend(a.items)
                else:
                    x = _atom_bullet_text(a)
                    if x:
                        mi.append(x)
            mi = _si(mi)
        else:
            mi, mr = _compress_blocks_to_bullets(ag)
            mf.append(mr)
            mi = _si(mi)
        mi, o = _cap_items(mi, vl)
        ov += o
        mi, t = _ti(mi, trimmed_notes=vl)
        tr += t
        if len(mi) == 1:
            rh = _one(el, bl, mi[0], vl, ls)
            if rh:
                rl = rh
        elif mi:
            rh = _bul(el, bl, mi, vl, ls)
            if rh:
                rl = rh
    if ct:
        try:
            el.append(_new_slide_element(kind="callout", text=ct))
            bl["callout"] = 1
        except DesignValidationError:
            vl.append(ct)
            ov += 1
    ar = _ea(raw_lines)
    mg = sum(mf)
    ov += ls[0]
    nd = bool(sk or duplicate_count or ov or tr or vl)
    st: dict[str, Any] = { "slide": slide_index, "source_units": len(units),
        "kept_units": max(0, len(units) - ov - tr), "dropped_units": ov,
        "archived_lines": len(vl), "skipped": sk, "duplicate_units": duplicate_count,
        "merged_units": mg, "overflow_units": ov, "trimmed_units": tr, "blocks": dict(bl), }
    res = SemanticSlide(tuple(el), title, kicker, rl, dict(bl), st,
                        tuple(_sw(slide_index, st)), ar, nd, ov)
    if vl:
        res.archive_lines = _ea(res.archive_lines, extra=vl)
    if ov or tr or vl:
        res.needs_archive = True
        res.stats["overflow_units"] = ov
        res.stats["trimmed_units"] = tr
        res.warnings = tuple(_sw(slide_index, res.stats))
    return res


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
    "bullet_limit", "fit_card_pairs", "trim_pair_budget", "trim_items_budget",
    "pair_bullet_text", "fallback_bullet_items",
    "MAX_PAGE_BLOCKS",
    "MAX_CARDS",
    "SemanticSlide",
    "reconstruct_slide_body",
]
