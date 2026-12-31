"""AESTH-007a：旧 PPTX / 文档 → STYLE-002 DeckOutline 内容抽取映射。

把既有 PPTX（经 ``refine.extract.extract_deck`` 只读提取）与 md/txt/docx/pdf
文档（经 ``io.ingest.ingest_document`` 离线解析）映射为 STYLE-002 合法
``DeckOutline``/``SlideSpec``/``SlideElement``，同时产出脱敏的 provenance、
warnings 与 unsupported 报告。

边界：
- 不读写源文件本身（仅只读打开），不联网、不调用 LLM、无时间戳/随机量；
- 不修改 STYLE-002 契约；输出交给 ``html_template.render_html_deck`` 与
  AESTH-005b/AESTH-007b 的下游流程；
- 保真优先：源文本/数字/术语/notes 不截断删除；表格/图表真实数值原样保留；
  STYLE-002 无法表达的元素/属性显式进入 warnings/unsupported，不静默丢弃。
"""

from __future__ import annotations

import json
import math
import re
import zipfile
from collections.abc import Mapping, Sequence
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any

from pptx import Presentation

from pptforge.design.content_semantics import (
    SEMANTIC_ENGINE_VERSION,
    SEMANTIC_SCHEMA_VERSION,
    CleanedSlide,
    NoiseProfile,
    SemanticSlide,
    SemanticUnit,
    archive_lines_from_raw,
    build_noise_profile,
    clean_slide_units,
    is_llm_enabled,
    merge_notes_bounded,
    reconstruct_slide_body,
    resolve_llm_backend,
    semantic_warning_lines,
)
from pptforge.design.errors import DesignValidationError
from pptforge.design.html_template import (
    ChartSeries,
    DeckOutline,
    LabelValue,
    SlideElement,
    SlideSpec,
)
from pptforge.design.validation import redact_report_text
from pptforge.io.ingest import DocumentContent, ingest_document, sanitize_text
from pptforge.refine.extract import extract_deck
from pptforge.refine.ir import SourceElement, SourceSlide

CONTENT_OUTLINE_SCHEMA_VERSION = 1
CONTENT_OUTLINE_ENGINE_VERSION = "1.2.0"
DEFAULT_ASSET_PREFIX = "assets"
DEFAULT_DOCUMENT_ITEMS_PER_PAGE = 5
MAX_CHART_VALUE = 1e12
_MAX_REPORT_TEXT = 300
_ChartValue = int | float | str

_PAIR_RE = re.compile(r"^([^：:\n]{1,40}?)\s*[：:]\s*(.+)$")
_METRIC_ONLY_RE = re.compile(r"^[\d\s.,%％+\-−×xX/()（）]+$")
_SCHEME_RE = re.compile(r"^[A-Za-z][A-Za-z0-9+.-]*:")
_DRIVE_RE = re.compile(r"^[A-Za-z]:")
_CN_HEADING_RE = re.compile(r"^[一二三四五六七八九十百]+[、.．]\s*\S+")
_ARABIC_HEADING_RE = re.compile(r"^\d+(?:\.\d+)*[、.．)]\s*\S+")
_CHAPTER_HEADING_RE = re.compile(r"^第[一二三四五六七八九十百\d]+[章节部分篇]")
_BRACKET_HEADING_RE = re.compile(r"^[（(][一二三四五六七八九十\d]+[）)]\s*\S+")
_SUMMARY_TITLE_RE = re.compile(
    r"总结|结论|摘要|下一步|行动|summary|conclusion|action", re.IGNORECASE
)
_SENTENCE_END_RE = re.compile(r"[。！？!?，,；;]")
_SENTENCE_RE = re.compile(r"^[^。！？!?]*[。！？!?]")
_SENTENCE_DOT_RE = re.compile(r"^.*?\.(?:\s|$)")
_AUTHOR_LABEL_RE = re.compile(r"汇报人|作者|author|prepared\s*by", re.IGNORECASE)
_ZH_DIGITS = "零一二三四五六七八九"

_DOC_META_FIELDS: tuple[tuple[str, str], ...] = (
    ("creator", "作者"),
    ("last_modified_by", "修改者"),
    ("created", "创建日期"),
    ("modified", "修改日期"),
    ("subject", "主题"),
    ("description", "说明"),
)


@dataclass(frozen=True)
class UnsupportedElement:
    """一个未能无损映射到 STYLE-002 的源元素/属性（脱敏结构记录）。"""

    slide: int | None
    element_id: str
    source_kind: str
    reason: str
    detail: str = ""

    def to_dict(self) -> dict[str, Any]:
        payload: dict[str, Any] = {
            "slide": self.slide,
            "element_id": _report_text(self.element_id, 120),
            "source_kind": _report_text(self.source_kind, 60),
            "reason": _report_text(self.reason, 120),
        }
        if self.detail:
            payload["detail"] = _report_text(self.detail, 240)
        return payload


@dataclass
class ContentOutlineResult:
    """抽取结果：合法 DeckOutline + 脱敏 provenance/warnings/unsupported。"""

    outline: DeckOutline
    provenance: dict[str, Any] = field(default_factory=dict)
    warnings: tuple[str, ...] = ()
    unsupported: tuple[UnsupportedElement, ...] = ()
    semantic_warnings: tuple[str, ...] = ()
    semantic_stats: dict[str, Any] = field(default_factory=dict)

    def to_dict(self) -> dict[str, Any]:
        return {
            "outline": self.outline.to_dict(),
            "provenance": _sanitize_report_value(self.provenance),
            "warnings": [_report_text(item, _MAX_REPORT_TEXT) for item in self.warnings],
            "unsupported": [item.to_dict() for item in self.unsupported],
            "semantic_warnings": [
                _report_text(item, _MAX_REPORT_TEXT) for item in self.semantic_warnings
            ],
            "semantic_stats": _sanitize_report_value(self.semantic_stats),
        }

    def to_json(self, *, indent: int | None = 2) -> str:
        return json.dumps(self.to_dict(), ensure_ascii=False, sort_keys=True, indent=indent)


def _sanitize_report_value(value: Any) -> Any:
    if isinstance(value, str):
        return redact_report_text(value)
    if value is None or isinstance(value, bool) or isinstance(value, int):
        return value
    if isinstance(value, float):
        if not math.isfinite(value):
            raise ValueError("报告数值必须为有限数")
        return value
    if isinstance(value, (list, tuple)):
        return [_sanitize_report_value(item) for item in value]
    if isinstance(value, Mapping):
        return {str(key): _sanitize_report_value(item) for key, item in value.items()}
    return redact_report_text(str(value))


def _report_text(value: object, limit: int = _MAX_REPORT_TEXT) -> str:
    text = redact_report_text(sanitize_text(str(value)))
    text = re.sub(r"\s+", " ", text).strip()
    if len(text) > limit:
        text = text[: limit - 1] + "…"
    return text


def _clean(text: str) -> str:
    return sanitize_text(text).strip()


def _format_value(value: int | float) -> str:
    if isinstance(value, bool):
        return str(value)
    if isinstance(value, int):
        return str(value)
    if not math.isfinite(value):
        return repr(value)
    if value.is_integer():
        return str(int(value))
    return repr(value)


def _letters(index: int) -> str:
    chars: list[str] = []
    value = max(0, index) + 1
    while value > 0:
        value, rem = divmod(value - 1, 26)
        chars.append(chr(ord("A") + rem))
    return "".join(reversed(chars))


def _column_label(index: int) -> str:
    return f"列{_letters(index)}"


def _category_label(index: int) -> str:
    return f"类目{_letters(index)}"


def _series_label(index: int) -> str:
    return f"系列{_letters(index)}"


def _zh_number(value: int) -> str:
    if value <= 0:
        raise ValueError("value 必须 >= 1")
    if value < 10:
        return _ZH_DIGITS[value]
    if value < 20:
        return "十" + (_ZH_DIGITS[value - 10] if value > 10 else "")
    if value < 100:
        tens, ones = divmod(value, 10)
        return _ZH_DIGITS[tens] + "十" + (_ZH_DIGITS[ones] if ones else "")
    return "".join(_ZH_DIGITS[int(digit)] for digit in str(value))


def _validate_relative_prefix(prefix: str) -> str:
    if not isinstance(prefix, str):
        raise ValueError("asset_prefix 必须是字符串")
    if not prefix:
        raise ValueError("asset_prefix 不能为空")
    if (
        prefix.startswith(("/", "\\", "~"))
        or _DRIVE_RE.match(prefix)
        or _SCHEME_RE.match(prefix)
        or "\\" in prefix
        or any(ord(ch) < 32 or ch.isspace() for ch in prefix)
    ):
        raise ValueError("asset_prefix 必须是安全的相对路径（禁止绝对路径/盘符/URL/空白/控制字符）")
    parts = prefix.split("/")
    for part in parts:
        if part in ("", ".", "..") or not re.fullmatch(r"[A-Za-z0-9._-]+", part):
            raise ValueError(
                "asset_prefix 每段只允许 [A-Za-z0-9._-]+，禁止 . / .. /引号/尖括号/控制字符"
            )
    return "/".join(parts)


def _safe_extension(media_part: str) -> str:
    suffix = Path(media_part).suffix.lower().lstrip(".")
    if suffix and re.fullmatch(r"[a-z0-9]{1,8}", suffix):
        return suffix
    return "bin"


def _first_line(text: str) -> str:
    for line in text.split("\n"):
        cleaned = line.strip()
        if cleaned:
            return cleaned
    return ""


def _first_sentence(text: str) -> str:
    normalized = re.sub(r"\s+", " ", sanitize_text(text)).strip()
    if not normalized:
        return ""
    match = _SENTENCE_RE.match(normalized) or _SENTENCE_DOT_RE.match(normalized)
    if match:
        sentence = match.group(0).strip()
        if sentence:
            return sentence
    return normalized


def _looks_like_doc_heading(line: str) -> bool:
    candidate = line.strip()
    if not candidate or len(candidate) > 60:
        return False
    if candidate.endswith(("。", "！", "？", "!", "?", "，", ",", "；", ";")):
        return False
    return bool(
        _CN_HEADING_RE.match(candidate)
        or _ARABIC_HEADING_RE.match(candidate)
        or _CHAPTER_HEADING_RE.match(candidate)
        or _BRACKET_HEADING_RE.match(candidate)
    )


def _parse_pair(text: str) -> tuple[str, str] | None:
    if "\n" in text:
        return None
    match = _PAIR_RE.match(text.strip())
    if not match:
        return None
    label = match.group(1).strip()
    value = match.group(2).strip()
    if not label or not value:
        return None
    if _SENTENCE_END_RE.search(label):
        return None
    if _SCHEME_RE.match(label) or _SCHEME_RE.match(value):
        return None
    return label, value


def _fallback_body_element(units: Sequence[_TextUnit]) -> SlideElement | None:
    if not units:
        return None
    parsed = [_parse_pair(unit.text) for unit in units]
    if all(item is not None for item in parsed):
        pairs = tuple(
            LabelValue(label=item[0], value=item[1])
            for item in parsed
            if item is not None
        )
        return SlideElement(kind="cards", pairs=pairs)
    if len(units) == 1:
        return SlideElement(kind="text", text=units[0].text)
    return SlideElement(kind="bullets", items=tuple(unit.text for unit in units))


class _Report:
    """收集脱敏 warnings / unsupported / media 记录。"""

    def __init__(self) -> None:
        self.warnings: list[str] = []
        self.unsupported: list[UnsupportedElement] = []
        self.media: list[dict[str, Any]] = []

    def warn(self, message: str) -> None:
        self.warnings.append(_report_text(message, _MAX_REPORT_TEXT))

    def add_unsupported(
        self,
        *,
        slide: int | None,
        element_id: str,
        source_kind: str,
        reason: str,
        detail: str = "",
        warn: bool = True,
    ) -> None:
        clean_reason = _report_text(reason, 120)
        clean_detail = _report_text(detail, 240) if detail else ""
        clean_id = _report_text(element_id, 120)
        clean_kind = _report_text(source_kind, 60)
        self.unsupported.append(
            UnsupportedElement(
                slide=slide,
                element_id=clean_id,
                source_kind=clean_kind,
                reason=clean_reason,
                detail=clean_detail,
            )
        )
        if warn:
            prefix = f"P{slide}" if slide is not None else "doc"
            message = f"{prefix} {clean_id}: 未支持元素 {clean_kind}（{clean_reason}）"
            if clean_detail:
                message += f"：{clean_detail}"
            self.warnings.append(_report_text(message, _MAX_REPORT_TEXT))


@dataclass
class _TextUnit:
    element_id: str
    source_kind: str
    order: int
    text: str
    size: float
    top: float
    left: float
    width: float = 0.0
    height: float = 0.0
    bullet_marked: bool = False
    paragraph_index: int = 0


def _to_semantic_unit(unit: _TextUnit) -> SemanticUnit:
    return SemanticUnit(
        element_id=unit.element_id,
        source_kind=unit.source_kind,
        order=unit.order,
        paragraph_index=unit.paragraph_index,
        text=unit.text,
        size=unit.size,
        left=unit.left,
        top=unit.top,
        width=unit.width,
        height=unit.height,
        bullet_marked=unit.bullet_marked,
    )


def _from_semantic_unit(unit: SemanticUnit) -> _TextUnit:
    return _TextUnit(
        element_id=unit.element_id,
        source_kind=unit.source_kind,
        order=unit.order,
        text=unit.text,
        size=unit.size,
        top=unit.top,
        left=unit.left,
        width=unit.width,
        height=unit.height,
        bullet_marked=unit.bullet_marked,
        paragraph_index=unit.paragraph_index,
    )


def _iter_leaf_elements(elements: Sequence[SourceElement]) -> list[SourceElement]:
    leaves: list[SourceElement] = []
    for element in elements:
        if element.kind == "group":
            leaves.extend(_iter_leaf_elements(element.children))
        else:
            leaves.append(element)
    return leaves


def _prescan_units(source_slide: SourceSlide) -> list[SemanticUnit]:
    units: list[SemanticUnit] = []
    order = 0
    for element in _iter_leaf_elements(source_slide.elements):
        if element.kind not in ("text", "autoshape"):
            continue
        top = element.top_in if element.top_in is not None else 1e9
        left = element.left_in if element.left_in is not None else 1e9
        width_raw = getattr(element, "width_in", None)
        height_raw = getattr(element, "height_in", None)
        width = width_raw if width_raw is not None else 0.0
        height = height_raw if height_raw is not None else 0.0
        for paragraph_index, paragraph in enumerate(element.paragraphs):
            text = _clean(paragraph.text)
            if not text:
                continue
            bullet_marked = bool(getattr(paragraph, "bullet_char", None)) or bool(
                re.match(r"^\s*(?:[·•●▪◦‣]|[-–—*]\s+)", text)
            )
            units.append(
                SemanticUnit(
                    element_id=element.id,
                    source_kind=element.kind,
                    order=order,
                    paragraph_index=paragraph_index,
                    text=text,
                    size=_paragraph_size(paragraph),
                    top=float(top),
                    left=float(left),
                    width=float(width),
                    height=float(height),
                    bullet_marked=bullet_marked,
                )
            )
            order += 1
    return units


def _paragraph_size(paragraph: Any) -> float:
    sizes: list[float] = []
    for run in getattr(paragraph, "runs", ()):
        size = getattr(run, "size_pt", None)
        if size is not None:
            sizes.append(float(size))
    return max(sizes) if sizes else 0.0


def _walk_leaf_elements(
    elements: Sequence[SourceElement], *, slide_index: int, report: _Report
) -> list[SourceElement]:
    leaves: list[SourceElement] = []
    for element in elements:
        if element.kind == "group":
            report.add_unsupported(
                slide=slide_index,
                element_id=element.id,
                source_kind="group",
                reason="group_flattened",
                detail="组合内元素按顺序展开，组合关系未保留",
            )
            leaves.extend(
                _walk_leaf_elements(element.children, slide_index=slide_index, report=report)
            )
        else:
            leaves.append(element)
    return leaves


def _is_metric_only_text(text: str) -> bool:
    candidate = text.strip()
    if re.fullmatch(r"(?:19|20)\d{2}(?:年)?", candidate):
        return False
    if re.fullmatch(r"\d{1,2}/\d{1,2}", candidate):
        return False
    if _METRIC_ONLY_RE.match(candidate):
        return True
    if re.fullmatch(r"(?:毫秒|秒|分钟|小时|天|年|万|亿)级?", candidate):
        return True
    return bool(
        re.fullmatch(
            r"[-+\d][\d\s.,%％+\-−×xX/()（）]*"
            r"(?:MB|GB|KB|TB|ms|s|分钟|小时|秒|个|步|倍|万|亿|元)?",
            candidate,
            re.IGNORECASE,
        )
    )


def _pick_title_unit(units: list[_TextUnit]) -> _TextUnit | None:
    if not units:
        return None
    non_metric = [unit for unit in units if not _is_metric_only_text(unit.text)]
    pool_all = non_metric or list(units)
    max_size = max(unit.size for unit in pool_all)
    if max_size <= 0:
        return pool_all[0]
    candidates = [unit for unit in pool_all if abs(unit.size - max_size) < 0.01]
    candidates.sort(key=lambda unit: (unit.top, unit.left, unit.order))
    return candidates[0]


def _map_table_rows(
    rows: list[list[str]],
    *,
    slide_index: int | None,
    element_id: str,
    report: _Report,
    merged: bool = False,
    title: str = "",
) -> SlideElement | None:
    if not rows:
        report.add_unsupported(
            slide=slide_index,
            element_id=element_id,
            source_kind="table",
            reason="empty_table",
            detail="表格无任何行",
        )
        return None
    width = max((len(row) for row in rows), default=0)
    if width == 0:
        report.add_unsupported(
            slide=slide_index,
            element_id=element_id,
            source_kind="table",
            reason="empty_table",
            detail="表格无任何列",
        )
        return None
    padded = [_clean_row(row, width) for row in rows]
    header_row = padded[0]
    data_candidates = padded[1:]
    data_rows_filtered = [row for row in data_candidates if any(cell.strip() for cell in row)]
    skipped_empty_rows = len(data_candidates) - len(data_rows_filtered)
    if skipped_empty_rows:
        prefix = f"P{slide_index}" if slide_index is not None else "doc"
        report.warn(f"{prefix} {element_id}: 跳过 {skipped_empty_rows} 个全空表格数据行")
    if not any(cell.strip() for cell in header_row) and not data_rows_filtered:
        report.add_unsupported(
            slide=slide_index,
            element_id=element_id,
            source_kind="table",
            reason="empty_table",
            detail="表格所有单元格为空",
        )
        return None
    if merged:
        report.add_unsupported(
            slide=slide_index,
            element_id=element_id,
            source_kind="table",
            reason="table_merged_cells",
            detail="合并单元格按网格展开，合并关系未保留",
        )
    if not data_rows_filtered:
        cells = [cell for cell in header_row if cell.strip()]
        if not cells:
            return None
        prefix = f"P{slide_index}" if slide_index is not None else "doc"
        report.warn(f"{prefix} {element_id}: 单行表格降级为要点列表，保留全部单元格文本")
        try:
            return SlideElement(kind="bullets", title=title, items=tuple(cells))
        except DesignValidationError as exc:
            report.add_unsupported(
                slide=slide_index,
                element_id=element_id,
                source_kind="table",
                reason="table_mapping_failed",
                detail=f"STYLE-002 要点校验失败（{type(exc).__name__}）",
            )
            return None
    headers: list[str] = []
    normalized_header = False
    for col_index, cell in enumerate(header_row):
        if cell.strip():
            headers.append(cell)
        else:
            headers.append(_column_label(col_index))
            normalized_header = True
    if normalized_header:
        prefix = f"P{slide_index}" if slide_index is not None else "doc"
        report.warn(f"{prefix} {element_id}: 空表头单元格以结构列标签补齐（未改数据）")
    data_rows = [tuple(row) for row in data_rows_filtered]
    try:
        return SlideElement(
            kind="table",
            title=title,
            headers=tuple(headers),
            rows=tuple(data_rows),
        )
    except DesignValidationError as exc:
        report.add_unsupported(
            slide=slide_index,
            element_id=element_id,
            source_kind="table",
            reason="table_mapping_failed",
            detail=f"STYLE-002 表格校验失败（{type(exc).__name__}）",
        )
        all_rows = [headers, *[list(row) for row in data_rows]]
        fallback_items = tuple(
            " | ".join(cell for cell in row if cell.strip()) for row in all_rows
        )
        fallback_items = tuple(item for item in fallback_items if item.strip())
        if not fallback_items:
            return None
        return SlideElement(kind="bullets", title=title, items=fallback_items)


def _clean_row(row: Sequence[str], width: int) -> list[str]:
    cells = [_clean(str(cell)) for cell in row]
    if len(cells) < width:
        cells.extend([""] * (width - len(cells)))
    return cells


def _convert_chart_value(value: object) -> tuple[_ChartValue, str | None]:
    if isinstance(value, bool):
        return _clean(str(value)), "non_numeric_values"
    if isinstance(value, int):
        return value, None
    if isinstance(value, float):
        if not math.isfinite(value):
            return value, "non_finite_values"
        return value, None
    raw_text = _clean(str(value))
    if not raw_text:
        return raw_text, "non_numeric_values"
    if re.fullmatch(r"[+-]?\d+", raw_text):
        try:
            return int(raw_text), None
        except ValueError:
            pass
    try:
        number = float(raw_text)
    except (TypeError, ValueError):
        return raw_text, "non_numeric_values"
    if not math.isfinite(number):
        return raw_text, "non_finite_values"
    return number, None


def _chart_cell_text(value: _ChartValue) -> str:
    if isinstance(value, str):
        return value
    return _format_value(value)


def _chart_reasons(
    categories: list[str], series_items: list[tuple[str, list[_ChartValue]]]
) -> list[str]:
    reasons: list[str] = []
    if not categories:
        reasons.append("no_categories")
    if not series_items:
        reasons.append("no_series")
        return reasons
    for _name, values in series_items:
        if not values:
            reasons.append("empty_series_values")
            return reasons
        if len(values) != len(categories):
            reasons.append("series_length_mismatch")
            return reasons
        for value in values:
            if isinstance(value, str):
                reasons.append("non_numeric_values")
                return reasons
            if isinstance(value, int):
                if value < 0:
                    reasons.append("negative_values")
                    return reasons
                if value > MAX_CHART_VALUE:
                    reasons.append("value_out_of_range")
                    return reasons
                continue
            if not math.isfinite(value):
                reasons.append("non_finite_values")
                return reasons
            if value < 0.0:
                reasons.append("negative_values")
                return reasons
            if value > MAX_CHART_VALUE:
                reasons.append("value_out_of_range")
                return reasons
    return reasons


def _fallback_table_element(
    headers: list[str], rows: list[list[str]], *, title: str
) -> SlideElement | None:
    valid_rows = [row for row in rows if any(cell.strip() for cell in row)]
    if not valid_rows:
        return None
    try:
        return SlideElement(
            kind="table",
            title=title,
            headers=tuple(headers),
            rows=tuple(tuple(row) for row in valid_rows),
        )
    except DesignValidationError:
        items = tuple(" | ".join(cell for cell in row if cell.strip()) for row in valid_rows)
        items = tuple(item for item in items if item.strip())
        if not items:
            return None
        return SlideElement(kind="bullets", title=title, items=items)


def _map_chart(
    element: SourceElement, *, slide_index: int, report: _Report
) -> tuple[SlideElement | None, dict[str, Any]]:
    chart_type = _report_text(element.chart_type or "", 100)
    title = _clean(element.chart_title or "")
    categories: list[str] = []
    normalized_category = False
    for index, raw_category in enumerate(element.chart_categories):
        category = _clean(str(raw_category))
        if category:
            categories.append(category)
        else:
            categories.append(_category_label(index))
            normalized_category = True
    if normalized_category:
        report.warn(f"P{slide_index} {element.id}: 空图表分类名以结构标签补齐（未改数值）")
    series_items: list[tuple[str, list[_ChartValue]]] = []
    conversion_reasons: list[str] = []
    normalized_series = False
    for index, series in enumerate(element.chart_series):
        name = _clean(str(series.label or ""))
        if not name:
            name = _series_label(index)
            normalized_series = True
        try:
            raw_values = list(series.values)
        except TypeError:
            raw_values = []
        values: list[_ChartValue] = []
        for raw_value in raw_values:
            converted, issue = _convert_chart_value(raw_value)
            values.append(converted)
            if issue is not None and issue not in conversion_reasons:
                conversion_reasons.append(issue)
        series_items.append((name, values))
    if normalized_series:
        report.warn(f"P{slide_index} {element.id}: 空图表系列名以结构标签补齐（未改数值）")
    reasons = _chart_reasons(categories, series_items)
    for issue in conversion_reasons:
        if issue not in reasons:
            reasons.append(issue)
    if not reasons:
        try:
            chart_series_payload: list[ChartSeries] = []
            for name, values in series_items:
                numeric_values = tuple(
                    float(value) for value in values if not isinstance(value, str)
                )
                chart_series_payload.append(ChartSeries(name=name, values=numeric_values))
            chart_element = SlideElement(
                kind="chart",
                title=title,
                categories=tuple(categories),
                series=tuple(chart_series_payload),
            )
            return chart_element, {"mapping": "chart", "chart_type": chart_type}
        except DesignValidationError as exc:
            reasons = ["validation_failed"]
            report.warn(
                f"P{slide_index} {element.id}: 图表元素契约校验失败（{type(exc).__name__}），"
                "已按表格保留原始分类/系列/数值"
            )
    detail = "原因：" + "、".join(dict.fromkeys(reasons)) + "；已保留原始分类/系列/数值"
    if series_items:
        report.add_unsupported(
            slide=slide_index,
            element_id=element.id,
            source_kind="chart",
            reason="chart_fallback_table",
            detail=detail,
        )
        if categories:
            row_count = max([len(categories)] + [len(values) for _, values in series_items])
            headers = ["类别", *[name for name, _ in series_items]]
            rows: list[list[str]] = []
            for row_index in range(row_count):
                category = categories[row_index] if row_index < len(categories) else ""
                cells = [category]
                for _name, values in series_items:
                    if row_index < len(values):
                        cells.append(_chart_cell_text(values[row_index]))
                    else:
                        cells.append("")
                if any(cell.strip() for cell in cells):
                    rows.append(cells)
            fallback = _fallback_table_element(headers, rows, title=title)
            if fallback is not None:
                return fallback, {"mapping": "table_fallback", "chart_type": chart_type}
        headers = ["系列", "数值"]
        rows = []
        for name, values in series_items:
            if not values:
                rows.append([name, ""])
            for value in values:
                rows.append([name, _chart_cell_text(value)])
        fallback = _fallback_table_element(headers, rows, title=title)
        if fallback is not None:
            return fallback, {"mapping": "table_fallback", "chart_type": chart_type}
    else:
        report.add_unsupported(
            slide=slide_index,
            element_id=element.id,
            source_kind="chart",
            reason="chart_no_series",
            detail=detail,
        )
        if categories:
            try:
                return (
                    SlideElement(kind="bullets", title=title, items=tuple(categories)),
                    {"mapping": "bullets_fallback", "chart_type": chart_type},
                )
            except DesignValidationError:
                pass
        if title:
            return (
                SlideElement(kind="text", text=title),
                {"mapping": "text_fallback", "chart_type": chart_type},
            )
    return None, {"mapping": "unsupported", "chart_type": chart_type}


def _map_picture(
    element: SourceElement,
    *,
    slide_index: int,
    source_path: Path,
    asset_dir: Path | None,
    asset_prefix: str,
    report: _Report,
) -> SlideElement | None:
    alt = _clean(element.alt_text or "")
    media_part = element.media_part or ""
    digest_source = element.media_sha256 or ""
    if not media_part:
        report.add_unsupported(
            slide=slide_index,
            element_id=element.id,
            source_kind="picture",
            reason="missing_media_part",
            detail="无法定位图片媒体部件",
        )
        return None
    extension = _safe_extension(media_part)
    safe_id = re.sub(r"[^A-Za-z0-9_-]+", "-", element.id).strip("-") or "img"
    safe_digest = re.sub(r"[^A-Za-z0-9]+", "", digest_source[:8]) or "nohash"
    filename = f"slide-{slide_index:02d}-{safe_id}-{safe_digest}.{extension}"
    image_path = f"{asset_prefix}/{filename}"
    exported = False
    if asset_dir is not None:
        try:
            with zipfile.ZipFile(source_path, "r") as archive:
                names = set(archive.namelist())
                if media_part not in names:
                    raise KeyError(media_part)
                data = archive.read(media_part)
            target_dir = Path(asset_dir)
            target_dir.mkdir(parents=True, exist_ok=True)
            (target_dir / filename).write_bytes(data)
            exported = True
        except (OSError, KeyError, zipfile.BadZipFile) as exc:
            report.add_unsupported(
                slide=slide_index,
                element_id=element.id,
                source_kind="picture",
                reason="image_export_failed",
                detail=type(exc).__name__,
            )
            return None
    else:
        report.warn(
            f"P{slide_index} {element.id}: 图片资产未导出（未提供 asset_dir），"
            f"仅保留相对占位引用 {image_path}"
        )
    sanitized_digest = re.sub(r"[^A-Za-z0-9]+", "", digest_source)[:64] or None
    report.media.append(
        {
            "slide": slide_index,
            "element_id": _report_text(element.id, 80),
            "asset": image_path,
            "sha256": sanitized_digest,
            "exported": exported,
        }
    )
    try:
        return SlideElement(kind="image", image_path=image_path, alt=alt)
    except DesignValidationError as exc:
        report.add_unsupported(
            slide=slide_index,
            element_id=element.id,
            source_kind="picture",
            reason="image_mapping_failed",
            detail=f"STYLE-002 图片元素校验失败（{type(exc).__name__}）",
        )
        return None


@dataclass
class _MappedSlide:
    slide: SlideSpec | None
    record: dict[str, Any]
    cover_author_hint: str = ""
    semantic_warnings: tuple[str, ...] = ()
    semantic_stats: dict[str, Any] = field(default_factory=dict)


def _map_pptx_slide(
    source_slide: SourceSlide,
    *,
    is_first: bool,
    is_last: bool,
    source_path: Path,
    asset_dir: Path | None,
    asset_prefix: str,
    report: _Report,
    noise_profile: NoiseProfile | None = None,
    slide_width: float = 13.333,
    slide_height: float = 7.5,
    semantic_llm: bool = False,
    llm_backend: Any | None = None,
) -> _MappedSlide:
    index = source_slide.index
    leaves = _walk_leaf_elements(source_slide.elements, slide_index=index, report=report)
    text_units: list[_TextUnit] = []
    data_entries: list[tuple[SlideElement, str, str, dict[str, Any]]] = []
    source_kinds: dict[str, str] = {}
    source_extras: dict[str, dict[str, Any]] = {}
    targets: dict[str, list[str]] = {}
    failed_alts: list[str] = []

    def add_target(source_id: str, source_kind: str, target: str) -> None:
        source_kinds.setdefault(source_id, source_kind)
        bucket = targets.setdefault(source_id, [])
        if target not in bucket:
            bucket.append(target)

    unit_order = 0
    has_table = False
    has_chart = False
    for element in leaves:
        source_kinds.setdefault(element.id, element.kind)
        if element.kind in ("text", "autoshape"):
            if element.kind == "autoshape":
                report.add_unsupported(
                    slide=index,
                    element_id=element.id,
                    source_kind="autoshape",
                    reason="shape_geometry_not_supported",
                    detail="形状几何/填充/线条未映射，文本内容保留",
                )
                if not any(_clean(p.text) for p in element.paragraphs):
                    add_target(element.id, element.kind, "unsupported")
            if element.degradation_note:
                report.add_unsupported(
                    slide=index,
                    element_id=element.id,
                    source_kind=element.kind,
                    reason="decoration_not_preserved",
                    detail="源形状主题/颜色等装饰样式未保留，文本内容保留",
                )
            for paragraph_index, paragraph in enumerate(element.paragraphs):
                text = _clean(paragraph.text)
                if not text:
                    continue
                top = element.top_in if element.top_in is not None else 1e9
                left = element.left_in if element.left_in is not None else 1e9
                width_raw = getattr(element, "width_in", None)
                height_raw = getattr(element, "height_in", None)
                width = width_raw if width_raw is not None else 0.0
                height = height_raw if height_raw is not None else 0.0
                bullet_marked = bool(getattr(paragraph, "bullet_char", None)) or bool(
                    re.match(r"^\s*(?:[·•●▪◦‣]|[-–—*]\s+)", text)
                )
                text_units.append(
                    _TextUnit(
                        element_id=element.id,
                        source_kind=element.kind,
                        order=unit_order,
                        text=text,
                        size=_paragraph_size(paragraph),
                        top=float(top),
                        left=float(left),
                        width=float(width),
                        height=float(height),
                        bullet_marked=bullet_marked,
                        paragraph_index=paragraph_index,
                    )
                )
                unit_order += 1
        elif element.kind == "table":
            has_table = True
            mapped = _map_table_rows(
                element.table_rows,
                slide_index=index,
                element_id=element.id,
                report=report,
                merged=bool(element.table_merged_cells),
            )
            if mapped is not None:
                data_entries.append((mapped, element.id, "table", {"source_kind": "table"}))
            else:
                add_target(element.id, "table", "unsupported")
        elif element.kind == "chart":
            has_chart = True
            mapped_chart, extra = _map_chart(element, slide_index=index, report=report)
            if mapped_chart is not None:
                data_entries.append((mapped_chart, element.id, "chart", extra))
                source_extras[element.id] = extra
            else:
                add_target(element.id, "chart", "unsupported")
        elif element.kind == "picture":
            mapped_picture = _map_picture(
                element,
                slide_index=index,
                source_path=source_path,
                asset_dir=asset_dir,
                asset_prefix=asset_prefix,
                report=report,
            )
            if mapped_picture is not None:
                data_entries.append((mapped_picture, element.id, "picture", {}))
            else:
                add_target(element.id, "picture", "unsupported")
                alt = _clean(element.alt_text or "")
                if alt:
                    failed_alts.append(alt)
        elif element.kind == "other":
            report.add_unsupported(
                slide=index,
                element_id=element.id,
                source_kind="other",
                reason="unsupported_shape",
                detail="源形状无对应 STYLE-002 槽位",
            )
            add_target(element.id, "other", "unsupported")
        else:
            report.add_unsupported(
                slide=index,
                element_id=element.id,
                source_kind=element.kind,
                reason=f"unknown_kind_{element.kind}",
                detail="未知源元素类型",
            )
            add_target(element.id, element.kind, "unsupported")

    raw_lines = tuple(unit.text.strip() for unit in text_units if unit.text.strip())
    cleaned_slide = clean_slide_units(
        [_to_semantic_unit(unit) for unit in text_units],
        slide_index=index,
        profile=noise_profile or NoiseProfile(),
        slide_width=slide_width,
        slide_height=slide_height,
    )
    cleaned_units = [_from_semantic_unit(unit) for unit in cleaned_slide.kept]
    title_unit = _pick_title_unit(cleaned_units)
    title_pos = cleaned_units.index(title_unit) if title_unit is not None else None
    kicker_units: list[_TextUnit] = []
    if title_pos is not None and title_pos > 0:
        leading = cleaned_units[:title_pos]
        if all(len(unit.text) <= 40 and "\n" not in unit.text for unit in leading):
            kicker_units = leading
    body_units = [
        unit
        for unit in cleaned_units
        if unit is not title_unit and unit not in kicker_units
    ]
    kicker_text = " · ".join(unit.text for unit in kicker_units) if kicker_units else ""
    semantic_base_stats: dict[str, Any] = {
        "slide": index,
        "source_units": len(text_units),
        "kept_units": len(cleaned_units),
        "skipped": dict(cleaned_slide.skipped_counts),
        "duplicate_units": cleaned_slide.duplicate_count,
    }
    base_semantic_warnings = tuple(semantic_warning_lines(index, semantic_base_stats))

    notes = _clean(source_slide.notes)
    if failed_alts:
        additions = [f"图片描述：{alt}" for alt in failed_alts]
        notes = "\n".join(part for part in [notes, *additions] if part)

    elements: list[SlideElement] = []
    subtitle_text = ""
    cover_author_hint = ""
    role = "content"
    title_override = ""
    kicker_override = ""

    def append_data_elements(offset: int) -> None:
        for position, (data_element, source_id, source_kind, _extra) in enumerate(data_entries):
            element_index = offset + position
            elements.append(data_element)
            add_target(source_id, source_kind, f"elements[{element_index}:{data_element.kind}]")

    def assign_text_targets(unit_list: Sequence[_TextUnit], element_index: int, kind: str) -> None:
        for unit in unit_list:
            add_target(unit.element_id, unit.source_kind, f"elements[{element_index}:{kind}]")

    is_cover = is_first and source_slide.role_hint == "cover" and not has_table and not has_chart
    if is_cover:
        role = "cover"
        non_pair_units = [unit for unit in body_units if _parse_pair(unit.text) is None]
        for unit in body_units:
            parsed_pair = _parse_pair(unit.text)
            if (
                parsed_pair is not None
                and _AUTHOR_LABEL_RE.search(parsed_pair[0])
                and not cover_author_hint
            ):
                cover_author_hint = parsed_pair[1]
        remaining_units = list(body_units)
        if non_pair_units:
            subtitle_unit = non_pair_units[0]
            subtitle_text = subtitle_unit.text
            add_target(subtitle_unit.element_id, subtitle_unit.source_kind, "subtitle")
            remaining_units = [unit for unit in body_units if unit is not subtitle_unit]
        remaining_parsed = [_parse_pair(unit.text) for unit in remaining_units]
        if remaining_units and all(item is not None for item in remaining_parsed):
            kv_pairs = tuple(
                LabelValue(label=item[0], value=item[1])
                for item in remaining_parsed
                if item is not None
            )
            cover_text_element: SlideElement | None = SlideElement(kind="kv", pairs=kv_pairs)
            cover_units_in_element = remaining_units
        elif remaining_units:
            items = tuple(unit.text for unit in remaining_units)
            if len(items) == 1:
                cover_text_element = SlideElement(kind="text", text=items[0])
            else:
                cover_text_element = SlideElement(kind="bullets", items=items)
            cover_units_in_element = remaining_units
        else:
            cover_text_element = None
            cover_units_in_element = []
        if cover_text_element is not None:
            elements.append(cover_text_element)
            if cover_units_in_element:
                assign_text_targets(cover_units_in_element, 0, cover_text_element.kind)
            append_data_elements(1)
        else:
            append_data_elements(0)
        if title_unit is not None:
            add_target(title_unit.element_id, title_unit.source_kind, "title")
        for unit in kicker_units:
            add_target(unit.element_id, unit.source_kind, "kicker")
        fallback_title = "封面"
        title_text = title_unit.text if title_unit is not None else ""
        if not title_text:
            if elements:
                report.warn(f"P{index}: 源页无标题文本，以结构标题「{fallback_title}」占位")
                title_text = fallback_title
            else:
                record = _build_slide_record(
                    index,
                    source_slide,
                    None,
                    source_kinds,
                    source_extras,
                    targets,
                    "empty_cover_slide",
                    semantic=semantic_base_stats,
                )
                return _MappedSlide(
                    slide=None,
                    record=record,
                    semantic_warnings=base_semantic_warnings,
                    semantic_stats=dict(semantic_base_stats),
                )
        notes = _append_clean_archive_note(
            notes, index=index, cleaned_slide=cleaned_slide, raw_lines=raw_lines
        )
        try:
            slide_spec = SlideSpec(
                role=role,
                title=title_text,
                subtitle=subtitle_text,
                kicker=kicker_text,
                elements=tuple(elements),
                notes=notes,
            )
        except DesignValidationError as exc:
            report.add_unsupported(
                slide=index,
                element_id="slide",
                source_kind="slide",
                reason="slide_mapping_failed",
                detail=f"STYLE-002 封面契约校验失败（{type(exc).__name__}）",
            )
            record = _build_slide_record(
                index,
                source_slide,
                None,
                source_kinds,
                source_extras,
                targets,
                "cover_validation_failed",
                semantic=semantic_base_stats,
            )
            return _MappedSlide(
                slide=None,
                record=record,
                semantic_warnings=base_semantic_warnings,
                semantic_stats=dict(semantic_base_stats),
            )
        record = _build_slide_record(
            index,
            source_slide,
            slide_spec,
            source_kinds,
            source_extras,
            targets,
            semantic=semantic_base_stats,
        )
        return _MappedSlide(
            slide=slide_spec,
            record=record,
            cover_author_hint=cover_author_hint,
            semantic_warnings=base_semantic_warnings,
            semantic_stats=dict(semantic_base_stats),
        )

    if (
        source_slide.role_hint == "section"
        and len(body_units) <= 1
        and not data_entries
    ):
        role = "section"
        subtitle_text = body_units[0].text if body_units else ""
        if body_units:
            add_target(body_units[0].element_id, body_units[0].source_kind, "subtitle")
        if title_unit is not None:
            add_target(title_unit.element_id, title_unit.source_kind, "title")
        for unit in kicker_units:
            add_target(unit.element_id, unit.source_kind, "kicker")
        fallback_title = "章节"
        title_text = title_unit.text if title_unit is not None else ""
        if not title_text:
            report.warn(f"P{index}: 源页无标题文本，以结构标题「{fallback_title}」占位")
            title_text = fallback_title
        notes = _append_clean_archive_note(
            notes, index=index, cleaned_slide=cleaned_slide, raw_lines=raw_lines
        )
        try:
            slide_spec = SlideSpec(
                role=role,
                title=title_text,
                subtitle=subtitle_text,
                kicker=kicker_text,
                notes=notes,
            )
        except DesignValidationError as exc:
            report.add_unsupported(
                slide=index,
                element_id="slide",
                source_kind="slide",
                reason="slide_mapping_failed",
                detail=f"STYLE-002 章节页契约校验失败（{type(exc).__name__}）",
            )
            record = _build_slide_record(
                index,
                source_slide,
                None,
                source_kinds,
                source_extras,
                targets,
                "section_validation_failed",
                semantic=semantic_base_stats,
            )
            return _MappedSlide(
                slide=None,
                record=record,
                semantic_warnings=base_semantic_warnings,
                semantic_stats=dict(semantic_base_stats),
            )
        record = _build_slide_record(
            index,
            source_slide,
            slide_spec,
            source_kinds,
            source_extras,
            targets,
            semantic=semantic_base_stats,
        )
        return _MappedSlide(
            slide=slide_spec,
            record=record,
            semantic_warnings=base_semantic_warnings,
            semantic_stats=dict(semantic_base_stats),
        )

    semantic_result: SemanticSlide | None = None
    if body_units:
        semantic_result = reconstruct_slide_body(
            [_to_semantic_unit(unit) for unit in body_units],
            slide_index=index,
            slide_width=slide_width,
            slide_height=slide_height,
            title=title_unit.text if title_unit is not None else "",
            kicker=kicker_text,
            raw_lines=cleaned_slide.raw_lines,
            skipped_counts=cleaned_slide.skipped_counts,
            duplicate_count=cleaned_slide.duplicate_count,
            llm_enabled=semantic_llm,
            llm_backend=llm_backend,
        )
        if semantic_result.elements:
            offset = len(elements)
            elements.extend(semantic_result.elements)
            groups = semantic_result.element_units
            for i, part in enumerate(semantic_result.elements):
                group = groups[i] if i < len(groups) else ()
                if group:
                    assign_text_targets(
                        [body_units[j] for j in group if 0 <= j < len(body_units)],
                        offset + i, part.kind)
            append_data_elements(len(elements))
        else:
            fallback = _fallback_body_element(body_units)
            if fallback is not None:
                elements.append(fallback)
                assign_text_targets(body_units, 0, fallback.kind)
                append_data_elements(len(elements))
                report.warn(f"P{index}: 语义重建未产出元素，已回退正文映射")
            else:
                append_data_elements(0)
        if semantic_result.title:
            title_override = semantic_result.title
        if semantic_result.kicker:
            kicker_override = semantic_result.kicker
        if semantic_result.needs_archive and semantic_result.archive_lines:
            noise_total = sum(cleaned_slide.skipped_counts.values())
            archive_note_lines = [
                "语义重构："
                f"去噪 {noise_total}；合并 {int(semantic_result.stats.get('merged_units', 0))}；"
                f"溢出 {semantic_result.overflow_count}；来源：PPTX P{index}"
            ]
            archive_note_lines.append("原文：")
            full_archive = archive_lines_from_raw(raw_lines)
            archive_note_lines.extend(full_archive or semantic_result.archive_lines)
            notes = "\n".join(
                part for part in [notes, *archive_note_lines] if part
            )
        notes = merge_notes_bounded(notes, semantic_result.llm_notes)
    else:
        append_data_elements(0)
        notes = _append_clean_archive_note(
            notes, index=index, cleaned_slide=cleaned_slide, raw_lines=raw_lines
        )
    extra_semantic_warnings = (
        semantic_result.warnings if semantic_result is not None else ()
    )
    semantic_warnings_for_slide = tuple(
        dict.fromkeys((*base_semantic_warnings, *extra_semantic_warnings))
    )

    if title_unit is not None:
        add_target(title_unit.element_id, title_unit.source_kind, "title")
    for unit in kicker_units:
        add_target(unit.element_id, unit.source_kind, "kicker")

    fallback_from_data = ""
    if not fallback_from_data:
        for element in leaves:
            if element.kind == "table":
                first_row = next((row for row in element.table_rows if row), [])
                fallback_from_data = next(
                    (_clean(cell) for cell in first_row if _clean(cell)), ""
                )
                if fallback_from_data:
                    break
        if not fallback_from_data:
            for element in leaves:
                if element.kind == "chart":
                    if element.chart_title and _clean(element.chart_title):
                        fallback_from_data = _clean(element.chart_title)
                        break
                    if element.chart_categories:
                        candidate = _clean(str(element.chart_categories[0]))
                        if candidate:
                            fallback_from_data = candidate
                            break
        if not fallback_from_data:
            for element in leaves:
                if element.kind == "picture" and element.alt_text:
                    candidate = _clean(element.alt_text)
                    if candidate:
                        fallback_from_data = candidate
                        break
    title_text = title_unit.text if title_unit is not None else ""
    if title_override:
        title_text = title_override
    if kicker_override:
        kicker_text = kicker_override
    if not title_text:
        if fallback_from_data:
            title_text = fallback_from_data
            report.warn(f"P{index}: 源页无标题文本，以源内容派生标题")
        elif elements:
            title_text = "内容页"
            report.warn(f"P{index}: 源页无标题文本，以结构标题「{title_text}」占位")
        else:
            record = _build_slide_record(
                index,
                source_slide,
                None,
                source_kinds,
                source_extras,
                targets,
                "empty_slide",
                semantic=_semantic_record_stats(semantic_result, semantic_base_stats),
            )
            return _MappedSlide(
                slide=None,
                record=record,
                semantic_warnings=semantic_warnings_for_slide,
                semantic_stats=_semantic_record_stats(semantic_result, semantic_base_stats),
            )

    mapped_has_chart = any(element.kind == "chart" for element in elements)
    mapped_has_table = any(element.kind == "table" for element in elements)
    semantic_primary = [element for element in elements if element.kind != "callout"]
    has_media_elements = any(
        element.kind in ("table", "chart", "image") for element in elements
    )
    if not elements:
        role = "section"
    elif source_slide.role_hint == "summary" or (
        is_last and bool(_SUMMARY_TITLE_RE.search(title_text))
    ):
        role = "summary"
    elif mapped_has_chart and mapped_has_table:
        role = "data"
    elif mapped_has_chart:
        role = "chart"
    elif mapped_has_table:
        role = "table"
    elif (
        not has_media_elements
        and semantic_result is not None
        and semantic_result.role_hint in ("cards", "key-points", "timeline")
        and len(semantic_primary) == 1
        and semantic_primary[0].kind not in ("table", "chart", "image")
    ):
        role = semantic_result.role_hint
    elif len(elements) == 1 and elements[0].kind == "cards":
        role = "cards"
    elif (
        len(elements) == 1
        and elements[0].kind == "bullets"
        and len(elements[0].items) >= 2
    ):
        role = "key-points"
    else:
        role = "content"
    try:
        slide_spec = SlideSpec(
            role=role,
            title=title_text,
            kicker=kicker_text,
            elements=tuple(elements),
            notes=notes,
        )
    except DesignValidationError as exc:
        report.add_unsupported(
            slide=index,
            element_id="slide",
            source_kind="slide",
            reason="slide_mapping_failed",
            detail=f"STYLE-002 页面契约校验失败（{type(exc).__name__}）",
        )
        record = _build_slide_record(
            index,
            source_slide,
            None,
            source_kinds,
            source_extras,
            targets,
            "slide_validation_failed",
            semantic=_semantic_record_stats(semantic_result, semantic_base_stats),
        )
        return _MappedSlide(
            slide=None,
            record=record,
            semantic_warnings=semantic_warnings_for_slide,
            semantic_stats=_semantic_record_stats(semantic_result, semantic_base_stats),
        )
    record = _build_slide_record(
        index,
        source_slide,
        slide_spec,
        source_kinds,
        source_extras,
        targets,
        semantic=_semantic_record_stats(semantic_result, semantic_base_stats),
    )
    return _MappedSlide(
        slide=slide_spec,
        record=record,
        semantic_warnings=semantic_warnings_for_slide,
        semantic_stats=_semantic_record_stats(semantic_result, semantic_base_stats),
    )


def _append_clean_archive_note(
    notes: str,
    *,
    index: int,
    cleaned_slide: CleanedSlide,
    raw_lines: Sequence[str] | None = None,
) -> str:
    skipped = dict(cleaned_slide.skipped_counts or {})
    duplicate_count = int(cleaned_slide.duplicate_count or 0)
    if not skipped and not duplicate_count:
        return notes
    archive = archive_lines_from_raw(cleaned_slide.raw_lines if raw_lines is None else raw_lines)
    if not archive:
        return notes
    noise_total = sum(int(count or 0) for count in skipped.values())
    header = (
        f"语义重构：去噪 {noise_total}；去重 {duplicate_count}；合并 0；溢出 0；"
        f"来源：PPTX P{index}"
    )
    block_lines = [header, "原文：", *archive]
    return "\n".join(part for part in [notes, *block_lines] if part)


def _semantic_record_stats(
    semantic_result: SemanticSlide | None, base_stats: Mapping[str, Any]
) -> dict[str, Any]:
    if semantic_result is not None:
        stats = dict(base_stats)
        for key, value in semantic_result.stats.items():
            if key in ("source_units", "kept_units"):
                continue
            stats[key] = value
        stats["source_units"] = int(
            base_stats.get("source_units", semantic_result.stats.get("source_units", 0))
        )
        stats["kept_units"] = int(
            base_stats.get("kept_units", semantic_result.stats.get("kept_units", 0))
        )
        stats["blocks"] = dict(semantic_result.block_counts)
        return stats
    return dict(base_stats)


def _build_slide_record(
    index: int,
    source_slide: SourceSlide,
    slide: SlideSpec | None,
    source_kinds: Mapping[str, str],
    source_extras: Mapping[str, Mapping[str, Any]],
    targets: Mapping[str, list[str]],
    skip_reason: str | None = None,
    semantic: Mapping[str, Any] | None = None,
) -> dict[str, Any]:
    mappings: list[dict[str, Any]] = []
    for source_id, source_kind in source_kinds.items():
        target_list = targets.get(source_id)
        if not target_list:
            continue
        entry: dict[str, Any] = {
            "source_id": _report_text(source_id, 120),
            "source_kind": _report_text(source_kind, 60),
            "targets": [_report_text(target, 120) for target in target_list],
        }
        extra = source_extras.get(source_id)
        if extra:
            entry["extra"] = _sanitize_report_value(dict(extra))
        mappings.append(entry)
    record: dict[str, Any] = {
        "slide": index,
        "mapped": slide is not None,
        "source_role_hint": _report_text(source_slide.role_hint, 40),
        "target_role": slide.role if slide is not None else None,
        "notes_present": bool(source_slide.notes.strip()),
        "mappings": mappings,
    }
    if skip_reason:
        record["skip_reason"] = skip_reason
    if semantic:
        record["semantic"] = _sanitize_report_value(dict(semantic))
    return record


def _read_pptx_core_properties(path: Path) -> tuple[str, str, str]:
    try:
        presentation = Presentation(str(path))
        props = presentation.core_properties
        title = _clean(str(props.title or ""))
        author = _clean(str(props.author or "")) or _clean(str(props.last_modified_by or ""))
        subject = _clean(str(props.subject or ""))
        return title, author, subject
    except Exception:
        return "", "", ""


def outline_from_pptx(
    path: str | Path,
    *,
    asset_dir: str | Path | None = None,
    asset_prefix: str = DEFAULT_ASSET_PREFIX,
    semantic_llm: bool | None = None,
    semantic_refine: bool = False,
    llm_backend: Any | None = None,
) -> ContentOutlineResult:
    """把既有 PPTX 只读映射为 STYLE-002 DeckOutline + provenance/warnings。

    - 源文件始终只读；不联网、不写源目录（仅显式传 ``asset_dir`` 时导出图片）；
    - 输出保证为合法 ``DeckOutline``（构造时通过 STYLE-002 严格校验）；
    - 表格/图表真实数值、分类/系列、源文本与 notes 原样保留；
    - 无对应槽位的元素/属性进入 warnings + unsupported，不静默丢弃；
    - 默认离线；显式 ``semantic_refine=True`` + 注入 ``llm_backend`` 才启用 LLM 精炼；
      ``semantic_llm=True`` 仅保留旧占位兼容（忽略并告警 AESTH-010b），二者同为 True 时
      ``semantic_refine`` 优先。
    """
    normalized_prefix = _validate_relative_prefix(asset_prefix)
    if asset_dir is not None:
        if not isinstance(asset_dir, (str, Path)) or not str(asset_dir).strip():
            raise ValueError("asset_dir 必须是非空路径")
        asset_path = Path(asset_dir)
        if asset_path.exists() and not asset_path.is_dir():
            raise ValueError("asset_dir 必须是目录路径")
    source = Path(path)
    if not source.exists():
        raise FileNotFoundError("源 PPTX 不存在")
    if not source.is_file():
        raise ValueError("源 PPTX 不是常规文件")
    try:
        file_size = source.stat().st_size
    except OSError:
        file_size = 0
    if file_size == 0:
        raise ValueError("源 PPTX 为空文件")
    try:
        ir = extract_deck(source)
    except FileNotFoundError as exc:
        raise FileNotFoundError("源 PPTX 不存在") from exc
    except ValueError as exc:
        raise ValueError(f"无法解析源 PPTX：{_report_text(exc, 240)}") from exc
    except Exception as exc:
        raise ValueError(f"无法解析源 PPTX：{type(exc).__name__}") from exc
    if not ir.slides:
        raise ValueError("源 PPTX 不含任何幻灯片，无法生成大纲")

    slide_width = float(getattr(ir, "slide_width_in", None) or 13.333)
    slide_height = float(getattr(ir, "slide_height_in", None) or 7.5)
    prescanned = [_prescan_units(source_slide) for source_slide in ir.slides]
    noise_profile = build_noise_profile(
        prescanned, slide_width=slide_width, slide_height=slide_height
    )
    llm_on = is_llm_enabled(semantic_refine)
    legacy_placeholder = bool(semantic_llm) and not llm_on
    resolved_backend, llm_error_code = resolve_llm_backend(
        llm_backend, enabled=llm_on
    )
    effective_llm = bool(llm_on and resolved_backend is not None)
    report = _Report()
    if legacy_placeholder:
        report.warn("语义重构：LLM 路径位于 AESTH-010b，本核心版忽略 semantic_llm")
    mapped: list[_MappedSlide] = []
    total = len(ir.slides)
    for position, source_slide in enumerate(ir.slides):
        mapped.append(
            _map_pptx_slide(
                source_slide,
                is_first=position == 0,
                is_last=position == total - 1,
                source_path=source,
                asset_dir=Path(asset_dir) if asset_dir is not None else None,
                asset_prefix=normalized_prefix,
                report=report,
                noise_profile=noise_profile,
                slide_width=slide_width,
                slide_height=slide_height,
                semantic_llm=effective_llm,
                llm_backend=resolved_backend,
            )
        )
    slides = [item.slide for item in mapped if item.slide is not None]
    if not slides:
        raise ValueError("源 PPTX 没有可映射的内容")
    for item in mapped:
        if item.slide is None:
            slide_index = item.record.get("slide")
            report.warn(f"P{slide_index}: 空白/不可映射页已跳过（保留在其他页内容中）")

    core_title, core_author, core_subject = _read_pptx_core_properties(source)
    cover_slide = slides[0] if slides and slides[0].role == "cover" else None
    cover_title = cover_slide.title if cover_slide is not None else ""
    cover_subtitle = cover_slide.subtitle if cover_slide is not None else ""
    deck_title = core_title or cover_title or slides[0].title
    if not _clean(deck_title):
        deck_title = "演示文稿"
        report.warn("未能从源 PPTX 提取标题，以结构标题「演示文稿」占位")
    deck_subtitle = cover_subtitle or core_subject
    author = core_author
    if not author:
        for item in mapped:
            if item.cover_author_hint:
                author = item.cover_author_hint
                break
    outline = DeckOutline(
        title=deck_title,
        subtitle=deck_subtitle,
        author=author,
        slides=tuple(slides),
    )
    semantic_warnings: list[str] = []
    noise_totals: dict[str, int] = {}
    aggregate_blocks: dict[str, int] = {}
    merged_total = 0
    duplicate_total = 0
    overflow_total = 0
    trimmed_total = 0
    source_total = 0
    kept_total = 0
    llm_counts = {"applied": 0, "fallback": 0, "rejected": 0}
    if llm_on and llm_error_code:
        semantic_warnings.append(str(llm_error_code)[:64])
        llm_counts["fallback"] = 1
    for item in mapped:
        for warning in item.semantic_warnings:
            if warning not in semantic_warnings:
                semantic_warnings.append(warning)
        stats = item.semantic_stats or {}
        skipped = stats.get("skipped") or {}
        if isinstance(skipped, Mapping):
            for code, count in skipped.items():
                noise_totals[str(code)] = noise_totals.get(str(code), 0) + int(count or 0)
        blocks = stats.get("blocks") or {}
        if isinstance(blocks, Mapping):
            for kind, count in blocks.items():
                aggregate_blocks[str(kind)] = aggregate_blocks.get(str(kind), 0) + int(
                    count or 0
                )
        merged_total += int(stats.get("merged_units", 0) or 0)
        duplicate_total += int(stats.get("duplicate_units", 0) or 0)
        overflow_total += int(stats.get("overflow_units", 0) or 0)
        trimmed_total += int(stats.get("trimmed_units", 0) or 0)
        source_total += int(stats.get("source_units", 0) or 0)
        kept_total += int(stats.get("kept_units", 0) or 0)
        llm_status = str(stats.get("llm_status", "not_used"))
        if llm_status in llm_counts:
            llm_counts[llm_status] += 1
    for warning in semantic_warnings:
        report.warnings.append(_report_text(warning, _MAX_REPORT_TEXT))
    semantic_stats = {
        "schema_version": SEMANTIC_SCHEMA_VERSION,
        "engine_version": SEMANTIC_ENGINE_VERSION,
        "max_page_blocks": 6,
        "source_units": source_total,
        "kept_units": kept_total,
        "noise_skipped": dict(sorted(noise_totals.items())),
        "duplicate_units": duplicate_total,
        "merged_units": merged_total,
        "overflow_units": overflow_total,
        "trimmed_units": trimmed_total,
        "blocks": dict(sorted(aggregate_blocks.items())),
        "llm": {
            "enabled": bool(llm_on),
            "available": bool(resolved_backend is not None),
            "error_code": str(llm_error_code),
            **llm_counts,
        },
    }
    provenance = {
        "schema_version": CONTENT_OUTLINE_SCHEMA_VERSION,
        "generator": {
            "name": "pptforge.design.content_outline",
            "version": CONTENT_OUTLINE_ENGINE_VERSION,
            "mode": "deterministic_offline",
        },
        "source": {
            "format": "pptx",
            "sha256": ir.source_sha256,
            "bytes": file_size,
            "slide_count": total,
            "mapped_slide_count": len(slides),
        },
        "slide_map": [item.record for item in mapped],
        "media": report.media,
        "semantic": {
            "stats": semantic_stats,
            "warnings": [_report_text(item, _MAX_REPORT_TEXT) for item in semantic_warnings],
        },
    }
    return ContentOutlineResult(
        outline=outline,
        provenance=provenance,
        warnings=tuple(report.warnings),
        unsupported=tuple(report.unsupported),
        semantic_warnings=tuple(semantic_warnings),
        semantic_stats=semantic_stats,
    )


@dataclass
class _DocItem:
    text: str
    locator: str


@dataclass
class _DocImage:
    locator: str


@dataclass
class _DocBlock:
    source_title: str
    display_title: str
    items: list[_DocItem] = field(default_factory=list)
    tables: list[tuple[list[list[str]], str]] = field(default_factory=list)
    images: list[_DocImage] = field(default_factory=list)
    locators: list[str] = field(default_factory=list)
    is_title_section: bool = False


@dataclass
class _PageDraft:
    slide: SlideSpec
    locators: list[str]
    targets: list[str]
    origin: str


def _append_unique(values: list[str], additions: Sequence[str]) -> None:
    for item in additions:
        if item and item not in values:
            values.append(item)


def _resolve_document_title(
    document: DocumentContent, explicit_title: str | None
) -> tuple[str, str, int | None]:
    if explicit_title is not None:
        if not isinstance(explicit_title, str) or not explicit_title.strip():
            raise ValueError("title 必须是非空字符串")
        return _clean(explicit_title), "explicit", None
    metadata_title = document.metadata.get("title")
    if isinstance(metadata_title, str) and metadata_title.strip():
        return _clean(metadata_title), "metadata.title", None
    for index, section in enumerate(document.sections):
        if section.title.strip():
            return _clean(section.title), "section.title", index
    for section in document.sections:
        for paragraph in section.paragraphs:
            first = _first_line(paragraph.text)
            if first and len(first) <= 80:
                return _clean(first), "first_line", None
    return "未命名文档", "fallback", None


def _derive_block_title(block: _DocBlock) -> str:
    if block.items:
        candidate = _first_sentence(block.items[0].text) or _first_line(block.items[0].text)
        candidate = candidate.strip()
        if candidate:
            if len(candidate) > 60:
                candidate = candidate[:59] + "…"
            return candidate
    if block.tables:
        table_rows = block.tables[0][0]
        if table_rows:
            cells = [_clean(cell) for cell in table_rows[0][:2] if _clean(cell)]
            if cells:
                return " · ".join(cells)
    return "要点"


def _build_doc_blocks(
    document: DocumentContent,
    *,
    title_origin: str,
    title_section_index: int | None,
) -> list[_DocBlock]:
    blocks: list[_DocBlock] = []
    for section_index, section in enumerate(document.sections):
        title = _clean(section.title)
        if title:
            block = _DocBlock(
                source_title=title,
                display_title=title,
                is_title_section=(
                    title_origin == "section.title" and title_section_index == section_index
                ),
            )
            if block.is_title_section:
                block.display_title = "核心摘要"
            _append_unique(block.locators, [section.locator])
            for paragraph in section.paragraphs:
                text = _clean(paragraph.text)
                if text:
                    block.items.append(_DocItem(text=text, locator=paragraph.locator))
                    _append_unique(block.locators, [paragraph.locator])
            for table in section.tables:
                block.tables.append((table.rows, table.locator))
                _append_unique(block.locators, [table.locator])
            for image in section.images:
                block.images.append(_DocImage(locator=image.locator))
                _append_unique(block.locators, [image.locator])
            blocks.append(block)
            continue
        section_blocks: list[_DocBlock] = []
        current: _DocBlock | None = None
        for paragraph in section.paragraphs:
            text = _clean(paragraph.text)
            if not text:
                continue
            lines = [line.strip() for line in text.split("\n") if line.strip()]
            if not lines:
                continue
            for line in lines:
                if _looks_like_doc_heading(line):
                    if current is not None and (
                        current.source_title or current.items or current.locators
                    ):
                        section_blocks.append(current)
                        current = None
                    if current is None:
                        current = _DocBlock(source_title=line, display_title=line)
                    else:
                        current.source_title = line
                        current.display_title = line
                    _append_unique(current.locators, [section.locator, paragraph.locator])
                else:
                    if current is None:
                        current = _DocBlock(source_title="", display_title="")
                    _append_unique(current.locators, [section.locator, paragraph.locator])
                    current.items.append(_DocItem(text=line, locator=paragraph.locator))
        if current is not None and (
            current.source_title or current.items or current.locators
        ):
            section_blocks.append(current)
        if not section_blocks:
            section_blocks.append(_DocBlock(source_title="", display_title=""))
        for table in section.tables:
            section_blocks[-1].tables.append((table.rows, table.locator))
            _append_unique(section_blocks[-1].locators, [section.locator, table.locator])
        for image in section.images:
            section_blocks[-1].images.append(_DocImage(locator=image.locator))
            _append_unique(section_blocks[-1].locators, [section.locator, image.locator])
        for block in section_blocks:
            if not block.source_title:
                block.display_title = _derive_block_title(block)
                if (
                    block.display_title == "要点"
                    and not block.items
                    and not block.tables
                    and not block.images
                ):
                    continue
            blocks.append(block)
    for block in blocks:
        if not block.display_title:
            block.display_title = _derive_block_title(block)
        if block.display_title == "要点" and block.items and not block.source_title:
            title_line = _first_line(block.items[0].text)
            if title_line:
                block.display_title = title_line[:60]
    return blocks


def _document_meta_pairs(document: DocumentContent, *, subtitle: str) -> list[LabelValue]:
    pairs: list[LabelValue] = []
    for key, label in _DOC_META_FIELDS:
        raw = document.metadata.get(key)
        if not isinstance(raw, str):
            continue
        value = _clean(raw)
        if not value:
            continue
        if key == "subject" and subtitle and value == subtitle:
            continue
        pairs.append(LabelValue(label=label, value=value))
    return pairs


def outline_from_document(
    path: str | Path,
    *,
    title: str | None = None,
    author: str | None = None,
    max_items_per_page: int = DEFAULT_DOCUMENT_ITEMS_PER_PAGE,
) -> ContentOutlineResult:
    """把 md/txt/docx/pdf 文档离线映射为 STYLE-002 DeckOutline。

    - 解析经 ``io.ingest.ingest_document``（无 LLM、无网络、确定性）；
    - 结构：cover → agenda? → section/content/key-points → summary；
    - 保留正文文本/关键数字/引用/表格单元格/来源 locator（notes）；
    - 空文档、缺文件、损坏/不支持格式显式抛错，不产出假大纲。
    """
    if isinstance(max_items_per_page, bool) or not isinstance(max_items_per_page, int):
        raise ValueError("max_items_per_page 必须是整数")
    if max_items_per_page < 1 or max_items_per_page > 50:
        raise ValueError("max_items_per_page 必须在 1..50 之间")
    if author is not None and (not isinstance(author, str) or not author.strip()):
        raise ValueError("author 必须是非空字符串")
    if title is not None and (not isinstance(title, str) or not title.strip()):
        raise ValueError("title 必须是非空字符串")
    source = Path(path)
    if not source.exists():
        raise FileNotFoundError("源文档不存在")
    if not source.is_file():
        raise ValueError("源文档不是常规文件")
    try:
        file_size = source.stat().st_size
    except OSError:
        file_size = 0
    try:
        document = ingest_document(source)
    except FileNotFoundError as exc:
        if "pdftotext" in str(exc):
            raise FileNotFoundError(
                "PDF 解析依赖缺失（需要 pdftotext / poppler-utils）"
            ) from exc
        raise FileNotFoundError("源文档不存在") from exc
    except ValueError as exc:
        raise ValueError(f"文档无法解析：{_report_text(exc, 240)}") from exc
    except OSError as exc:
        raise ValueError(f"文档无法读取：{type(exc).__name__}") from exc

    report = _Report()
    for warning in document.warnings:
        report.warn(f"文档解析提示：{warning}")

    deck_title, title_origin, title_section_index = _resolve_document_title(document, title)
    if title_origin == "fallback":
        report.warn("未能从文档确定标题，以结构标题「未命名文档」占位")
    blocks = _build_doc_blocks(
        document,
        title_origin=title_origin,
        title_section_index=title_section_index,
    )
    content_blocks = [block for block in blocks if block.items or block.tables]
    total_images = sum(len(block.images) for block in blocks)
    if not content_blocks and total_images == 0:
        raise ValueError("文档为空或没有可映射的正文内容")

    metadata = document.metadata
    subtitle = ""
    subject_raw = metadata.get("subject")
    if isinstance(subject_raw, str) and subject_raw.strip():
        subtitle = _clean(subject_raw)
    meta_pairs = _document_meta_pairs(document, subtitle=subtitle)
    if author is not None:
        deck_author = author.strip()
    else:
        creator = metadata.get("creator")
        last_modified = metadata.get("last_modified_by")
        deck_author = ""
        if isinstance(creator, str) and creator.strip():
            deck_author = _clean(creator)
        elif isinstance(last_modified, str) and last_modified.strip():
            deck_author = _clean(last_modified)

    drafts: list[_PageDraft] = []
    cover_elements: tuple[SlideElement, ...] = ()
    if meta_pairs:
        cover_elements = (SlideElement(kind="kv", pairs=tuple(meta_pairs)),)
    cover_notes = (
        f"来源：{document.format} 文档（sha256:{document.sha256[:12]}）；"
        f"章节 {len(document.sections)} 个；规则抽取（离线确定性）"
    )
    drafts.append(
        _PageDraft(
            slide=SlideSpec(
                role="cover",
                title=deck_title,
                subtitle=subtitle,
                elements=cover_elements,
                notes=cover_notes,
            ),
            locators=[],
            targets=["cover"],
            origin="cover",
        )
    )
    content_titles: list[str] = []
    for block in content_blocks:
        if block.display_title and block.display_title not in content_titles:
            content_titles.append(block.display_title)
    if len(content_blocks) >= 2:
        agenda_items = tuple(content_titles) if content_titles else ("正文",)
        agenda_notes = "规则生成：目录（章节索引）；规则抽取（离线确定性）"
        drafts.append(
            _PageDraft(
                slide=SlideSpec(
                    role="agenda",
                    title="目录",
                    elements=(SlideElement(kind="bullets", items=agenda_items),),
                    notes=agenda_notes,
                ),
                locators=[],
                targets=["agenda"],
                origin="agenda",
            )
        )

    emit_sections = len(content_blocks) >= 2
    for block_index, block in enumerate(blocks, start=1):
        if not block.items and not block.tables:
            if not block.source_title:
                for image_index, image in enumerate(block.images, start=1):
                    report.add_unsupported(
                        slide=None,
                        element_id=f"image:{image.locator}:{image_index}",
                        source_kind="image",
                        reason="document_image_not_extracted",
                        detail="文档图片仅有元数据引用，未导出资产",
                    )
                continue
            if block.is_title_section:
                for image_index, image in enumerate(block.images, start=1):
                    report.add_unsupported(
                        slide=None,
                        element_id=f"image:{image.locator}:{image_index}",
                        source_kind="image",
                        reason="document_image_not_extracted",
                        detail="文档图片仅有元数据引用，未导出资产",
                    )
                continue
            page_index = len(drafts) + 1
            for image_index, image in enumerate(block.images, start=1):
                report.add_unsupported(
                    slide=page_index,
                    element_id=f"image:{image.locator}:{image_index}",
                    source_kind="image",
                    reason="document_image_not_extracted",
                    detail="文档图片仅有元数据引用，未导出资产",
                )
            drafts.append(
                _PageDraft(
                    slide=SlideSpec(
                        role="section",
                        title=block.display_title,
                        notes="来源：" + "；".join(block.locators),
                    ),
                    locators=list(block.locators),
                    targets=["section-divider"],
                    origin="section",
                )
            )
            continue
        if emit_sections and not block.is_title_section:
            section_notes = "来源：" + ("；".join(block.locators) or "文档")
            drafts.append(
                _PageDraft(
                    slide=SlideSpec(
                        role="section",
                        title=block.display_title,
                        notes=section_notes,
                    ),
                    locators=list(block.locators),
                    targets=["section-divider"],
                    origin="section",
                )
            )
        chunks: list[list[_DocItem]]
        if block.items:
            chunks = [
                block.items[i : i + max_items_per_page]
                for i in range(0, len(block.items), max_items_per_page)
            ]
        else:
            chunks = [[]]
        if len(chunks) > 1:
            report.warn(
                f"章节#{block_index}: 共 {len(block.items)} 条要点，"
                f"按每页最多 {max_items_per_page} 条顺序分页"
            )
        for chunk_index, chunk in enumerate(chunks):
            page_index = len(drafts) + 1
            elements: list[SlideElement] = []
            targets: list[str] = []
            if chunk:
                if len(block.items) == 1 and not block.tables and len(chunks) == 1:
                    element = SlideElement(kind="text", text=chunk[0].text)
                    elements.append(element)
                    targets.append("elements[0:text]")
                else:
                    element = SlideElement(
                        kind="bullets", items=tuple(item.text for item in chunk)
                    )
                    elements.append(element)
                    targets.append("elements[0:bullets]")
            is_last_chunk = chunk_index == len(chunks) - 1
            table_locators: list[str] = []
            if is_last_chunk:
                for table_index, (rows, locator) in enumerate(block.tables, start=1):
                    mapped_table = _map_table_rows(
                        rows,
                        slide_index=page_index,
                        element_id=f"table:{locator}:{table_index}",
                        report=report,
                    )
                    if mapped_table is not None:
                        elements.append(mapped_table)
                        targets.append(
                            f"elements[{len(elements) - 1}:{mapped_table.kind}]"
                        )
                        table_locators.append(locator)
            if not elements:
                for image_index, image in enumerate(block.images, start=1):
                    report.add_unsupported(
                        slide=None,
                        element_id=f"image:{image.locator}:{image_index}",
                        source_kind="image",
                        reason="document_image_not_extracted",
                        detail="文档图片仅有元数据引用，未导出资产",
                    )
                report.warn(f"章节#{block_index}: 无可映射元素，已跳过该页")
                continue
            locators: list[str] = []
            _append_unique(locators, [item.locator for item in chunk])
            _append_unique(locators, table_locators)
            if not locators:
                _append_unique(locators, block.locators)
            page_title = block.display_title
            if chunk_index > 0:
                page_title = f"{page_title}（续{_zh_number(chunk_index + 1)}）"
            page_notes = "来源：" + "；".join(locators) + "；规则抽取（离线确定性）"
            role = "content"
            if not table_locators and len(chunk) >= 3 and all(
                len(item.text) <= 80 and "\n" not in item.text for item in chunk
            ):
                role = "key-points"
            if chunk_index == 0:
                for image_index, image in enumerate(block.images, start=1):
                    report.add_unsupported(
                        slide=page_index,
                        element_id=f"image:{image.locator}:{image_index}",
                        source_kind="image",
                        reason="document_image_not_extracted",
                        detail="文档图片仅有元数据引用，未导出资产",
                    )
                    targets.append("unsupported")
            drafts.append(
                _PageDraft(
                    slide=SlideSpec(
                        role=role,
                        title=page_title,
                        elements=tuple(elements),
                        notes=page_notes,
                    ),
                    locators=locators,
                    targets=targets,
                    origin="content",
                )
            )

    if content_blocks:
        summary_title = "总结"
        for block in content_blocks:
            if block.source_title and _SUMMARY_TITLE_RE.search(block.source_title):
                summary_title = block.source_title
        summary_points: list[str] = []
        summary_locators: list[str] = []
        for block in content_blocks:
            candidate = ""
            if block.source_title and not block.is_title_section:
                candidate = block.source_title
            elif block.items:
                candidate = _first_sentence(block.items[0].text)
            elif block.tables:
                table_rows = block.tables[0][0]
                if table_rows:
                    cells = [_clean(cell) for cell in table_rows[0][:3] if _clean(cell)]
                    if cells:
                        candidate = " | ".join(cells)
            if not candidate and block.source_title:
                candidate = block.source_title
            candidate = candidate.strip()
            if candidate and candidate not in summary_points:
                summary_points.append(candidate)
            _append_unique(summary_locators, block.locators)
        if not summary_points:
            summary_points.append("正文要点")
            report.warn("总结页未找到可用要点，以结构文本占位")
        if len(summary_locators) > 20:
            extra = len(summary_locators) - 20
            summary_locators = [*summary_locators[:20], f"…等 {extra} 条"]
        summary_notes = (
            f"规则生成：汇总 {len(content_blocks)} 个内容主题；"
            f"来源：{'；'.join(summary_locators)}；规则抽取（离线确定性）"
        )
        drafts.append(
            _PageDraft(
                slide=SlideSpec(
                    role="summary",
                    title=summary_title,
                    elements=(SlideElement(kind="bullets", items=tuple(summary_points)),),
                    notes=summary_notes,
                ),
                locators=summary_locators,
                targets=["summary:generated"],
                origin="summary",
            )
        )
    else:
        report.warn("文档未包含可映射的文本或表格内容，仅生成封面与未支持元素报告")

    outline = DeckOutline(
        title=deck_title,
        subtitle=subtitle,
        author=deck_author,
        slides=tuple(draft.slide for draft in drafts),
    )
    paragraph_count = sum(len(section.paragraphs) for section in document.sections)
    table_count = sum(len(section.tables) for section in document.sections)
    image_count = sum(len(section.images) for section in document.sections)
    slide_map = [
        {
            "slide": slide_index,
            "origin": draft.origin,
            "target_role": draft.slide.role,
            "source_locators": [_report_text(locator, 120) for locator in draft.locators],
            "targets": [_report_text(target, 120) for target in draft.targets],
        }
        for slide_index, draft in enumerate(drafts, start=1)
    ]
    provenance = {
        "schema_version": CONTENT_OUTLINE_SCHEMA_VERSION,
        "generator": {
            "name": "pptforge.design.content_outline",
            "version": CONTENT_OUTLINE_ENGINE_VERSION,
            "mode": "deterministic_offline",
        },
        "source": {
            "format": document.format,
            "sha256": document.sha256,
            "bytes": file_size,
            "section_count": len(document.sections),
            "paragraph_count": paragraph_count,
            "table_count": table_count,
            "image_count": image_count,
        },
        "slide_map": slide_map,
        "media": report.media,
    }
    return ContentOutlineResult(
        outline=outline,
        provenance=provenance,
        warnings=tuple(report.warnings),
        unsupported=tuple(report.unsupported),
    )


__all__ = [
    "CONTENT_OUTLINE_ENGINE_VERSION",
    "CONTENT_OUTLINE_SCHEMA_VERSION",
    "ContentOutlineResult",
    "DEFAULT_ASSET_PREFIX",
    "DEFAULT_DOCUMENT_ITEMS_PER_PAGE",
    "UnsupportedElement",
    "outline_from_document",
    "outline_from_pptx",
]
