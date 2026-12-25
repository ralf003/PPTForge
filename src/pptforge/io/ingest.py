"""Deterministic, offline document ingestion for PPTForge (GEN-001 / REQ-B1).

Design notes:
- ``md``/``txt`` are parsed with the standard library; ``docx`` is read in-memory from
  zip + XML (nothing is extracted to disk); ``pdf`` invokes the installed
  ``pdftotext -layout`` binary and raises an explicit error when poppler-utils is missing.
- Extracted text is treated as untrusted input: control/bidi/zero-width characters are
  removed, per-block and per-document lengths are capped, and input/zip sizes and entry
  counts are bounded. No network access or filesystem writes are performed.
- Output dataclasses are JSON-serializable via ``to_dict`` / ``to_json`` and fully
  deterministic: stable ordering, no timestamps, no random values.
"""

from __future__ import annotations

import hashlib
import io
import json
import posixpath
import re
import subprocess
import threading
import xml.etree.ElementTree as ET
import xml.parsers.expat as expat
import zipfile
import zlib
from collections.abc import Iterator
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any, Literal

__all__ = [
    "DocumentContent",
    "DocumentFormat",
    "ImageRef",
    "MAX_DOCUMENT_CHARS",
    "MAX_DOCUMENT_TABLE_CELLS",
    "MAX_FILE_BYTES",
    "MAX_IMAGES",
    "MAX_PARAGRAPHS",
    "MAX_PDF_PAGES",
    "MAX_SECTIONS",
    "MAX_TABLE_CELLS",
    "MAX_TABLE_COLUMNS",
    "MAX_TABLE_ROWS",
    "MAX_TABLES",
    "MAX_TEXT_CHARS",
    "MAX_TEXT_LINES",
    "Paragraph",
    "Section",
    "Table",
    "ingest_document",
    "sanitize_text",
]

DocumentFormat = Literal["md", "txt", "docx", "pdf"]

MAX_FILE_BYTES = 20 * 1024 * 1024
MAX_TEXT_CHARS = 100_000
MAX_DOCUMENT_CHARS = 2_000_000
MAX_TABLE_ROWS = 2_000
MAX_TABLE_COLUMNS = 64
MAX_TABLE_CELLS = 20_000
MAX_DOCUMENT_TABLE_CELLS = 100_000
MAX_TABLES = 10_000
MAX_TEXT_LINES = 200_000
MAX_SECTIONS = 10_000
MAX_PARAGRAPHS = 100_000
MAX_IMAGES = 10_000
MAX_PDF_PAGES = 10_000
MAX_DOCX_ENTRIES = 512
MAX_DOCX_ENTRY_BYTES = 20 * 1024 * 1024
MAX_DOCX_XML_BYTES = 20 * 1024 * 1024
MAX_DOCX_UNCOMPRESSED_BYTES = 50 * 1024 * 1024
MAX_PDF_OUTPUT_BYTES = 20 * 1024 * 1024
MAX_PDF_STDERR_BYTES = 64 * 1024
PDF_TIMEOUT_SECONDS = 30.0
_PDF_READ_CHUNK_BYTES = 64 * 1024


@dataclass
class Paragraph:
    """A single body paragraph with a stable source locator."""

    text: str
    locator: str

    def to_dict(self) -> dict[str, Any]:
        return {"text": self.text, "locator": self.locator}


@dataclass
class Table:
    """A basic two-dimensional table with a stable source locator."""

    rows: list[list[str]]
    locator: str

    def to_dict(self) -> dict[str, Any]:
        return {
            "rows": [list(row) for row in self.rows],
            "locator": self.locator,
        }


@dataclass
class ImageRef:
    """Metadata for an image reference (never image bytes or extracted files)."""

    media_path: str
    content_type: str
    size_bytes: int | None
    locator: str
    relationship_id: str | None = None

    def to_dict(self) -> dict[str, Any]:
        return {
            "media_path": self.media_path,
            "content_type": self.content_type,
            "size_bytes": self.size_bytes,
            "locator": self.locator,
            "relationship_id": self.relationship_id,
        }


@dataclass
class Section:
    """A heading-delimited section (or a page for PDF input)."""

    title: str
    level: int
    locator: str
    paragraphs: list[Paragraph] = field(default_factory=list)
    tables: list[Table] = field(default_factory=list)
    images: list[ImageRef] = field(default_factory=list)

    def to_dict(self) -> dict[str, Any]:
        return {
            "title": self.title,
            "level": self.level,
            "locator": self.locator,
            "paragraphs": [paragraph.to_dict() for paragraph in self.paragraphs],
            "tables": [table.to_dict() for table in self.tables],
            "images": [image.to_dict() for image in self.images],
        }


@dataclass
class DocumentContent:
    """Structured, sanitized document material ready for outline/evidence planning."""

    format: DocumentFormat
    source_path: str
    sha256: str
    sections: list[Section]
    metadata: dict[str, Any] = field(default_factory=dict)
    warnings: list[str] = field(default_factory=list)

    def to_dict(self) -> dict[str, Any]:
        return {
            "format": self.format,
            "source_path": self.source_path,
            "sha256": self.sha256,
            "sections": [section.to_dict() for section in self.sections],
            "metadata": dict(self.metadata),
            "warnings": list(self.warnings),
        }

    def to_json(self, *, indent: int | None = None) -> str:
        return json.dumps(
            self.to_dict(),
            ensure_ascii=False,
            sort_keys=True,
            indent=indent,
        )


_CONTROL_CHARS_RE = re.compile(
    r"[\x00-\x08\x0b\x0c\x0e-\x1f\x7f-\x9f"
    r"\u200b-\u200f\u202a-\u202e\u2060-\u206f\ufeff]"
)


def _normalize_text(text: str) -> str:
    normalized = text.replace("\r\n", "\n").replace("\r", "\n")
    normalized = normalized.replace("\u2028", "\n").replace("\u2029", "\n")
    return _CONTROL_CHARS_RE.sub("", normalized)


def _has_unsafe_chars(text: str) -> bool:
    return bool(_CONTROL_CHARS_RE.search(text)) or "\u2028" in text or "\u2029" in text


def sanitize_text(text: str, *, max_chars: int | None = None) -> str:
    """Strip control/bidi/zero-width chars, normalize newlines, and cap length."""

    if not isinstance(text, str):
        raise TypeError("text 必须是 str")
    limit = MAX_TEXT_CHARS if max_chars is None else max_chars
    if limit < 0:
        raise ValueError("max_chars 必须 >= 0")
    normalized = _normalize_text(text)
    if len(normalized) > limit:
        return normalized[:limit]
    return normalized


def _clip(text: str, *, limit: int = 120) -> str:
    return sanitize_text(text, max_chars=limit)


class _TextCleaner:
    """Sanitizes extracted text while enforcing block and document budgets."""

    def __init__(
        self,
        warnings: list[str],
        *,
        max_block: int | None = None,
        max_total: int | None = None,
    ) -> None:
        self._warnings = warnings
        self._max_block = MAX_TEXT_CHARS if max_block is None else max_block
        self._max_total = MAX_DOCUMENT_CHARS if max_total is None else max_total
        self._remaining = self._max_total
        self._block_warned = False
        self._total_warned = False

    def clean(self, raw: str) -> str:
        normalized = _normalize_text(raw)
        if len(normalized) > self._max_block:
            if not self._block_warned:
                self._warnings.append(
                    f"文本块超过单块上限 {self._max_block} 字符，已截断"
                )
                self._block_warned = True
            normalized = normalized[: self._max_block]
        if len(normalized) > self._remaining:
            normalized = normalized[: self._remaining]
            if not self._total_warned:
                self._warnings.append(
                    f"文档文本总长度超过上限 {self._max_total} 字符，后续内容已截断"
                )
                self._total_warned = True
        self._remaining -= len(normalized)
        return normalized


class _SectionBuilder:
    """Builds sections/paragraphs/tables/images with shared sanitization."""

    def __init__(self, warnings: list[str]) -> None:
        self.cleaner = _TextCleaner(warnings)
        self.sections: list[Section] = []
        self._table_cells_used = 0
        self._table_count = 0
        self._paragraph_count = 0
        self._image_count = 0

    def _ensure_section(self, locator: str) -> Section:
        if not self.sections:
            self.sections.append(Section(title="", level=0, locator=locator))
        return self.sections[-1]

    def add_heading(self, title: str, level: int, locator: str) -> None:
        cleaned = self.cleaner.clean(title).strip()
        if not cleaned:
            return
        if len(self.sections) >= MAX_SECTIONS:
            raise ValueError(f"章节数超过上限 {MAX_SECTIONS}")
        self.sections.append(Section(title=cleaned, level=level, locator=locator))

    def add_paragraph(self, text: str, locator: str) -> None:
        cleaned = self.cleaner.clean(text).strip()
        if not cleaned:
            return
        if self._paragraph_count >= MAX_PARAGRAPHS:
            raise ValueError(f"段落数超过上限 {MAX_PARAGRAPHS}")
        section = self._ensure_section(locator)
        section.paragraphs.append(Paragraph(text=cleaned, locator=locator))
        self._paragraph_count += 1

    def add_table(self, rows: list[list[str]], locator: str) -> bool:
        if len(rows) > MAX_TABLE_ROWS:
            raise ValueError(f"表格行数超过上限 {MAX_TABLE_ROWS}")
        width = 0
        actual_cells = 0
        for row in rows:
            if len(row) > MAX_TABLE_COLUMNS:
                raise ValueError(f"表格列数超过上限 {MAX_TABLE_COLUMNS}")
            width = max(width, len(row))
            actual_cells += len(row)
        if not rows or width == 0:
            return False
        if actual_cells > MAX_TABLE_CELLS:
            raise ValueError(f"表格单元格数超过上限 {MAX_TABLE_CELLS}")
        padded_cells = len(rows) * width
        if padded_cells > MAX_TABLE_CELLS:
            raise ValueError(f"表格单元格数超过上限 {MAX_TABLE_CELLS}")
        if self._table_cells_used + padded_cells > MAX_DOCUMENT_TABLE_CELLS:
            raise ValueError(
                f"文档表格总单元格数超过上限 {MAX_DOCUMENT_TABLE_CELLS}"
            )
        cleaned_rows = [
            [self.cleaner.clean(cell).strip() for cell in row] for row in rows
        ]
        if not any(cell for row in cleaned_rows for cell in row):
            return False
        if self._table_count >= MAX_TABLES:
            raise ValueError(f"表格数超过上限 {MAX_TABLES}")
        normalized = [row + [""] * (width - len(row)) for row in cleaned_rows]
        section = self._ensure_section(locator)
        section.tables.append(Table(rows=normalized, locator=locator))
        self._table_cells_used += padded_cells
        self._table_count += 1
        return True

    def add_image(self, image: ImageRef) -> None:
        if self._image_count >= MAX_IMAGES:
            raise ValueError(f"图片引用数超过上限 {MAX_IMAGES}")
        section = self._ensure_section(image.locator)
        section.images.append(image)
        self._image_count += 1

    def add_page(self, blocks: list[str], locator: str) -> Section | None:
        if len(self.sections) >= MAX_SECTIONS:
            raise ValueError(f"章节数超过上限 {MAX_SECTIONS}")
        section = Section(title="", level=0, locator=locator)
        for block in blocks:
            text = self.cleaner.clean(block).strip()
            if not text:
                continue
            if self._paragraph_count >= MAX_PARAGRAPHS:
                raise ValueError(f"段落数超过上限 {MAX_PARAGRAPHS}")
            section.paragraphs.append(Paragraph(text=text, locator=locator))
            self._paragraph_count += 1
        if not section.paragraphs:
            return None
        self.sections.append(section)
        return section


_SUFFIX_FORMATS: dict[str, DocumentFormat] = {
    ".md": "md",
    ".markdown": "md",
    ".txt": "txt",
    ".docx": "docx",
    ".pdf": "pdf",
}


def _detect_format(path: Path) -> DocumentFormat:
    suffix = path.suffix.lower()
    fmt = _SUFFIX_FORMATS.get(suffix)
    if fmt is None:
        raise ValueError(f"不支持的文档格式: {suffix or '(无扩展名)'}")
    return fmt


def _read_source(path: Path) -> tuple[Path, bytes, str]:
    p = Path(path)
    if not p.exists():
        raise FileNotFoundError(f"文件不存在: {p}")
    if not p.is_file():
        raise ValueError(f"不是常规文件: {p}")
    size = p.stat().st_size
    if size == 0:
        raise ValueError(f"文件为空: {p}")
    if size > MAX_FILE_BYTES:
        raise ValueError(f"文件超过大小上限 {MAX_FILE_BYTES} 字节: {p}")
    try:
        raw = p.read_bytes()
    except OSError as exc:
        raise ValueError(f"无法读取文件: {p}: {exc}") from exc
    if not raw:
        raise ValueError(f"文件为空: {p}")
    if len(raw) > MAX_FILE_BYTES:
        raise ValueError(f"文件超过大小上限 {MAX_FILE_BYTES} 字节: {p}")
    return p, raw, hashlib.sha256(raw).hexdigest()


def ingest_document(path: str | Path) -> DocumentContent:
    """Ingest a single md/txt/docx/pdf document into deterministic content."""

    source_path = str(path)
    fmt = _detect_format(Path(path))
    _, raw, sha256 = _read_source(Path(path))
    warnings: list[str] = []
    if fmt == "md":
        sections, metadata = _parse_markdown(raw, warnings)
    elif fmt == "txt":
        sections, metadata = _parse_text(raw, warnings)
    elif fmt == "docx":
        sections, metadata = _parse_docx(raw, warnings)
    else:
        sections, metadata = _parse_pdf(raw, warnings)
    return DocumentContent(
        format=fmt,
        source_path=source_path,
        sha256=sha256,
        sections=sections,
        metadata=metadata,
        warnings=warnings,
    )


def _decode_text(raw: bytes, *, label: str) -> str:
    try:
        return raw.decode("utf-8-sig")
    except UnicodeDecodeError as exc:
        raise ValueError(f"{label} 不是有效的 UTF-8 文本") from exc


def _normalized_line_count(text: str) -> int:
    if not text:
        return 0
    return text.count("\n") + (0 if text.endswith("\n") else 1)


def _split_normalized_lines(text: str) -> list[str]:
    normalized = _normalize_text(text)
    if _normalized_line_count(normalized) > MAX_TEXT_LINES:
        raise ValueError(f"文本行数超过上限 {MAX_TEXT_LINES}")
    lines = normalized.split("\n")
    if lines and lines[-1] == "":
        lines.pop()
    return lines


_ATX_HEADING_RE = re.compile(r"^[ \t]{0,3}(#{1,6})[ \t]+(.*)$")
_FENCE_RE = re.compile(r"^[ \t]{0,3}(`{3,}|~{3,})")
_FENCE_CLOSE_RE = re.compile(r"^[ \t]{0,3}(`{3,}|~{3,})[ \t]*$")
_LIST_RE = re.compile(r"^[ \t]*(?:[-*+]|\d+[.)])[ \t]+(.*)$")
_BLOCKQUOTE_RE = re.compile(r"^[ \t]{0,3}>+[ \t]?(.*)$")
_HR_RE = re.compile(r"^[ \t]{0,3}(?:-{3,}|\*{3,}|_{3,})[ \t]*$")
_TABLE_SEP_CELL_RE = re.compile(r"^:?-{3,}:?$")


def _split_pipe_row(line: str) -> list[str] | None:
    stripped = line.strip()
    if "|" not in stripped:
        return None
    if stripped.count("|") > MAX_TABLE_COLUMNS + 1:
        return None
    if stripped.startswith("|"):
        stripped = stripped[1:]
    if stripped.endswith("|"):
        backslashes = 0
        index = len(stripped) - 2
        while index >= 0 and stripped[index] == "\\":
            backslashes += 1
            index -= 1
        if backslashes % 2 == 0:
            stripped = stripped[:-1]
    cells: list[str] = []
    buffer: list[str] = []
    escaped = False
    for char in stripped:
        if escaped:
            if char == "|":
                buffer.append("|")
            else:
                buffer.append("\\")
                buffer.append(char)
            escaped = False
        elif char == "\\":
            escaped = True
        elif char == "|":
            cells.append("".join(buffer).strip())
            buffer = []
        else:
            buffer.append(char)
    if escaped:
        buffer.append("\\")
    cells.append("".join(buffer).strip())
    return cells


def _parse_markdown(
    raw: bytes, warnings: list[str]
) -> tuple[list[Section], dict[str, Any]]:
    text = _decode_text(raw, label="Markdown 文件")
    lines = _split_normalized_lines(text)
    builder = _SectionBuilder(warnings)
    paragraph_lines: list[str] = []
    paragraph_start: int | None = None
    in_fence = False
    fence_char = ""
    fence_len = 0
    fence_start = 0
    fence_lines: list[str] = []
    heading_count = 0
    table_count = 0

    def flush_paragraph() -> None:
        nonlocal paragraph_lines, paragraph_start
        if paragraph_lines and paragraph_start is not None:
            builder.add_paragraph(
                "\n".join(paragraph_lines), f"line:{paragraph_start}"
            )
        paragraph_lines = []
        paragraph_start = None

    index = 0
    while index < len(lines):
        line = lines[index]
        lineno = index + 1
        if in_fence:
            close_match = _FENCE_CLOSE_RE.match(line)
            if (
                close_match
                and close_match.group(1)[0] == fence_char
                and len(close_match.group(1)) >= fence_len
            ):
                if fence_lines:
                    builder.add_paragraph(
                        "\n".join(fence_lines), f"line:{fence_start}"
                    )
                in_fence = False
                fence_lines = []
            else:
                fence_lines.append(line)
            index += 1
            continue
        fence_match = _FENCE_RE.match(line)
        if fence_match:
            flush_paragraph()
            in_fence = True
            fence_char = fence_match.group(1)[0]
            fence_len = len(fence_match.group(1))
            fence_start = lineno
            fence_lines = []
            index += 1
            continue
        if not line.strip():
            flush_paragraph()
            index += 1
            continue
        heading_match = _ATX_HEADING_RE.match(line)
        if heading_match:
            flush_paragraph()
            level = len(heading_match.group(1))
            title = re.sub(r"[ \t]+#+[ \t]*$", "", heading_match.group(2).strip())
            title = title.strip()
            if title:
                builder.add_heading(title, level, f"line:{lineno}")
                heading_count += 1
            index += 1
            continue
        if "|" in line and index + 1 < len(lines):
            header = _split_pipe_row(line)
            separator = _split_pipe_row(lines[index + 1])
            if (
                header is not None
                and separator is not None
                and header
                and len(separator) == len(header)
                and all(_TABLE_SEP_CELL_RE.match(cell) for cell in separator)
            ):
                if len(header) > MAX_TABLE_COLUMNS:
                    raise ValueError(
                        f"Markdown 表格列数超过上限 {MAX_TABLE_COLUMNS}"
                    )
                flush_paragraph()
                rows = [header]
                cell_count = len(header)
                next_index = index + 2
                while next_index < len(lines):
                    row_line = lines[next_index]
                    if not row_line.strip():
                        break
                    if _ATX_HEADING_RE.match(row_line) or _FENCE_RE.match(row_line):
                        break
                    if row_line.count("|") > MAX_TABLE_COLUMNS + 1:
                        raise ValueError(
                            f"Markdown 表格列数超过上限 {MAX_TABLE_COLUMNS}"
                        )
                    row = _split_pipe_row(row_line)
                    if row is None:
                        break
                    if len(row) > MAX_TABLE_COLUMNS:
                        raise ValueError(
                            f"Markdown 表格列数超过上限 {MAX_TABLE_COLUMNS}"
                        )
                    if len(rows) >= MAX_TABLE_ROWS:
                        raise ValueError(
                            f"Markdown 表格行数超过上限 {MAX_TABLE_ROWS}"
                        )
                    cell_count += len(row)
                    if cell_count > MAX_TABLE_CELLS:
                        raise ValueError(
                            f"Markdown 表格单元格数超过上限 {MAX_TABLE_CELLS}"
                        )
                    rows.append(row)
                    next_index += 1
                if builder.add_table(rows, f"line:{lineno}"):
                    table_count += 1
                index = next_index
                continue
        if _HR_RE.match(line):
            flush_paragraph()
            index += 1
            continue
        list_match = _LIST_RE.match(line)
        if list_match:
            flush_paragraph()
            item = list_match.group(1).strip()
            if item:
                builder.add_paragraph(item, f"line:{lineno}")
            index += 1
            continue
        blockquote_match = _BLOCKQUOTE_RE.match(line)
        content_line = (
            blockquote_match.group(1) if blockquote_match else line
        )
        if not content_line.strip():
            flush_paragraph()
            index += 1
            continue
        if paragraph_start is None:
            paragraph_start = lineno
        paragraph_lines.append(content_line.strip())
        index += 1

    if in_fence:
        warnings.append(f"Markdown 代码块未闭合（起始行 {fence_start}）")
        if fence_lines:
            builder.add_paragraph("\n".join(fence_lines), f"line:{fence_start}")
    else:
        flush_paragraph()

    if not builder.sections:
        raise ValueError("Markdown 文件为空或没有可提取文本")
    metadata = {
        "line_count": len(lines),
        "heading_count": heading_count,
        "table_count": table_count,
    }
    return builder.sections, metadata


def _parse_text(
    raw: bytes, warnings: list[str]
) -> tuple[list[Section], dict[str, Any]]:
    text = _decode_text(raw, label="文本文件")
    lines = _split_normalized_lines(text)
    builder = _SectionBuilder(warnings)
    block_lines: list[str] = []
    block_start: int | None = None

    def flush_block() -> None:
        nonlocal block_lines, block_start
        if block_lines and block_start is not None:
            builder.add_paragraph(
                "\n".join(block_lines), f"line:{block_start}"
            )
        block_lines = []
        block_start = None

    for lineno, line in enumerate(lines, 1):
        stripped = line.strip()
        if stripped:
            if block_start is None:
                block_start = lineno
            block_lines.append(stripped)
        else:
            flush_block()
    flush_block()
    if not builder.sections:
        raise ValueError("文本文件为空或没有可提取文本")
    metadata = {"line_count": len(lines)}
    return builder.sections, metadata


_W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
_A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"
_R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
_V_NS = "urn:schemas-microsoft-com:vml"
_REL_NS = "http://schemas.openxmlformats.org/package/2006/relationships"
_CP_NS = "http://schemas.openxmlformats.org/package/2006/metadata/core-properties"
_DC_NS = "http://purl.org/dc/elements/1.1/"
_DCTERMS_NS = "http://purl.org/dc/terms/"
_OLE_MAGIC = b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1"
_HEADING_STYLE_RE = re.compile(r"^(?:heading|标题)[ \t]*([1-6])$", re.IGNORECASE)
_IMAGE_CONTENT_TYPES = {
    "png": "image/png",
    "jpg": "image/jpeg",
    "jpeg": "image/jpeg",
    "gif": "image/gif",
    "bmp": "image/bmp",
    "tif": "image/tiff",
    "tiff": "image/tiff",
    "svg": "image/svg+xml",
    "webp": "image/webp",
    "emf": "image/x-emf",
    "wmf": "image/x-wmf",
}


def _qn(namespace: str, tag: str) -> str:
    return f"{{{namespace}}}{tag}"


def _parse_xml(data: bytes, *, label: str) -> ET.Element:
    guard = expat.ParserCreate()
    guard.SetParamEntityParsing(expat.XML_PARAM_ENTITY_PARSING_NEVER)

    def reject_declaration(*_args: object) -> None:
        raise ValueError(f"{label} 包含不允许的 XML DOCTYPE/ENTITY 声明")

    def reject_external_entity(*_args: object) -> int:
        raise ValueError(f"{label} 包含不允许的 XML DOCTYPE/ENTITY 声明")

    guard.StartDoctypeDeclHandler = reject_declaration
    guard.EntityDeclHandler = reject_declaration
    guard.UnparsedEntityDeclHandler = reject_declaration
    guard.NotationDeclHandler = reject_declaration
    guard.ExternalEntityRefHandler = reject_external_entity
    try:
        guard.Parse(data, True)
    except ValueError:
        raise
    except expat.ExpatError as exc:
        raise ValueError(f"{label} XML 解析失败: {exc}") from exc
    try:
        return ET.fromstring(data)
    except ET.ParseError as exc:
        raise ValueError(f"{label} XML 解析失败: {exc}") from exc


def _validate_zip(zf: zipfile.ZipFile) -> dict[str, zipfile.ZipInfo]:
    infos = zf.infolist()
    if len(infos) > MAX_DOCX_ENTRIES:
        raise ValueError(f"docx zip 条目数超过上限 {MAX_DOCX_ENTRIES}")
    members: dict[str, zipfile.ZipInfo] = {}
    total_uncompressed = 0
    for info in infos:
        name = info.filename
        if not name or "\x00" in name:
            raise ValueError("docx zip 包含非法条目名")
        if _has_unsafe_chars(name):
            raise ValueError(f"docx zip 条目名包含非法字符: {_clip(name)!r}")
        if name.startswith(("/", "\\")) or re.match(r"^[A-Za-z]:", name):
            raise ValueError(f"docx zip 包含绝对路径条目: {_clip(name)!r}")
        if "\\" in name:
            raise ValueError(f"docx zip 条目名包含非法分隔符: {_clip(name)!r}")
        if any(part == ".." for part in name.split("/")):
            raise ValueError(f"docx zip 包含路径穿越条目: {_clip(name)!r}")
        if name in members:
            raise ValueError(f"docx zip 包含重复条目: {_clip(name)!r}")
        if info.flag_bits & 0x1:
            raise ValueError("docx 已加密，无法解析")
        file_type = (info.external_attr >> 16) & 0o170000
        if file_type == 0o120000:
            raise ValueError(f"docx zip 包含符号链接条目: {_clip(name)!r}")
        if info.file_size > MAX_DOCX_ENTRY_BYTES:
            raise ValueError(
                f"docx 条目过大: {_clip(name)!r} ({info.file_size} 字节)"
            )
        total_uncompressed += info.file_size
        if total_uncompressed > MAX_DOCX_UNCOMPRESSED_BYTES:
            raise ValueError(
                f"docx 解压后总大小超过上限 {MAX_DOCX_UNCOMPRESSED_BYTES} 字节"
            )
        members[name] = info
    return members


def _read_member(
    zf: zipfile.ZipFile,
    members: dict[str, zipfile.ZipInfo],
    name: str,
    *,
    max_bytes: int,
) -> bytes | None:
    info = members.get(name)
    if info is None:
        return None
    if info.file_size > max_bytes:
        raise ValueError(f"docx 条目 {name} 超过解析上限 {max_bytes} 字节")
    try:
        with zf.open(info, "r") as handle:
            data = handle.read(max_bytes + 1)
    except (
        zipfile.BadZipFile,
        zlib.error,
        RuntimeError,
        OSError,
        EOFError,
        NotImplementedError,
    ) as exc:
        raise ValueError(f"docx 条目 {name} 无法读取（可能已损坏或加密）") from exc
    if len(data) > max_bytes:
        raise ValueError(f"docx 条目 {name} 解压后超过上限 {max_bytes} 字节")
    return data


def _iter_body_blocks(body: ET.Element) -> Iterator[tuple[str, ET.Element]]:
    container_tags = {
        _qn(_W_NS, "sdt"),
        _qn(_W_NS, "sdtContent"),
        _qn(_W_NS, "customXml"),
    }
    stack = list(reversed(list(body)))
    while stack:
        child = stack.pop()
        if child.tag == _qn(_W_NS, "p"):
            yield "p", child
        elif child.tag == _qn(_W_NS, "tbl"):
            yield "tbl", child
        elif child.tag in container_tags:
            stack.extend(reversed(list(child)))


def _paragraph_text(paragraph: ET.Element) -> str:
    parts: list[str] = []
    text_tag = _qn(_W_NS, "t")
    tab_tag = _qn(_W_NS, "tab")
    break_tags = {_qn(_W_NS, "br"), _qn(_W_NS, "cr")}
    skip_tags = {_qn(_W_NS, "pPr"), _qn(_W_NS, "p")}
    stack = list(reversed(list(paragraph)))
    while stack:
        element = stack.pop()
        tag = element.tag
        if tag in skip_tags:
            continue
        if tag == text_tag:
            if element.text:
                parts.append(element.text)
        elif tag == tab_tag:
            parts.append("\t")
        elif tag in break_tags:
            parts.append("\n")
        else:
            stack.extend(reversed(list(element)))
    return "".join(parts)


def _heading_level(
    paragraph: ET.Element, style_names: dict[str, str]
) -> int | None:
    properties = paragraph.find(_qn(_W_NS, "pPr"))
    if properties is None:
        return None
    style_el = properties.find(_qn(_W_NS, "pStyle"))
    if style_el is not None:
        value = style_el.get(_qn(_W_NS, "val"))
        if value:
            for candidate in (value, style_names.get(value, "")):
                match = _HEADING_STYLE_RE.match(candidate.strip())
                if match:
                    return int(match.group(1))
    outline = properties.find(_qn(_W_NS, "outlineLvl"))
    if outline is not None:
        raw_level = outline.get(_qn(_W_NS, "val"))
        if raw_level in {"0", "1", "2", "3", "4", "5"}:
            return int(raw_level) + 1
    return None


def _child_elements(element: ET.Element, tag_name: str) -> Iterator[ET.Element]:
    tag = _qn(_W_NS, tag_name)
    for child in element:
        if child.tag == tag:
            yield child


def _table_rows(table: ET.Element) -> list[list[str]]:
    rows: list[list[str]] = []
    cell_count = 0
    for row_el in _child_elements(table, "tr"):
        if len(rows) >= MAX_TABLE_ROWS:
            raise ValueError(f"表格行数超过上限 {MAX_TABLE_ROWS}")
        cells: list[str] = []
        for cell_el in _child_elements(row_el, "tc"):
            if len(cells) >= MAX_TABLE_COLUMNS:
                raise ValueError(f"表格列数超过上限 {MAX_TABLE_COLUMNS}")
            cell_count += 1
            if cell_count > MAX_TABLE_CELLS:
                raise ValueError(f"表格单元格数超过上限 {MAX_TABLE_CELLS}")
            cell_paragraphs: list[str] = []
            for paragraph_el in _child_elements(cell_el, "p"):
                cell_text = _paragraph_text(paragraph_el).strip()
                if cell_text:
                    cell_paragraphs.append(cell_text)
            cells.append("\n".join(cell_paragraphs))
        rows.append(cells)
    return rows


def _read_style_names(
    zf: zipfile.ZipFile, members: dict[str, zipfile.ZipInfo]
) -> dict[str, str]:
    data = _read_member(
        zf, members, "word/styles.xml", max_bytes=MAX_DOCX_XML_BYTES
    )
    if data is None:
        return {}
    root = _parse_xml(data, label="word/styles.xml")
    style_names: dict[str, str] = {}
    for style in root.findall(_qn(_W_NS, "style")):
        style_id = style.get(_qn(_W_NS, "styleId"))
        if not style_id:
            continue
        name_el = style.find(_qn(_W_NS, "name"))
        name = name_el.get(_qn(_W_NS, "val"), "") if name_el is not None else ""
        style_names[style_id] = name
    return style_names


def _read_relationships(
    zf: zipfile.ZipFile, members: dict[str, zipfile.ZipInfo]
) -> dict[str, tuple[str, str, str]]:
    data = _read_member(
        zf,
        members,
        "word/_rels/document.xml.rels",
        max_bytes=MAX_DOCX_XML_BYTES,
    )
    if data is None:
        return {}
    root = _parse_xml(data, label="word/_rels/document.xml.rels")
    relationships: dict[str, tuple[str, str, str]] = {}
    for rel in root.findall(_qn(_REL_NS, "Relationship")):
        rel_id = rel.get("Id")
        target = rel.get("Target")
        if not rel_id or not target:
            continue
        rel_type = rel.get("Type", "")
        target_mode = rel.get("TargetMode", "")
        relationships[rel_id] = (target, target_mode, rel_type)
    return relationships


def _resolve_media_target(target: str) -> str:
    if not target or "\x00" in target or "\\" in target:
        raise ValueError(f"docx 图片关系目标非法: {_clip(target)!r}")
    if _has_unsafe_chars(target):
        raise ValueError(
            f"docx 图片关系目标包含非法字符: {_clip(target)!r}"
        )
    if target.startswith("/"):
        resolved = posixpath.normpath(target.lstrip("/"))
    else:
        resolved = posixpath.normpath(posixpath.join("word", target))
    if (
        resolved in ("", ".", "..")
        or resolved.startswith("../")
        or resolved.startswith("/")
        or not resolved.startswith("word/")
    ):
        raise ValueError(f"docx 图片关系目标越界: {_clip(target)!r}")
    return resolved


def _guess_image_content_type(path: str) -> str:
    filename = posixpath.basename(path)
    if "." not in filename:
        return "application/octet-stream"
    extension = filename.rsplit(".", 1)[1].lower()
    return _IMAGE_CONTENT_TYPES.get(extension, "application/octet-stream")


def _collect_images(
    element: ET.Element,
    locator: str,
    relationships: dict[str, tuple[str, str, str]],
    members: dict[str, zipfile.ZipInfo],
    warnings: list[str],
) -> list[ImageRef]:
    relationship_ids: list[str] = []
    seen_rids: set[str] = set()
    for blip in element.iter(_qn(_A_NS, "blip")):
        rel_id = blip.get(_qn(_R_NS, "embed")) or blip.get(
            _qn(_R_NS, "link")
        )
        if rel_id and rel_id not in seen_rids:
            if len(relationship_ids) >= MAX_IMAGES:
                raise ValueError(f"图片引用数超过上限 {MAX_IMAGES}")
            seen_rids.add(rel_id)
            relationship_ids.append(rel_id)
    for imagedata in element.iter(_qn(_V_NS, "imagedata")):
        rel_id = imagedata.get(_qn(_R_NS, "id"))
        if rel_id and rel_id not in seen_rids:
            if len(relationship_ids) >= MAX_IMAGES:
                raise ValueError(f"图片引用数超过上限 {MAX_IMAGES}")
            seen_rids.add(rel_id)
            relationship_ids.append(rel_id)
    images: list[ImageRef] = []
    for rel_id in relationship_ids:
        relation = relationships.get(rel_id)
        if relation is None:
            warnings.append(
                f"{locator}: 图片关系 {_clip(rel_id, limit=64)} 未定义，已忽略"
            )
            continue
        target, target_mode, _rel_type = relation
        if target_mode.lower() == "external":
            warnings.append(
                f"{locator}: 忽略外部图片引用 {_clip(rel_id, limit=64)}（不联网）"
            )
            continue
        media_path = _resolve_media_target(target)
        info = members.get(media_path)
        if info is None:
            warnings.append(
                f"{locator}: 图片资源缺失 {_clip(media_path, limit=160)}"
            )
            size_bytes: int | None = None
        else:
            size_bytes = info.file_size
        images.append(
            ImageRef(
                media_path=media_path,
                content_type=_guess_image_content_type(media_path),
                size_bytes=size_bytes,
                locator=locator,
                relationship_id=_clip(rel_id, limit=128),
            )
        )
    return images


def _read_core_metadata(
    zf: zipfile.ZipFile, members: dict[str, zipfile.ZipInfo]
) -> dict[str, Any]:
    data = _read_member(
        zf, members, "docProps/core.xml", max_bytes=MAX_DOCX_XML_BYTES
    )
    if data is None:
        return {}
    root = _parse_xml(data, label="docProps/core.xml")
    fields = (
        ("title", _qn(_DC_NS, "title")),
        ("subject", _qn(_DC_NS, "subject")),
        ("creator", _qn(_DC_NS, "creator")),
        ("description", _qn(_DC_NS, "description")),
        ("last_modified_by", _qn(_CP_NS, "lastModifiedBy")),
        ("created", _qn(_DCTERMS_NS, "created")),
        ("modified", _qn(_DCTERMS_NS, "modified")),
    )
    metadata: dict[str, Any] = {}
    for key, tag in fields:
        element = root.find(tag)
        if element is not None and element.text:
            value = sanitize_text(element.text, max_chars=2000).strip()
            if value:
                metadata[key] = value
    return metadata


def _parse_docx(
    raw: bytes, warnings: list[str]
) -> tuple[list[Section], dict[str, Any]]:
    if raw.startswith(_OLE_MAGIC):
        raise ValueError("docx 文件已加密或不是有效的 OOXML 文档")
    if not raw.startswith(b"PK"):
        raise ValueError("不是有效的 docx 文件（缺少 zip 头）")
    try:
        archive = zipfile.ZipFile(io.BytesIO(raw), "r")
    except (zipfile.BadZipFile, OSError) as exc:
        raise ValueError("docx 文件损坏或不是有效的 zip 文档") from exc
    with archive:
        members = _validate_zip(archive)
        document_data = _read_member(
            archive,
            members,
            "word/document.xml",
            max_bytes=MAX_DOCX_XML_BYTES,
        )
        if document_data is None:
            raise ValueError("docx 缺少 word/document.xml")
        style_names = _read_style_names(archive, members)
        relationships = _read_relationships(archive, members)
        document_root = _parse_xml(
            document_data, label="word/document.xml"
        )
        if document_root.tag != _qn(_W_NS, "document"):
            raise ValueError("docx word/document.xml 根元素不是 w:document")
        body = document_root.find(_qn(_W_NS, "body"))
        if body is None:
            raise ValueError("docx word/document.xml 缺少 w:body")
        builder = _SectionBuilder(warnings)
        paragraph_index = 0
        table_index = 0
        for kind, block in _iter_body_blocks(body):
            if kind == "p":
                paragraph_index += 1
                locator = f"p:{paragraph_index}"
                text = _paragraph_text(block)
                level = _heading_level(block, style_names)
                if level is not None:
                    title = text.strip()
                    if title:
                        builder.add_heading(title, level, locator)
                elif text.strip():
                    builder.add_paragraph(text, locator)
                for image in _collect_images(
                    block, locator, relationships, members, warnings
                ):
                    builder.add_image(image)
            else:
                table_index += 1
                locator = f"table:{table_index}"
                builder.add_table(_table_rows(block), locator)
                for image in _collect_images(
                    block, locator, relationships, members, warnings
                ):
                    builder.add_image(image)
        if not builder.sections:
            raise ValueError("docx 未提取到可读文本")
        metadata = _read_core_metadata(archive, members)
        return builder.sections, metadata


def _run_pdftotext(raw: bytes) -> bytes:
    command = ["pdftotext", "-layout", "-", "-"]
    try:
        process = subprocess.Popen(
            command,
            stdin=subprocess.PIPE,
            stdout=subprocess.PIPE,
            stderr=subprocess.PIPE,
        )
    except FileNotFoundError as exc:
        raise FileNotFoundError(
            "未找到 pdftotext：PDF 解析需要 poppler-utils"
            "（如 Debian/Ubuntu: apt-get install poppler-utils）"
        ) from exc
    except OSError as exc:
        raise ValueError(f"无法执行 pdftotext: {exc}") from exc
    stdin = process.stdin
    stdout = process.stdout
    stderr = process.stderr
    if stdin is None or stdout is None or stderr is None:
        try:
            process.kill()
            process.wait(timeout=5.0)
        except (OSError, subprocess.TimeoutExpired):
            pass
        raise ValueError("无法建立 pdftotext 管道")

    stdout_chunks: list[bytes] = []
    stderr_chunks: list[bytes] = []
    overflow: list[str] = []
    lock = threading.Lock()

    def kill_process() -> None:
        try:
            process.kill()
        except OSError:
            pass

    def feed_stdin(stream: Any) -> None:
        try:
            stream.write(raw)
            stream.flush()
        except (BrokenPipeError, OSError, ValueError):
            pass
        finally:
            try:
                stream.close()
            except OSError:
                pass

    def read_stream(
        stream: Any, chunks: list[bytes], limit: int, name: str
    ) -> None:
        try:
            total = 0
            while True:
                chunk = stream.read(_PDF_READ_CHUNK_BYTES)
                if not chunk:
                    break
                total += len(chunk)
                if total > limit:
                    with lock:
                        overflow.append(name)
                    kill_process()
                    break
                chunks.append(chunk)
        except (OSError, ValueError):
            pass
        finally:
            try:
                stream.close()
            except OSError:
                pass

    threads = [
        threading.Thread(target=feed_stdin, args=(stdin,), daemon=True),
        threading.Thread(
            target=read_stream,
            args=(stdout, stdout_chunks, MAX_PDF_OUTPUT_BYTES, "stdout"),
            daemon=True,
        ),
        threading.Thread(
            target=read_stream,
            args=(stderr, stderr_chunks, MAX_PDF_STDERR_BYTES, "stderr"),
            daemon=True,
        ),
    ]
    for thread in threads:
        thread.start()
    timed_out = False
    try:
        process.wait(timeout=PDF_TIMEOUT_SECONDS)
    except subprocess.TimeoutExpired:
        timed_out = True
        kill_process()
        try:
            process.wait(timeout=5.0)
        except subprocess.TimeoutExpired:
            pass
    finally:
        if process.poll() is None:
            kill_process()
            try:
                process.wait(timeout=5.0)
            except subprocess.TimeoutExpired:
                pass
        for thread in threads:
            thread.join(timeout=5.0)
        for stream in (stdin, stdout, stderr):
            try:
                stream.close()
            except OSError:
                pass
    if timed_out:
        raise ValueError(
            f"pdftotext 解析超时（超过 {PDF_TIMEOUT_SECONDS:g} 秒）"
        )
    if overflow:
        if "stdout" in overflow:
            raise ValueError(
                f"pdftotext 输出超过上限 {MAX_PDF_OUTPUT_BYTES} 字节"
            )
        raise ValueError(
            f"pdftotext 错误输出超过上限 {MAX_PDF_STDERR_BYTES} 字节"
        )
    if process.returncode != 0:
        stderr_text = b"".join(stderr_chunks).decode(
            "utf-8", errors="replace"
        )
        stderr_text = sanitize_text(stderr_text, max_chars=500).strip()
        message = f"pdftotext 解析失败（返回码 {process.returncode}）"
        if stderr_text:
            message = f"{message}: {stderr_text}"
        raise ValueError(message)
    return b"".join(stdout_chunks)


def _parse_pdf(
    raw: bytes, warnings: list[str]
) -> tuple[list[Section], dict[str, Any]]:
    if b"%PDF-" not in raw[:1024]:
        raise ValueError("不是有效的 PDF 文件（缺少 %PDF- 头）")
    stdout_bytes = _run_pdftotext(raw)
    stdout_text = stdout_bytes.decode("utf-8", errors="replace")
    if _normalized_line_count(_normalize_text(stdout_text)) > MAX_TEXT_LINES:
        raise ValueError(f"文本行数超过上限 {MAX_TEXT_LINES}")
    raw_pages = stdout_text.split("\f")
    if raw_pages and not raw_pages[-1].strip():
        raw_pages.pop()
    if len(raw_pages) > MAX_PDF_PAGES:
        raise ValueError(f"PDF 页数超过上限 {MAX_PDF_PAGES}")
    if not raw_pages:
        raise ValueError("PDF 未提取到文本（可能为空文档或扫描件）")
    builder = _SectionBuilder(warnings)
    for page_number, page_raw in enumerate(raw_pages, 1):
        page_text = _normalize_text(page_raw)
        if not page_text.strip():
            warnings.append(f"PDF 第 {page_number} 页无可提取文本")
            continue
        locator = f"page:{page_number}"
        blocks = re.split(r"\n[ \t]*\n+", page_text)
        section = builder.add_page(blocks, locator)
        if section is None:
            warnings.append(f"PDF 第 {page_number} 页无可提取文本")
    if not builder.sections:
        raise ValueError("PDF 未提取到文本（可能为空文档或扫描件）")
    metadata = {"page_count": len(raw_pages)}
    return builder.sections, metadata
