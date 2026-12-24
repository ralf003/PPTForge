"""GEN-001 document ingestion tests (REQ-B1)."""

from __future__ import annotations

import hashlib
import json
import shutil
import struct
import subprocess
import zipfile
from pathlib import Path

import pytest

import pptforge.io.ingest as ingest_module
from pptforge.io import (
    DocumentContent,
    ImageRef,
    Paragraph,
    Section,
    Table,
    ingest_document,
    sanitize_text,
)

W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"


def _sha(data: bytes) -> str:
    return hashlib.sha256(data).hexdigest()


def _wrap_document(body: str) -> str:
    return (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        f'<w:document xmlns:w="{W_NS}" xmlns:r="{R_NS}" xmlns:a="{A_NS}">'
        f"<w:body>{body}<w:sectPr/></w:body>"
        "</w:document>"
    )


def _styles_xml(*styles: tuple[str, str]) -> str:
    items = "".join(
        f'<w:style w:type="paragraph" w:styleId="{style_id}">'
        f'<w:name w:val="{name}"/></w:style>'
        for style_id, name in styles
    )
    return (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        f'<w:styles xmlns:w="{W_NS}">{items}</w:styles>'
    )


def _relationships_xml(
    *entries: tuple[str, str, str | None],
) -> str:
    parts = []
    for rel_id, target, mode in entries:
        mode_attr = f' TargetMode="{mode}"' if mode else ""
        parts.append(
            f'<Relationship Id="{rel_id}" '
            'Type="http://schemas.openxmlformats.org/officeDocument/2006/'
            f'relationships/image" Target="{target}"{mode_attr}/>'
        )
    return (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/'
        '2006/relationships">'
        + "".join(parts)
        + "</Relationships>"
    )


def _core_xml(title: str, creator: str) -> str:
    return (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<cp:coreProperties '
        'xmlns:cp="http://schemas.openxmlformats.org/package/2006/'
        'metadata/core-properties" '
        'xmlns:dc="http://purl.org/dc/elements/1.1/">'
        f"<dc:title>{title}</dc:title>"
        f"<dc:creator>{creator}</dc:creator>"
        "</cp:coreProperties>"
    )


def _write_docx(
    path: Path,
    body: str,
    *,
    styles: str | None = None,
    relationships: str | None = None,
    media: dict[str, bytes] | None = None,
    core: str | None = None,
    extra: dict[str, bytes | str] | None = None,
    document_xml: str | bytes | None = None,
) -> Path:
    entries: dict[str, bytes | str] = {
        "word/document.xml": (
            document_xml if document_xml is not None else _wrap_document(body)
        )
    }
    if styles is not None:
        entries["word/styles.xml"] = styles
    if relationships is not None:
        entries["word/_rels/document.xml.rels"] = relationships
    for media_name, media_data in (media or {}).items():
        entries[media_name] = media_data
    if core is not None:
        entries["docProps/core.xml"] = core
    for extra_name, extra_data in (extra or {}).items():
        entries[extra_name] = extra_data
    with zipfile.ZipFile(path, "w", compression=zipfile.ZIP_DEFLATED) as archive:
        for entry_name, entry_data in entries.items():
            if isinstance(entry_data, str):
                payload = entry_data.encode("utf-8")
            else:
                payload = entry_data
            archive.writestr(entry_name, payload)
    return path


def _mark_zip_encrypted(path: Path) -> None:
    data = bytearray(path.read_bytes())
    for signature, flag_offset in ((b"PK\x03\x04", 6), (b"PK\x01\x02", 8)):
        index = 0
        while True:
            found = data.find(signature, index)
            if found < 0:
                break
            flags = struct.unpack_from("<H", data, found + flag_offset)[0] | 1
            struct.pack_into("<H", data, found + flag_offset, flags)
            index = found + 4
    path.write_bytes(bytes(data))


class _FakeStream:
    def __init__(self, data: bytes = b"") -> None:
        self._data = bytearray(data)
        self._position = 0
        self.written = bytearray()
        self.closed = False

    def read(self, size: int = -1) -> bytes:
        if size < 0:
            chunk = bytes(self._data[self._position :])
            self._position = len(self._data)
            return chunk
        chunk = bytes(self._data[self._position : self._position + size])
        self._position += len(chunk)
        return chunk

    def write(self, data: bytes) -> int:
        if self.closed:
            raise ValueError("stream closed")
        self.written.extend(data)
        return len(data)

    def flush(self) -> None:
        pass

    def close(self) -> None:
        self.closed = True


class _FakeProcess:
    def __init__(
        self,
        command: list[str],
        *,
        stdout: bytes = b"",
        stderr: bytes = b"",
        returncode: int = 0,
        timeout_on_first_wait: bool = False,
    ) -> None:
        self.command = command
        self.stdin = _FakeStream()
        self.stdout = _FakeStream(stdout)
        self.stderr = _FakeStream(stderr)
        self.returncode: int | None = None
        self._target_returncode = returncode
        self._timeout_on_first_wait = timeout_on_first_wait
        self._wait_count = 0
        self.wait_timeouts: list[float | None] = []
        self.killed = False

    def wait(self, timeout: float | None = None) -> int:
        self._wait_count += 1
        self.wait_timeouts.append(timeout)
        if self._timeout_on_first_wait and self._wait_count == 1:
            raise subprocess.TimeoutExpired(self.command, timeout)
        if self.killed:
            self.returncode = -9
        else:
            self.returncode = self._target_returncode
        return self.returncode

    def poll(self) -> int | None:
        return self.returncode

    def kill(self) -> None:
        self.killed = True


def test_ingest_markdown_sections_paragraphs_tables_and_locators(
    tmp_path: Path,
) -> None:
    markdown = (
        "# 标题一\n"
        "\n"
        "第一段第一行\n"
        "第一段第二行\n"
        "\n"
        "## 子标题\n"
        "\n"
        "- 列表项 A\n"
        "- 列表项 B\n"
        "\n"
        "| 名称 | 数值 |\n"
        "| --- | ---: |\n"
        "| Alpha | 42 |\n"
        "| A \\| B | 7 |\n"
        "\n"
        "### 代码\n"
        "\n"
        "```python\n"
        "# 不是标题\n"
        "print('hi')\n"
        "```\n"
    )
    path = tmp_path / "material.md"
    path.write_text(markdown, encoding="utf-8")
    raw = path.read_bytes()

    content = ingest_document(path)
    assert isinstance(content, DocumentContent)
    assert content.format == "md"
    assert content.source_path == str(path)
    assert content.sha256 == _sha(raw)
    assert content.metadata == {
        "line_count": 21,
        "heading_count": 3,
        "table_count": 1,
    }
    assert content.warnings == []
    assert [section.title for section in content.sections] == [
        "标题一",
        "子标题",
        "代码",
    ]
    assert [section.level for section in content.sections] == [1, 2, 3]
    assert content.sections[0].locator == "line:1"
    assert content.sections[0].paragraphs == [
        Paragraph(text="第一段第一行\n第一段第二行", locator="line:3")
    ]
    sub_section = content.sections[1]
    assert sub_section.locator == "line:6"
    assert [paragraph.text for paragraph in sub_section.paragraphs] == [
        "列表项 A",
        "列表项 B",
    ]
    assert sub_section.tables == [
        Table(
            rows=[["名称", "数值"], ["Alpha", "42"], ["A | B", "7"]],
            locator="line:11",
        )
    ]
    code_section = content.sections[2]
    assert code_section.locator == "line:16"
    assert [paragraph.text for paragraph in code_section.paragraphs] == [
        "# 不是标题\nprint('hi')"
    ]
    assert code_section.paragraphs[0].locator == "line:18"
    assert all(not section.images for section in content.sections)

    second = ingest_document(path)
    assert second.to_dict() == content.to_dict()
    assert second.to_json() == content.to_json()
    payload = json.loads(content.to_json())
    assert payload == content.to_dict()
    assert json.loads(json.dumps(content.to_dict(), ensure_ascii=False)) == (
        content.to_dict()
    )
    assert path.read_bytes() == raw


def test_ingest_markdown_preamble_lists_quotes_and_unclosed_fence(
    tmp_path: Path,
) -> None:
    markdown = (
        "前言第一行\n"
        "前言第二行\n"
        "\n"
        "# 第一章\n"
        "\n"
        "1. 第一项\n"
        "2. 第二项\n"
        "\n"
        "> 引用内容\n"
        "\n"
        "```\n"
        "代码行\n"
    )
    path = tmp_path / "pre.md"
    path.write_text(markdown, encoding="utf-8")

    content = ingest_document(path)
    first, second = content.sections
    assert first.title == ""
    assert first.level == 0
    assert first.locator == "line:1"
    assert [paragraph.text for paragraph in first.paragraphs] == [
        "前言第一行\n前言第二行"
    ]
    assert second.title == "第一章"
    assert second.level == 1
    assert second.locator == "line:4"
    assert [paragraph.text for paragraph in second.paragraphs] == [
        "第一项",
        "第二项",
        "引用内容",
        "代码行",
    ]
    assert any("未闭合" in warning for warning in content.warnings)


def test_ingest_txt_sanitizes_and_tracks_paragraph_locators(
    tmp_path: Path,
) -> None:
    raw_text = (
        "\ufeff第一段\x00内容\x07\r\n"
        "第二行\x07红\u200b色\u202e\r\n"
        "\r\n"
        "\r\n"
        "第二段\r\n"
        "结尾\r\n"
    )
    path = tmp_path / "notes.txt"
    raw = raw_text.encode("utf-8")
    path.write_bytes(raw)

    content = ingest_document(path)
    assert content.format == "txt"
    assert content.sha256 == _sha(raw)
    assert content.metadata == {"line_count": 6}
    assert content.warnings == []
    section = content.sections[0]
    assert section.title == ""
    assert section.level == 0
    assert section.locator == "line:1"
    assert section.paragraphs == [
        Paragraph(text="第一段内容\n第二行红色", locator="line:1"),
        Paragraph(text="第二段\n结尾", locator="line:5"),
    ]

    assert sanitize_text("a\x00b\x07c\u200bd\u202ee\r\nf") == "abcde\nf"
    assert sanitize_text("abcdef", max_chars=3) == "abc"
    with pytest.raises(TypeError):
        sanitize_text(123)  # type: ignore[arg-type]
    with pytest.raises(ValueError):
        sanitize_text("abc", max_chars=-1)


def test_text_limits_truncate_with_warnings(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    monkeypatch.setattr(ingest_module, "MAX_TEXT_CHARS", 12)
    monkeypatch.setattr(ingest_module, "MAX_DOCUMENT_CHARS", 20)
    path = tmp_path / "long.txt"
    path.write_text("A" * 20 + "\n\n" + "B" * 20 + "\n", encoding="utf-8")

    content = ingest_document(path)
    paragraphs = content.sections[0].paragraphs
    assert [paragraph.text for paragraph in paragraphs] == ["A" * 12, "B" * 8]
    assert any("单块上限" in warning for warning in content.warnings)
    assert any("总长度" in warning for warning in content.warnings)
    assert content.to_dict() == ingest_document(path).to_dict()
    with monkeypatch.context() as patch:
        patch.setattr(ingest_module, "MAX_TEXT_LINES", 2)
        lines_path = tmp_path / "many_lines.txt"
        lines_path.write_text("a\nb\nc\n", encoding="utf-8")
        with pytest.raises(ValueError, match="行数超过上限"):
            ingest_document(lines_path)


def test_input_validation_errors(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    with pytest.raises(FileNotFoundError):
        ingest_document(tmp_path / "missing.md")

    unsupported = tmp_path / "data.xyz"
    unsupported.write_text("content", encoding="utf-8")
    with pytest.raises(ValueError, match="不支持的文档格式"):
        ingest_document(unsupported)

    directory = tmp_path / "dir.md"
    directory.mkdir()
    with pytest.raises(ValueError, match="不是常规文件"):
        ingest_document(directory)

    empty = tmp_path / "empty.md"
    empty.write_bytes(b"")
    with pytest.raises(ValueError, match="文件为空"):
        ingest_document(empty)

    blank_txt = tmp_path / "blank.txt"
    blank_txt.write_text(" \n\t\n", encoding="utf-8")
    with pytest.raises(ValueError, match="没有可提取文本"):
        ingest_document(blank_txt)

    blank_md = tmp_path / "blank.md"
    blank_md.write_text(" \n\n", encoding="utf-8")
    with pytest.raises(ValueError, match="没有可提取文本"):
        ingest_document(blank_md)

    invalid_utf8 = tmp_path / "invalid.txt"
    invalid_utf8.write_bytes(b"\xff\xfe\x00")
    with pytest.raises(ValueError, match="UTF-8"):
        ingest_document(invalid_utf8)

    with monkeypatch.context() as patch:
        patch.setattr(ingest_module, "MAX_FILE_BYTES", 16)
        oversized = tmp_path / "big.txt"
        oversized.write_bytes(b"x" * 17)
        with pytest.raises(ValueError, match="大小上限"):
            ingest_document(oversized)


def test_ingest_docx_sections_tables_images_and_metadata(tmp_path: Path) -> None:
    body = (
        "<w:p><w:r><w:t>前言</w:t></w:r></w:p>"
        '<w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr>'
        "<w:r><w:t>第一章</w:t></w:r></w:p>"
        "<w:p><w:r><w:t>正文</w:t></w:r><w:r><w:t>第一段</w:t></w:r>"
        "<w:r><w:tab/><w:t>A</w:t><w:br/><w:t>B</w:t></w:r></w:p>"
        '<w:p><w:r><w:drawing><a:blip r:embed="rIdImg"/></w:drawing>'
        "</w:r></w:p>"
        '<w:p><w:pPr><w:pStyle w:val="MyHeading2"/></w:pPr>'
        "<w:r><w:t>第二章</w:t></w:r></w:p>"
        "<w:tbl>"
        "<w:tr><w:tc><w:p><w:r><w:t>名称</w:t></w:r></w:p></w:tc>"
        "<w:tc><w:p><w:r><w:t>数值</w:t></w:r></w:p></w:tc></w:tr>"
        "<w:tr><w:tc><w:p><w:r><w:t>Alpha</w:t></w:r></w:p>"
        "<w:p><w:r><w:t>补充</w:t></w:r></w:p></w:tc>"
        "<w:tc><w:p><w:r><w:t>42</w:t></w:r></w:p></w:tc></w:tr>"
        "</w:tbl>"
        "<w:p><w:r><w:t>结尾段落</w:t></w:r></w:p>"
    )
    png = b"\x89PNG\r\n\x1a\nfake"
    path = _write_docx(
        tmp_path / "sample.docx",
        body,
        styles=_styles_xml(("MyHeading2", "Heading 2")),
        relationships=_relationships_xml(("rIdImg", "media/image1.png", None)),
        media={"word/media/image1.png": png},
        core=_core_xml("测试文档", "Test Author"),
    )
    raw = path.read_bytes()
    before = sorted(item.name for item in tmp_path.iterdir())

    content = ingest_document(path)
    assert isinstance(content, DocumentContent)
    assert content.format == "docx"
    assert content.source_path == str(path)
    assert content.sha256 == _sha(raw)
    assert content.metadata == {"title": "测试文档", "creator": "Test Author"}
    assert content.warnings == []
    assert [section.title for section in content.sections] == [
        "",
        "第一章",
        "第二章",
    ]
    assert [section.level for section in content.sections] == [0, 1, 2]
    assert [section.locator for section in content.sections] == [
        "p:1",
        "p:2",
        "p:5",
    ]

    preamble, chapter_one, chapter_two = content.sections
    assert preamble.paragraphs == [Paragraph(text="前言", locator="p:1")]
    assert preamble.tables == []
    assert preamble.images == []
    assert chapter_one.paragraphs == [
        Paragraph(text="正文第一段\tA\nB", locator="p:3")
    ]
    assert chapter_one.tables == []
    assert chapter_one.images == [
        ImageRef(
            media_path="word/media/image1.png",
            content_type="image/png",
            size_bytes=len(png),
            locator="p:4",
            relationship_id="rIdImg",
        )
    ]
    assert chapter_two.paragraphs == [
        Paragraph(text="结尾段落", locator="p:6")
    ]
    assert chapter_two.tables == [
        Table(
            rows=[["名称", "数值"], ["Alpha\n补充", "42"]],
            locator="table:1",
        )
    ]
    assert chapter_two.images == []

    after = sorted(item.name for item in tmp_path.iterdir())
    assert after == before
    assert path.read_bytes() == raw
    second = ingest_document(path)
    assert second.to_dict() == content.to_dict()
    assert json.loads(content.to_json()) == content.to_dict()


def test_docx_image_warnings_missing_media_and_traversal(
    tmp_path: Path,
) -> None:
    body = (
        '<w:p><w:r><w:drawing><a:blip r:embed="rIdExternal"/></w:drawing>'
        "</w:r></w:p>"
        '<w:p><w:r><w:drawing><a:blip r:embed="rIdMissing"/></w:drawing>'
        "</w:r></w:p>"
        '<w:p><w:r><w:drawing><a:blip r:embed="rIdUndefined"/></w:drawing>'
        "</w:r></w:p>"
    )
    relationships = _relationships_xml(
        ("rIdExternal", "https://example.invalid/image.png", "External"),
        ("rIdMissing", "media/missing.png", None),
    )
    path = _write_docx(
        tmp_path / "images.docx", body, relationships=relationships
    )

    content = ingest_document(path)
    images = content.sections[0].images
    assert images == [
        ImageRef(
            media_path="word/media/missing.png",
            content_type="image/png",
            size_bytes=None,
            locator="p:2",
            relationship_id="rIdMissing",
        )
    ]
    warnings = "\n".join(content.warnings)
    assert "外部图片引用" in warnings
    assert "不联网" in warnings
    assert "图片资源缺失" in warnings
    assert "未定义" in warnings

    bad_body = (
        "<w:p><w:r><w:drawing>"
        '<a:blip r:embed="rIdBad"/></w:drawing></w:r></w:p>'
    )
    bad_path = _write_docx(
        tmp_path / "bad_rel.docx",
        bad_body,
        relationships=_relationships_xml(("rIdBad", "../../evil.png", None)),
    )
    with pytest.raises(ValueError, match="越界"):
        ingest_document(bad_path)

    bidi_path = _write_docx(
        tmp_path / "bidi_rel.docx",
        bad_body.replace("rIdBad", "rIdBidi"),
        relationships=_relationships_xml(
            ("rIdBidi", "media/bad\u202ename.png", None)
        ),
    )
    with pytest.raises(ValueError, match="非法字符"):
        ingest_document(bidi_path)

    work = tmp_path / "work"
    work.mkdir()
    traversal_path = _write_docx(
        work / "traversal.docx",
        "<w:p><w:r><w:t>ok</w:t></w:r></w:p>",
        extra={"../escaped.txt": b"evil"},
    )
    with pytest.raises(ValueError, match="路径穿越"):
        ingest_document(traversal_path)
    control_entry = _write_docx(
        work / "control_name.docx",
        "<w:p><w:r><w:t>ok</w:t></w:r></w:p>",
        extra={"word/media/bad\u202eimage.png": b"x"},
    )
    with pytest.raises(ValueError, match="非法字符"):
        ingest_document(control_entry)
    assert not (tmp_path / "escaped.txt").exists()
    assert sorted(item.name for item in work.iterdir()) == [
        "control_name.docx",
        "traversal.docx",
    ]


def test_docx_corrupt_non_zip_encrypted_and_xml_entities(
    tmp_path: Path,
) -> None:
    not_docx = tmp_path / "not.docx"
    not_docx.write_bytes(b"not a zip")
    with pytest.raises(ValueError, match="不是有效的 docx"):
        ingest_document(not_docx)

    corrupt = tmp_path / "corrupt.docx"
    corrupt.write_bytes(b"PK\x03\x04broken")
    with pytest.raises(ValueError, match="损坏"):
        ingest_document(corrupt)

    ole_encrypted = tmp_path / "ole.docx"
    ole_encrypted.write_bytes(bytes.fromhex("d0cf11e0a1b11ae1") + b"\x00" * 32)
    with pytest.raises(ValueError, match="已加密"):
        ingest_document(ole_encrypted)

    zip_encrypted = _write_docx(
        tmp_path / "zip_encrypted.docx",
        "<w:p><w:r><w:t>secret</w:t></w:r></w:p>",
    )
    _mark_zip_encrypted(zip_encrypted)
    with pytest.raises(ValueError, match="已加密"):
        ingest_document(zip_encrypted)

    missing_document = tmp_path / "missing_document.docx"
    with zipfile.ZipFile(missing_document, "w") as archive:
        archive.writestr("word/styles.xml", "<w:styles/>")
    with pytest.raises(ValueError, match="缺少 word/document.xml"):
        ingest_document(missing_document)

    xxe_xml = (
        '<?xml version="1.0"?>'
        '<!DOCTYPE foo [<!ENTITY xxe SYSTEM "file:///etc/passwd">]>'
        f'<w:document xmlns:w="{W_NS}"><w:body><w:p><w:r>'
        "<w:t>&xxe;</w:t></w:r></w:p></w:body></w:document>"
    )
    xxe_path = _write_docx(
        tmp_path / "xxe.docx", "", document_xml=xxe_xml
    )
    with pytest.raises(ValueError, match="DOCTYPE"):
        ingest_document(xxe_path)

    xxe_utf16_xml = (
        '<?xml version="1.0" encoding="UTF-16"?>'
        '<!DOCTYPE foo [<!ENTITY xxe SYSTEM "file:///etc/passwd">]>'
        f'<w:document xmlns:w="{W_NS}"><w:body><w:p><w:r>'
        "<w:t>&xxe;</w:t></w:r></w:p></w:body></w:document>"
    ).encode("utf-16")
    xxe_utf16_path = _write_docx(
        tmp_path / "xxe_utf16.docx", "", document_xml=xxe_utf16_xml
    )
    with pytest.raises(ValueError, match="DOCTYPE"):
        ingest_document(xxe_utf16_path)

    benign_xml = (
        '<?xml version="1.0" encoding="UTF-8"?>'
        f'<w:document xmlns:w="{W_NS}"><w:body><w:p><w:r>'
        "<w:t><![CDATA[<!DOCTYPE literal>]]></w:t>"
        "</w:r></w:p></w:body></w:document>"
    )
    benign_path = _write_docx(
        tmp_path / "benign_cdata.docx", "", document_xml=benign_xml
    )
    benign_content = ingest_document(benign_path)
    assert benign_content.sections[0].paragraphs[0].text == "<!DOCTYPE literal>"


def test_markdown_empty_table_not_counted_in_metadata(tmp_path: Path) -> None:
    path = tmp_path / "empty_table.md"
    path.write_text(
        "# 标题\n\n|  |  |\n| --- | --- |\n|  |  |\n", encoding="utf-8"
    )
    content = ingest_document(path)
    assert content.metadata["table_count"] == 0
    assert all(not section.tables for section in content.sections)


def test_docx_tab_stops_and_nested_text_are_not_merged(
    tmp_path: Path,
) -> None:
    body = (
        '<w:p><w:pPr><w:tabs><w:tab w:val="left" w:pos="720"/></w:tabs>'
        "</w:pPr><w:r><w:t>带制表位</w:t><w:tab/><w:t>后</w:t></w:r></w:p>"
        "<w:p><w:r><w:t>宿主</w:t></w:r>"
        "<w:r><w:drawing><w:txbxContent><w:p><w:r><w:t>文本框内容</w:t>"
        "</w:r></w:p></w:txbxContent></w:drawing></w:r></w:p>"
    )
    path = _write_docx(tmp_path / "tabs.docx", body)
    content = ingest_document(path)
    assert [paragraph.text for paragraph in content.sections[0].paragraphs] == [
        "带制表位\t后",
        "宿主",
    ]


def test_docx_invalid_outline_level_is_ignored(tmp_path: Path) -> None:
    body = (
        '<w:p><w:pPr><w:outlineLvl w:val="\u00b2"/></w:pPr>'
        "<w:r><w:t>普通段落</w:t></w:r></w:p>"
        '<w:p><w:pPr><w:outlineLvl w:val="1"/></w:pPr>'
        "<w:r><w:t>提纲二级</w:t></w:r></w:p>"
    )
    path = _write_docx(tmp_path / "outline.docx", body)
    content = ingest_document(path)
    assert content.sections[0].title == ""
    assert [paragraph.text for paragraph in content.sections[0].paragraphs] == [
        "普通段落"
    ]
    assert content.sections[1].title == "提纲二级"
    assert content.sections[1].level == 2


def test_table_shape_limits_avoid_ragged_amplification(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    with monkeypatch.context() as patch:
        patch.setattr(ingest_module, "MAX_TABLE_ROWS", 2)
        path = tmp_path / "rows.md"
        path.write_text(
            "| a | b |\n| --- | --- |\n| 1 | 2 |\n| 3 | 4 |\n",
            encoding="utf-8",
        )
        with pytest.raises(ValueError, match="行数超过上限"):
            ingest_document(path)

    with monkeypatch.context() as patch:
        patch.setattr(ingest_module, "MAX_TABLE_COLUMNS", 2)
        path = tmp_path / "cols.md"
        path.write_text(
            "| a | b |\n| --- | --- |\n| 1 | 2 | 3 |\n",
            encoding="utf-8",
        )
        with pytest.raises(ValueError, match="列数超过上限"):
            ingest_document(path)

    with monkeypatch.context() as patch:
        patch.setattr(ingest_module, "MAX_TABLE_CELLS", 6)
        path = tmp_path / "cells.md"
        path.write_text(
            "| a | b | c |\n| --- | --- | --- |\n| 1 |\n| 2 |\n",
            encoding="utf-8",
        )
        with pytest.raises(ValueError, match="单元格数超过上限"):
            ingest_document(path)

    with monkeypatch.context() as patch:
        patch.setattr(ingest_module, "MAX_TABLE_COLUMNS", 2)
        cells_xml = "".join(
            f"<w:tc><w:p><w:r><w:t>{value}</w:t></w:r></w:p></w:tc>"
            for value in range(3)
        )
        path = _write_docx(
            tmp_path / "wide.docx",
            f"<w:tbl><w:tr>{cells_xml}</w:tr></w:tbl>",
        )
        with pytest.raises(ValueError, match="列数超过上限"):
            ingest_document(path)

    with monkeypatch.context() as patch:
        patch.setattr(ingest_module, "MAX_DOCUMENT_TABLE_CELLS", 4)
        table = (
            "<w:tbl><w:tr>"
            "<w:tc><w:p><w:r><w:t>a</w:t></w:r></w:p></w:tc>"
            "<w:tc><w:p><w:r><w:t>b</w:t></w:r></w:p></w:tc>"
            "</w:tr></w:tbl>"
        )
        path = _write_docx(tmp_path / "many_tables.docx", table * 3)
        with pytest.raises(ValueError, match="总单元格数超过上限"):
            ingest_document(path)


def test_docx_zip_bomb_and_limit_errors(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    path = _write_docx(
        tmp_path / "bomb.docx",
        "<w:p><w:r><w:t>safe</w:t></w:r></w:p>",
        extra={"word/media/big.bin": b"0" * 4096},
    )
    assert ingest_document(path).sections

    with monkeypatch.context() as patch:
        patch.setattr(ingest_module, "MAX_DOCX_UNCOMPRESSED_BYTES", 2048)
        with pytest.raises(ValueError, match="解压后总大小超过上限"):
            ingest_document(path)
    with monkeypatch.context() as patch:
        patch.setattr(ingest_module, "MAX_DOCX_ENTRIES", 1)
        with pytest.raises(ValueError, match="条目数超过上限"):
            ingest_document(path)
    with monkeypatch.context() as patch:
        patch.setattr(ingest_module, "MAX_DOCX_ENTRY_BYTES", 1024)
        with pytest.raises(ValueError, match="条目过大"):
            ingest_document(path)
    with monkeypatch.context() as patch:
        patch.setattr(ingest_module, "MAX_DOCX_XML_BYTES", 16)
        with pytest.raises(ValueError, match="超过解析上限"):
            ingest_document(path)


def _pdf_escape(text: str) -> str:
    return text.replace("\\", "\\\\").replace("(", "\\(").replace(")", "\\)")


def _minimal_pdf(pages: list[str]) -> bytes:
    page_count = len(pages)
    font_number = 3 + 2 * page_count
    kids = " ".join(f"{3 + 2 * index} 0 R" for index in range(page_count))
    objects: list[bytes] = [
        b"<< /Type /Catalog /Pages 2 0 R >>",
        (
            f"<< /Type /Pages /Kids [{kids}] /Count {page_count} >>"
        ).encode("ascii"),
    ]
    for index, page_text in enumerate(pages):
        content_number = 4 + 2 * index
        objects.append(
            (
                "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 300 144] "
                f"/Resources << /Font << /F1 {font_number} 0 R >> >> "
                f"/Contents {content_number} 0 R >>"
            ).encode("ascii")
        )
        stream = (
            f"BT /F1 18 Tf 20 60 Td ({_pdf_escape(page_text)}) Tj ET"
        ).encode("latin-1")
        objects.append(
            f"<< /Length {len(stream)} >>\nstream\n".encode("ascii")
            + stream
            + b"\nendstream"
        )
    objects.append(
        b"<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>"
    )
    chunks: list[bytes] = [b"%PDF-1.4\n"]
    offsets: list[int] = []
    length = len(chunks[0])
    for number, obj in enumerate(objects, 1):
        offsets.append(length)
        chunk = f"{number} 0 obj\n".encode("ascii") + obj + b"\nendobj\n"
        chunks.append(chunk)
        length += len(chunk)
    xref_offset = length
    xref_lines = [
        "xref",
        f"0 {len(objects) + 1}",
        "0000000000 65535 f ",
    ] + [f"{offset:010d} 00000 n " for offset in offsets]
    trailer = (
        f"trailer\n<< /Size {len(objects) + 1} /Root 1 0 R >>\n"
        f"startxref\n{xref_offset}\n%%EOF\n"
    )
    chunks.append(("\n".join(xref_lines) + "\n" + trailer).encode("ascii"))
    return b"".join(chunks)


def test_ingest_pdf_real_pdftotext_integration(tmp_path: Path) -> None:
    pdf_bytes = _minimal_pdf(["Hello PPTForge", "Second Page"])
    path = tmp_path / "sample.pdf"
    path.write_bytes(pdf_bytes)
    if shutil.which("pdftotext") is None:
        with pytest.raises(FileNotFoundError, match="poppler-utils"):
            ingest_document(path)
        return

    content = ingest_document(path)
    assert content.format == "pdf"
    assert content.sha256 == _sha(pdf_bytes)
    assert content.metadata == {"page_count": 2}
    assert [section.locator for section in content.sections] == [
        "page:1",
        "page:2",
    ]
    assert all(
        section.title == "" and section.level == 0
        for section in content.sections
    )
    page_one_text = "\n".join(
        paragraph.text for paragraph in content.sections[0].paragraphs
    )
    page_two_text = "\n".join(
        paragraph.text for paragraph in content.sections[1].paragraphs
    )
    assert "Hello PPTForge" in page_one_text
    assert "Second Page" in page_two_text
    assert any(
        paragraph.locator == "page:1"
        for paragraph in content.sections[0].paragraphs
    )
    assert content.to_dict() == ingest_document(path).to_dict()
    assert json.loads(content.to_json()) == content.to_dict()


def test_pdf_subprocess_args_and_page_parsing(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    pdf_bytes = b"%PDF-1.4\n%dummy\n"
    path = tmp_path / "mock.pdf"
    path.write_bytes(pdf_bytes)
    captured: dict[str, object] = {}

    def fake_popen(command: list[str], **kwargs: object) -> _FakeProcess:
        process = _FakeProcess(
            command,
            stdout=(
                b"Page one first\n\n"
                b"Page one second\x00\n"
                b"\f\fPage three\n\f"
            ),
        )
        captured["command"] = list(command)
        captured["kwargs"] = dict(kwargs)
        captured["process"] = process
        return process

    monkeypatch.setattr(ingest_module.subprocess, "Popen", fake_popen)
    content = ingest_document(path)
    assert captured["command"] == ["pdftotext", "-layout", "-", "-"]
    assert captured["kwargs"] == {
        "stdin": subprocess.PIPE,
        "stdout": subprocess.PIPE,
        "stderr": subprocess.PIPE,
    }
    process = captured["process"]
    assert isinstance(process, _FakeProcess)
    assert bytes(process.stdin.written) == pdf_bytes
    assert process.wait_timeouts == [ingest_module.PDF_TIMEOUT_SECONDS]
    assert content.metadata == {"page_count": 3}
    assert [section.locator for section in content.sections] == [
        "page:1",
        "page:3",
    ]
    first_page = content.sections[0]
    assert [paragraph.text for paragraph in first_page.paragraphs] == [
        "Page one first",
        "Page one second",
    ]
    assert all(
        paragraph.locator == "page:1" for paragraph in first_page.paragraphs
    )
    assert content.sections[1].paragraphs == [
        Paragraph(text="Page three", locator="page:3")
    ]
    assert content.warnings == ["PDF 第 2 页无可提取文本"]
    assert json.loads(content.to_json()) == content.to_dict()
    with monkeypatch.context() as patch:
        patch.setattr(ingest_module, "MAX_PDF_PAGES", 2)

        def two_pages_popen(
            command: list[str], **kwargs: object
        ) -> _FakeProcess:
            return _FakeProcess(command, stdout=b"Page one\fPage two\f")

        patch.setattr(ingest_module.subprocess, "Popen", two_pages_popen)
        allowed = ingest_document(path)
        assert [section.locator for section in allowed.sections] == [
            "page:1",
            "page:2",
        ]

        def three_pages_popen(
            command: list[str], **kwargs: object
        ) -> _FakeProcess:
            return _FakeProcess(
                command, stdout=b"Page one\fPage two\fPage three\f"
            )

        patch.setattr(ingest_module.subprocess, "Popen", three_pages_popen)
        with pytest.raises(ValueError, match="页数超过上限"):
            ingest_document(path)

    with monkeypatch.context() as patch:
        patch.setattr(ingest_module, "MAX_PARAGRAPHS", 2)

        def paragraphs_popen(
            command: list[str], **kwargs: object
        ) -> _FakeProcess:
            return _FakeProcess(command, stdout=b"p1\n\np2\n\np3\n\f")

        patch.setattr(ingest_module.subprocess, "Popen", paragraphs_popen)
        with pytest.raises(ValueError, match="段落数超过上限"):
            ingest_document(path)

    with monkeypatch.context() as patch:
        patch.setattr(ingest_module, "MAX_TEXT_LINES", 2)

        def lines_popen(
            command: list[str], **kwargs: object
        ) -> _FakeProcess:
            return _FakeProcess(command, stdout=b"a\nb\nc\n\f")

        patch.setattr(ingest_module.subprocess, "Popen", lines_popen)
        with pytest.raises(ValueError, match="行数超过上限"):
            ingest_document(path)


def test_pdf_errors_are_explicit(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    fake_pdf = tmp_path / "fake.pdf"
    fake_pdf.write_bytes(b"not a pdf")
    with pytest.raises(ValueError, match="%PDF-"):
        ingest_document(fake_pdf)

    path = tmp_path / "error.pdf"
    path.write_bytes(b"%PDF-1.4\n%dummy\n")

    def raise_missing(command: list[str], **kwargs: object) -> _FakeProcess:
        raise FileNotFoundError("pdftotext missing")

    monkeypatch.setattr(ingest_module.subprocess, "Popen", raise_missing)
    with pytest.raises(FileNotFoundError, match="poppler-utils"):
        ingest_document(path)

    timeout_processes: list[_FakeProcess] = []

    def timeout_popen(command: list[str], **kwargs: object) -> _FakeProcess:
        process = _FakeProcess(command, timeout_on_first_wait=True)
        timeout_processes.append(process)
        return process

    monkeypatch.setattr(ingest_module.subprocess, "Popen", timeout_popen)
    with pytest.raises(ValueError, match="超时"):
        ingest_document(path)
    assert timeout_processes[0].killed is True
    assert timeout_processes[0].returncode == -9

    def fail_popen(command: list[str], **kwargs: object) -> _FakeProcess:
        return _FakeProcess(
            command, stderr=b"bad pdf \x00 input", returncode=1
        )

    monkeypatch.setattr(ingest_module.subprocess, "Popen", fail_popen)
    with pytest.raises(ValueError, match="返回码 1") as error_info:
        ingest_document(path)
    assert "\x00" not in str(error_info.value)

    def empty_popen(command: list[str], **kwargs: object) -> _FakeProcess:
        return _FakeProcess(command)

    monkeypatch.setattr(ingest_module.subprocess, "Popen", empty_popen)
    with pytest.raises(ValueError, match="未提取到文本"):
        ingest_document(path)

    with monkeypatch.context() as patch:
        patch.setattr(ingest_module, "MAX_PDF_OUTPUT_BYTES", 8)

        def big_popen(command: list[str], **kwargs: object) -> _FakeProcess:
            return _FakeProcess(command, stdout=b"123456789")

        patch.setattr(ingest_module.subprocess, "Popen", big_popen)
        with pytest.raises(ValueError, match="输出超过上限"):
            ingest_document(path)

    with monkeypatch.context() as patch:
        patch.setattr(ingest_module, "MAX_PDF_STDERR_BYTES", 8)

        def big_stderr_popen(
            command: list[str], **kwargs: object
        ) -> _FakeProcess:
            return _FakeProcess(command, stderr=b"123456789")

        patch.setattr(ingest_module.subprocess, "Popen", big_stderr_popen)
        with pytest.raises(ValueError, match="错误输出超过上限"):
            ingest_document(path)


def test_dataclasses_are_json_serializable() -> None:
    content = DocumentContent(
        format="txt",
        source_path="a.txt",
        sha256="0" * 64,
        sections=[
            Section(
                title="T",
                level=1,
                locator="line:1",
                paragraphs=[Paragraph(text="p", locator="line:2")],
                tables=[Table(rows=[["a", "b"]], locator="line:3")],
                images=[
                    ImageRef(
                        media_path="word/media/x.png",
                        content_type="image/png",
                        size_bytes=5,
                        locator="p:1",
                        relationship_id="rId1",
                    )
                ],
            )
        ],
        metadata={"k": "v"},
        warnings=["w"],
    )
    payload = json.loads(content.to_json())
    assert payload == content.to_dict()
    assert payload["sections"][0]["paragraphs"][0] == {
        "text": "p",
        "locator": "line:2",
    }
    assert payload["sections"][0]["tables"][0]["rows"] == [["a", "b"]]
    assert json.loads(json.dumps(content.to_dict())) == content.to_dict()
