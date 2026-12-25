"""AESTH-002 渲染/contact sheet、可编辑语义门、VLM adapter 与 review CLI 回归。"""

from __future__ import annotations

import base64
import hashlib
import io
import json
import shutil
import zipfile
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path
from typing import Any

import pytest
from PIL import Image, ImageDraw
from pptx import Presentation
from pptx.oxml import parse_xml
from pptx.oxml.ns import nsdecls, qn
from pptx.util import Inches, Pt

from pptforge import cli
from pptforge.design import (
    CONTACT_SHEET_NAME,
    DIMENSIONS,
    CriticError,
    DesignInputError,
    DesignValidationError,
    EditabilityReport,
    GatePolicy,
    PreviewUnavailableError,
    ReviewRequest,
    VLMVisualCritic,
    attach_review_appendix,
    default_profile,
    editability_from_adapter_report,
    evaluate_editability,
    extract_structure,
    load_review_json,
    make_contact_sheet,
    render_critique_markdown,
    render_deck,
    review_deck,
)
from pptforge.design import render as render_module
from pptforge.engine import preview as preview_module
from pptforge.engine.fonts import set_run_font
from pptforge.engine.renderer import render_deck as engine_render_deck
from pptforge.models import Deck, Item, Page

ROOT = Path(__file__).resolve().parents[1]
SAMPLE_SPEC = ROOT / "examples" / "sample_spec.yaml"
HAS_RENDER_TOOLS = (
    shutil.which("soffice") is not None and shutil.which("pdftoppm") is not None
)
VALID_PAYLOAD_DIMS = {dim: 92 for dim in DIMENSIONS}


def _sha(path: Path) -> str:
    return hashlib.sha256(path.read_bytes()).hexdigest()


def _run_cli(capsys, argv: list[str]) -> tuple[int, str, str]:
    rc = cli.main(argv)
    captured = capsys.readouterr()
    return rc, captured.out, captured.err


def _good_png(path: Path) -> Path:
    img = Image.new("RGB", (640, 360), (255, 255, 255))
    draw = ImageDraw.Draw(img)
    for row in range(4):
        for col in range(2):
            x0 = 20 + col * 310
            y0 = 20 + row * 85
            draw.rectangle([x0, y0, x0 + 290, y0 + 65], fill=(20, 60, 100))
    img.save(path)
    return path


def _blank_png(path: Path) -> Path:
    Image.new("RGB", (640, 360), (255, 255, 255)).save(path)
    return path


def _native_deck(
    tmp_path: Path, *, name: str = "deck.pptx", note: str = "备注：证据与口径"
) -> Path:
    deck = Deck(
        title="季度经营复盘",
        pages=[
            Page(
                role="cover",
                skeleton="cover",
                title="季度经营复盘",
                subtitle="Growth Review",
                note=note,
            ),
            Page(
                role="content",
                skeleton="track",
                title="增长来自留存而非投放",
                items=[
                    Item(name="留存", desc="次月留存提升 12%", value="12%"),
                    Item(name="成本", desc="获客成本下降 8%", value="8%"),
                    Item(name="复购", desc="复购率提升 5%", value="5%"),
                ],
                note=note,
            ),
        ],
    )
    return engine_render_deck(deck, tmp_path / name)


def _image_only_deck(tmp_path: Path, *, name: str = "image-only.pptx") -> Path:
    image = tmp_path / "full.png"
    Image.new("RGB", (800, 450), (20, 60, 100)).save(image)
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    slide.shapes.add_picture(str(image), 0, 0, prs.slide_width, prs.slide_height)
    path = tmp_path / name
    prs.save(str(path))
    return path


def _rewrite_zip(source: Path, target: Path, mutator) -> Path:
    with zipfile.ZipFile(source) as zin, zipfile.ZipFile(target, "w") as zout:
        for info in zin.infolist():
            data = mutator(info.filename, zin.read(info.filename), zin)
            if data is None:
                continue
            zout.writestr(info, data)
    return target


def _svg_only_deck(tmp_path: Path) -> Path:
    source = _image_only_deck(tmp_path, name="pic-source.pptx")

    def mutate(name: str, data: bytes, _zin: zipfile.ZipFile) -> bytes | None:
        if name == "ppt/media/image1.png":
            return None
        if name == "[Content_Types].xml":
            text = data.decode("utf-8")
            if 'Extension="svg"' not in text:
                text = text.replace(
                    "</Types>",
                    '<Default Extension="svg" ContentType="image/svg+xml"/></Types>',
                )
            return text.encode("utf-8")
        if name == "ppt/slides/_rels/slide1.xml.rels":
            return data.decode("utf-8").replace(
                "../media/image1.png", "../media/image1.svg"
            ).encode("utf-8")
        return data

    target = tmp_path / "svg-only.pptx"
    _rewrite_zip(source, target, mutate)
    with zipfile.ZipFile(target, "a") as zout:
        zout.writestr(
            "ppt/media/image1.svg",
            '<svg xmlns="http://www.w3.org/2000/svg" width="100" height="100"/>',
        )
    return target


def _svg_with_png_fallback_deck(tmp_path: Path) -> Path:
    source = _image_only_deck(tmp_path, name="fallback-source.pptx")

    def mutate(name: str, data: bytes, _zin: zipfile.ZipFile) -> bytes:
        if name == "[Content_Types].xml":
            text = data.decode("utf-8")
            if 'Extension="svg"' not in text:
                text = text.replace(
                    "</Types>",
                    '<Default Extension="svg" ContentType="image/svg+xml"/></Types>',
                )
            return text.encode("utf-8")
        if name == "ppt/slides/_rels/slide1.xml.rels":
            text = data.decode("utf-8").replace(
                "</Relationships>",
                '<Relationship Id="rIdSvg" '
                'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" '
                'Target="../media/image1.svg"/></Relationships>',
            )
            return text.encode("utf-8")
        if name == "ppt/slides/slide1.xml":
            text = data.decode("utf-8")
            ext = (
                '<a:extLst><a:ext uri="{96DAC541-7B7A-43D3-8B79-37D633B846F1}">'
                '<asvg:svgBlip '
                'xmlns:asvg="http://schemas.microsoft.com/office/drawing/2016/SVG/main" '
                'r:embed="rIdSvg"/></a:ext></a:extLst>'
            )
            blip = f'<a:blip r:embed="rId2">{ext}</a:blip>'
            text = text.replace('<a:blip r:embed="rId2"/>', blip)
            return text.encode("utf-8")
        return data

    target = tmp_path / "svg-fallback.pptx"
    _rewrite_zip(source, target, mutate)
    with zipfile.ZipFile(target, "a") as zout:
        zout.writestr(
            "ppt/media/image1.svg",
            '<svg xmlns="http://www.w3.org/2000/svg" width="100" height="100"/>',
        )
    return target


def _external_rel_deck(tmp_path: Path) -> Path:
    source = _native_deck(tmp_path, name="external-source.pptx")

    def mutate(name: str, data: bytes, _zin: zipfile.ZipFile) -> bytes:
        if name == "ppt/slides/_rels/slide1.xml.rels":
            return data.decode("utf-8").replace(
                "</Relationships>",
                '<Relationship Id="rIdExt" '
                'Type="http://schemas.openxmlformats.org/officeDocument/2006/'
                'relationships/hyperlink" '
                'Target="/home/alice/secret-link.txt" '
                'TargetMode="External"/></Relationships>',
            ).encode("utf-8")
        return data

    target = tmp_path / "external.pptx"
    return _rewrite_zip(source, target, mutate)



def _placeholder_slide_deck(
    tmp_path: Path,
    *,
    name: str,
    master_size: int | None = None,
    layout_size: int | None = None,
    explicit_body_pt: float | None = None,
    explicit_title_pt: float = 32.0,
) -> Path:
    prs = Presentation()
    slide = prs.slides.add_slide(prs.slide_layouts[1])
    title = slide.shapes.title
    assert title is not None
    body = None
    for placeholder in slide.placeholders:
        if placeholder.placeholder_format.idx == 1:
            body = placeholder
            break
    assert body is not None
    title.text_frame.text = "继承字号测试标题"
    body.text_frame.text = "继承字号测试正文"
    for shape, explicit in ((title, explicit_title_pt), (body, explicit_body_pt)):
        for paragraph in shape.text_frame.paragraphs:
            for run in paragraph.runs:
                set_run_font(run, "Microsoft YaHei")
                if explicit is not None:
                    run.font.size = Pt(explicit)
    if master_size is not None:
        master = prs.slide_masters[0]
        tx_styles = master._element.find(qn("p:txStyles"))
        assert tx_styles is not None
        body_style = tx_styles.find(qn("p:bodyStyle"))
        assert body_style is not None
        lvl1 = body_style.find(qn("a:lvl1pPr"))
        assert lvl1 is not None
        def_rpr = lvl1.find(qn("a:defRPr"))
        assert def_rpr is not None
        def_rpr.set("sz", str(master_size))
    if layout_size is not None:
        layout_body = None
        for placeholder in slide.slide_layout.placeholders:
            if placeholder.placeholder_format.idx == body.placeholder_format.idx:
                layout_body = placeholder
                break
        assert layout_body is not None
        tx_body = layout_body._element.find(qn("p:txBody"))
        assert tx_body is not None
        lst_style = tx_body.find(qn("a:lstStyle"))
        assert lst_style is not None
        lvl1 = parse_xml(
            f'<a:lvl1pPr {nsdecls("a")}><a:defRPr sz="{layout_size}"/></a:lvl1pPr>'
        )
        lst_style.append(lvl1)
    path = tmp_path / name
    prs.save(str(path))
    return path


def _textbox_default_style_deck(
    tmp_path: Path,
    *,
    name: str,
    default_size: int | None = None,
    remove_default_style: bool = False,
    explicit_pt: float | None = None,
) -> Path:
    prs = Presentation()
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    box = slide.shapes.add_textbox(Inches(1), Inches(1), Inches(6), Inches(1))
    box.text_frame.text = "默认样式继承正文"
    for paragraph in box.text_frame.paragraphs:
        for run in paragraph.runs:
            set_run_font(run, "Microsoft YaHei")
            if explicit_pt is not None:
                run.font.size = Pt(explicit_pt)
    default_style = prs._element.find(qn("p:defaultTextStyle"))
    assert default_style is not None
    if default_size is not None:
        lvl1 = default_style.find(qn("a:lvl1pPr"))
        assert lvl1 is not None
        def_rpr = lvl1.find(qn("a:defRPr"))
        assert def_rpr is not None
        def_rpr.set("sz", str(default_size))
    if remove_default_style:
        prs._element.remove(default_style)
    path = tmp_path / name
    prs.save(str(path))
    return path


def _adapter_report_base() -> dict[str, Any]:
    return {
        "slide_count": 3,
        "native_object_count": 30,
        "total_object_count": 30,
        "native_object_ratio": 1.0,
        "editable_text_chars": 180,
        "notes_page_count": 1,
        "notes_chars": 20,
        "font_runs": 10,
        "fonts_missing_ea_cs": 0,
        "min_font_pt": 18.0,
        "external_relationships": 0,
        "svg_media_count": 0,
        "font_family": "Microsoft YaHei",
        "picture_count": 0,
    }


class _RedirectServer:
    def __init__(self) -> None:
        self.requests: list[dict[str, Any]] = []
        self.location = ""
        self.status = 302
        outer = self

        class Handler(BaseHTTPRequestHandler):
            def _handle(self) -> None:
                length = int(self.headers.get("Content-Length", "0") or 0)
                if length:
                    self.rfile.read(length)
                outer.requests.append(
                    {
                        "method": self.command,
                        "path": self.path,
                        "headers": {
                            key.lower(): value for key, value in self.headers.items()
                        },
                    }
                )
                if self.path != "/v1/chat/completions":
                    body = _envelope(json.dumps(_vlm_payload()))
                    self.send_response(200)
                    self.send_header("Content-Type", "application/json")
                    self.send_header("Content-Length", str(len(body)))
                    self.end_headers()
                    self.wfile.write(body)
                    return
                self.send_response(outer.status)
                self.send_header("Location", outer.location)
                self.send_header("Content-Length", "0")
                self.end_headers()

            do_POST = _handle
            do_GET = _handle

            def log_message(self, *_args: Any) -> None:
                return

        self._server = ThreadingHTTPServer(("127.0.0.1", 0), Handler)
        self.port = self._server.server_address[1]

    @property
    def base_url(self) -> str:
        return f"http://127.0.0.1:{self.port}/v1"

    def __enter__(self) -> _RedirectServer:
        import threading

        self._thread = threading.Thread(target=self._server.serve_forever, daemon=True)
        self._thread.start()
        return self

    def __exit__(self, *_exc: Any) -> None:
        self._server.shutdown()
        self._server.server_close()
        self._thread.join(timeout=5)

def _vlm_payload(**overrides: Any) -> dict[str, Any]:
    payload: dict[str, Any] = {
        "schema_version": 1,
        "status": "ok",
        "critic": {"name": "vlm_visual", "version": "1.0.0", "kind": "vlm"},
        "confidence": 0.9,
        "dimension_scores": dict(VALID_PAYLOAD_DIMS),
        "findings": [],
        "capabilities": ["visual_aesthetics", "visual_craft"],
        "needs_human": False,
        "needs_human_reasons": [],
    }
    payload.update(overrides)
    return payload


def _vlm_finding(**overrides: Any) -> dict[str, Any]:
    finding: dict[str, Any] = {
        "severity": "warning",
        "dimension": "layout",
        "rule_id": "VIS002",
        "page": 1,
        "element": "p1-e1",
        "evidence": "视觉留白失衡",
        "message": "构图对齐不一致",
        "actionable_fix": "按统一网格重排",
    }
    finding.update(overrides)
    return finding


def _envelope(content: str, *, finish_reason: str = "stop") -> bytes:
    return json.dumps(
        {
            "id": "mock",
            "choices": [
                {
                    "index": 0,
                    "finish_reason": finish_reason,
                    "message": {"role": "assistant", "content": content},
                }
            ],
        },
        ensure_ascii=False,
    ).encode("utf-8")


class _VLMServer:
    def __init__(self) -> None:
        self.requests: list[dict[str, Any]] = []
        self.status = 200
        self.content = json.dumps(_vlm_payload(), ensure_ascii=False)
        self.raw_body: bytes | None = None
        outer = self

        class Handler(BaseHTTPRequestHandler):
            def do_POST(self) -> None:
                length = int(self.headers.get("Content-Length", "0"))
                raw = self.rfile.read(length)
                outer.requests.append(
                    {
                        "path": self.path,
                        "headers": {key.lower(): value for key, value in self.headers.items()},
                        "body": json.loads(raw.decode("utf-8")),
                    }
                )
                if outer.raw_body is not None:
                    body = outer.raw_body
                else:
                    body = _envelope(outer.content)
                self.send_response(outer.status)
                self.send_header("Content-Type", "application/json")
                self.send_header("Content-Length", str(len(body)))
                self.end_headers()
                self.wfile.write(body)

            def log_message(self, *_args: Any) -> None:
                return

        self._server = ThreadingHTTPServer(("127.0.0.1", 0), Handler)
        self.port = self._server.server_address[1]

    @property
    def base_url(self) -> str:
        return f"http://127.0.0.1:{self.port}/v1"

    def __enter__(self) -> _VLMServer:
        import threading

        self._thread = threading.Thread(target=self._server.serve_forever, daemon=True)
        self._thread.start()
        return self

    def __exit__(self, *_exc: Any) -> None:
        self._server.shutdown()
        self._server.server_close()
        self._thread.join(timeout=5)


def _transport_for_content(
    content: str,
    *,
    status: int = 200,
    calls: list[bytes] | None = None,
) -> Any:
    body = _envelope(content)

    def transport(
        url: str,
        headers: dict[str, str],
        request_body: bytes,
        *,
        timeout: float,
        max_response_bytes: int,
    ) -> tuple[int, bytes]:
        assert url.endswith("/chat/completions")
        assert headers["Authorization"].startswith("Bearer ")
        assert timeout > 0
        assert max_response_bytes > 0
        if calls is not None:
            calls.append(request_body)
        return status, body

    return transport


def _make_critic(
    content: str,
    *,
    calls: list[bytes] | None = None,
    max_retries: int = 0,
    max_response_bytes: int = 2_000_000,
    images: list[Path] | None = None,
) -> VLMVisualCritic:
    return VLMVisualCritic(
        base_url="http://127.0.0.1:9/v1",
        api_key="sk-test-vlm-secret-1234567890",
        model="mock-vision",
        max_retries=max_retries,
        retry_backoff=0.0,
        max_response_bytes=max_response_bytes,
        transport=_transport_for_content(content, calls=calls),
        images=images,
    )


def _vlm_request(
    tmp_path: Path, *, count: int | None = None
) -> tuple[ReviewRequest, list[Path]]:
    deck = _native_deck(tmp_path, name="vlm-deck.pptx")
    structure = extract_structure(deck)
    total = len(structure.pages) if count is None else count
    pngs = [_good_png(tmp_path / f"vlm-{idx}.png") for idx in range(1, total + 1)]
    request = ReviewRequest(
        profile=default_profile(),
        structure=structure,
        input_sha256=_sha(deck),
        render_paths=tuple(pngs),
    )
    return request, pngs


def test_render_real_tools_or_explicit_unavailable(tmp_path: Path) -> None:
    deck = _native_deck(tmp_path, name="real-render.pptx")
    before = _sha(deck)
    out_dir = tmp_path / "render"
    if HAS_RENDER_TOOLS:
        result = render_deck(deck, out_dir, dpi=110)
        assert result.pages == (1, 2)
        assert [path.name for path in result.pngs] == ["slide-1.png", "slide-2.png"]
        assert result.contact_sheet is not None and result.contact_sheet.name == CONTACT_SHEET_NAME
        assert result.contact_sheet.is_file()
        with Image.open(result.pngs[0]) as img:
            assert img.width > 0 and img.height > 0
        with Image.open(result.contact_sheet) as sheet:
            assert sheet.width > 0 and sheet.height > 0
        assert _sha(deck) == before
        summary = result.summary()
        assert summary["contact_sheet"] == CONTACT_SHEET_NAME
        assert str(tmp_path) not in json.dumps(summary, ensure_ascii=False)
    else:
        with pytest.raises(PreviewUnavailableError) as exc_info:
            render_deck(deck, out_dir, dpi=110)
        assert "soffice" in str(exc_info.value) or "pdftoppm" in str(exc_info.value)
        assert not out_dir.exists()


def test_render_missing_tools_are_explicit(tmp_path: Path, monkeypatch) -> None:
    deck = _native_deck(tmp_path, name="no-tools.pptx")
    real_which = preview_module.shutil.which
    monkeypatch.setattr(
        preview_module.shutil,
        "which",
        lambda name: None if name == "soffice" else real_which(name),
    )
    with pytest.raises(PreviewUnavailableError) as exc_info:
        render_deck(deck, tmp_path / "missing-tools")
    assert "soffice" in str(exc_info.value)
    assert not (tmp_path / "missing-tools").exists()

    monkeypatch.setattr(
        preview_module.shutil,
        "which",
        lambda name: "/usr/bin/soffice" if name == "soffice" else None,
    )
    with pytest.raises(PreviewUnavailableError) as exc_pdftoppm:
        render_deck(deck, tmp_path / "missing-pdftoppm")
    assert "pdftoppm" in str(exc_pdftoppm.value)
    assert not (tmp_path / "missing-pdftoppm").exists()


def test_render_single_page_staging_and_dpi_forwarding(
    tmp_path: Path, monkeypatch
) -> None:
    deck = _native_deck(tmp_path, name="fake-render.pptx")
    before = _sha(deck)
    calls: dict[str, object] = {}

    def fake_preview(pptx, out_dir=None, *, dpi=110):
        calls["pptx"] = Path(pptx)
        calls["out_dir"] = Path(out_dir)
        calls["dpi"] = dpi
        out = Path(out_dir)
        out.mkdir(parents=True, exist_ok=True)
        return [
            _good_png(out / "slide-1.png"),
            _good_png(out / "slide-2.png"),
        ]

    monkeypatch.setattr(render_module, "preview_pptx", fake_preview)
    out_dir = tmp_path / "out"
    out_dir.mkdir()
    _blank_png(out_dir / "slide-1.png")
    unrelated = out_dir / "keep.txt"
    unrelated.write_text("keep", encoding="utf-8")
    user_files = {
        "slide-notes.png": b"USER-NOTES",
        "slide-backup.png": b"USER-BACKUP",
        "slide-1-old.png": b"USER-OLD",
        "slide_extra.png": b"USER-EXTRA",
    }
    for name, payload in user_files.items():
        (out_dir / name).write_bytes(payload)
    result = render_deck(deck, out_dir, dpi=150, pages=[2])
    assert calls["dpi"] == 150
    assert calls["out_dir"] != out_dir
    assert result.pages == (2,)
    assert [path.name for path in result.pngs] == ["slide-2.png"]
    assert result.contact_sheet is not None and result.contact_sheet.is_file()
    assert sorted(path.name for path in out_dir.iterdir()) == sorted(
        ["contact-sheet.png", "keep.txt", "slide-2.png", *user_files]
    )
    assert unrelated.read_text(encoding="utf-8") == "keep"
    for name, payload in user_files.items():
        assert (out_dir / name).read_bytes() == payload
    assert _sha(deck) == before
    sheet_first = (out_dir / CONTACT_SHEET_NAME).read_bytes()
    result_again = render_deck(deck, out_dir, dpi=150, pages=[1, 2])
    assert result_again.pages == (1, 2)
    assert sorted(path.name for path in out_dir.iterdir()) == sorted(
        ["contact-sheet.png", "keep.txt", "slide-1.png", "slide-2.png", *user_files]
    )
    assert (out_dir / CONTACT_SHEET_NAME).read_bytes() != sheet_first
    sheet_second = (out_dir / CONTACT_SHEET_NAME).read_bytes()
    render_deck(deck, out_dir, dpi=150, pages=[1, 2])
    assert (out_dir / CONTACT_SHEET_NAME).read_bytes() == sheet_second
    for name, payload in user_files.items():
        assert (out_dir / name).read_bytes() == payload


def test_render_invalid_arguments_and_output_dir_limits(tmp_path: Path, monkeypatch) -> None:
    deck = _native_deck(tmp_path, name="limits.pptx")

    def fake_preview(pptx, out_dir=None, *, dpi=110):
        out = Path(out_dir)
        out.mkdir(parents=True, exist_ok=True)
        return [
            _good_png(out / "slide-1.png"),
            _good_png(out / "slide-2.png"),
        ]

    monkeypatch.setattr(render_module, "preview_pptx", fake_preview)
    with pytest.raises(DesignInputError) as exc_dpi:
        render_deck(deck, tmp_path / "dpi", dpi=20)
    assert exc_dpi.value.code == "render_invalid_dpi"
    with pytest.raises(DesignInputError) as exc_page:
        render_deck(deck, tmp_path / "page", pages=[3])
    assert exc_page.value.code == "render_page_out_of_range"
    with pytest.raises(DesignInputError) as exc_dup:
        render_deck(deck, tmp_path / "dup", pages=[1, 1])
    assert exc_dup.value.code == "render_invalid_pages"
    with pytest.raises(DesignInputError) as exc_empty:
        render_deck(deck, tmp_path / "empty", pages=[])
    assert exc_empty.value.code == "render_invalid_pages"
    with pytest.raises(DesignInputError) as exc_contain:
        render_deck(deck, tmp_path)
    assert exc_contain.value.code == "render_output_invalid"
    file_target = tmp_path / "file-target"
    file_target.write_text("x", encoding="utf-8")
    with pytest.raises(DesignInputError) as exc_file:
        render_deck(deck, file_target)
    assert exc_file.value.code == "render_output_invalid"
    link_target = tmp_path / "link-target"
    link_target.symlink_to(tmp_path / "missing-dir")
    with pytest.raises(DesignInputError) as exc_link:
        render_deck(deck, link_target)
    assert exc_link.value.code == "render_output_invalid"
    with pytest.raises(PreviewUnavailableError):
        render_deck(tmp_path / "missing.pptx", tmp_path / "missing-out")
    bad = tmp_path / "bad.pptx"
    bad.write_bytes(b"not-a-pptx")
    with pytest.raises(PreviewUnavailableError):
        render_deck(bad, tmp_path / "bad-out")


def test_render_failure_preserves_existing_outputs(tmp_path: Path, monkeypatch) -> None:
    deck = _native_deck(tmp_path, name="fail.pptx")
    out_dir = tmp_path / "render-fail"
    out_dir.mkdir()
    old_png = _good_png(out_dir / "slide-1.png")
    old_bytes = old_png.read_bytes()
    old_sheet = out_dir / CONTACT_SHEET_NAME
    old_sheet.write_bytes(b"OLD-SHEET")

    def boom(*_args, **_kwargs):
        raise PreviewUnavailableError("soffice 转换 PDF 失败：boom")

    monkeypatch.setattr(render_module, "preview_pptx", boom)
    with pytest.raises(PreviewUnavailableError) as exc_info:
        render_deck(deck, out_dir, dpi=110)
    assert "boom" in str(exc_info.value)
    assert old_png.read_bytes() == old_bytes
    assert old_sheet.read_bytes() == b"OLD-SHEET"
    assert sorted(path.name for path in out_dir.iterdir()) == [
        "contact-sheet.png",
        "slide-1.png",
    ]



def test_render_sorts_numeric_pages_and_rejects_missing_or_duplicate(
    tmp_path: Path, monkeypatch
) -> None:
    prs = Presentation()
    for _ in range(12):
        prs.slides.add_slide(prs.slide_layouts[6])
    deck = tmp_path / "twelve.pptx"
    prs.save(str(deck))
    colors: dict[int, tuple[int, int, int]] = {}

    def fake_preview(pptx, out_dir=None, *, dpi=110):
        out = Path(out_dir)
        out.mkdir(parents=True, exist_ok=True)
        paths = []
        for page in range(1, 13):
            color = ((page * 19) % 256, (page * 37) % 256, (page * 53) % 256)
            colors[page] = color
            path = out / f"slide-{page}.png"
            Image.new("RGB", (40, 30), color).save(path)
            paths.append(path)
        return sorted(paths, key=lambda item: item.name)

    monkeypatch.setattr(render_module, "preview_pptx", fake_preview)
    single = render_deck(deck, tmp_path / "render-single-10", pages=[10])
    assert single.pages == (10,)
    assert single.pngs[0].name == "slide-10.png"
    with Image.open(single.pngs[0]) as image:
        assert image.convert("RGB").getpixel((5, 5)) == colors[10]

    all_pages = render_deck(deck, tmp_path / "render-all-12")
    assert all_pages.pages == tuple(range(1, 13))
    assert [path.name for path in all_pages.pngs] == [
        f"slide-{page}.png" for page in range(1, 13)
    ]
    with Image.open(all_pages.pngs[9]) as image:
        assert image.convert("RGB").getpixel((5, 5)) == colors[10]

    def missing_preview(pptx, out_dir=None, *, dpi=110):
        out = Path(out_dir)
        out.mkdir(parents=True, exist_ok=True)
        return [
            _good_png(out / f"slide-{page}.png") for page in range(1, 12)
        ]

    monkeypatch.setattr(render_module, "preview_pptx", missing_preview)
    missing_out = tmp_path / "render-missing"
    with pytest.raises(PreviewUnavailableError) as missing:
        render_deck(deck, missing_out)
    assert "缺少页码" in str(missing.value)
    assert "12" in str(missing.value)
    assert not missing_out.exists()

    def duplicate_preview(pptx, out_dir=None, *, dpi=110):
        out = Path(out_dir)
        out.mkdir(parents=True, exist_ok=True)
        paths = [
            _good_png(out / f"slide-{page}.png") for page in range(1, 13)
        ]
        return paths + [paths[0]]

    monkeypatch.setattr(render_module, "preview_pptx", duplicate_preview)
    duplicate_out = tmp_path / "render-duplicate"
    with pytest.raises(PreviewUnavailableError) as duplicate:
        render_deck(deck, duplicate_out)
    assert "重复页码" in str(duplicate.value)
    assert not duplicate_out.exists()

def test_contact_sheet_labels_margins_determinism_and_errors(tmp_path: Path) -> None:
    good = [_good_png(tmp_path / f"p{idx}.png") for idx in range(1, 4)]
    out1 = tmp_path / "sheet1.png"
    out2 = tmp_path / "sheet2.png"
    make_contact_sheet(good, out1)
    make_contact_sheet(good, out2)
    assert out1.read_bytes() == out2.read_bytes()
    with Image.open(out1) as sheet:
        assert sheet.width == 24 * 2 + 3 * 480 + 2 * 16
        assert sheet.height == 24 * 2 + 270 + 28
        rgb = sheet.convert("RGB")
        assert rgb.getpixel((2, 2)) == (244, 246, 250)
        label_pixels = [rgb.getpixel((x, y)) for x in range(26, 70) for y in range(24, 48)]
        assert any(pixel != (244, 246, 250) for pixel in label_pixels)
    custom = make_contact_sheet(
        good[:1], tmp_path / "single.png", labels=["P7"], columns=2
    )
    with Image.open(custom) as sheet:
        assert sheet.width == 24 * 2 + 2 * 480 + 16
    with pytest.raises(DesignInputError):
        make_contact_sheet([], tmp_path / "none.png")
    with pytest.raises(DesignInputError):
        make_contact_sheet(good[:1], tmp_path / "bad-label.png", labels=["P1", "P2"])
    with pytest.raises(DesignInputError):
        make_contact_sheet([tmp_path / "missing.png"], tmp_path / "missing.png")
    corrupt = tmp_path / "corrupt.png"
    corrupt.write_text("not png", encoding="utf-8")
    with pytest.raises(DesignInputError):
        make_contact_sheet([corrupt], tmp_path / "corrupt-sheet.png")
    with pytest.raises(DesignInputError):
        make_contact_sheet(good[:1], tmp_path)


def test_editability_native_passes_and_is_deterministic(tmp_path: Path) -> None:
    deck = _native_deck(tmp_path)
    before = _sha(deck)
    report = evaluate_editability(deck)
    assert report.ok and report.passed
    assert report.native_object_ratio == 1.0
    assert report.native_object_count == report.total_object_count
    assert report.image_object_count == 0
    assert report.text_shape_count >= 2
    assert report.editable_text_chars > 0
    assert report.notes_page_count == 2
    assert report.external_relationships == 0
    assert report.svg_only_blip_count == 0
    assert report.fonts == ["Microsoft YaHei"]
    assert report.fonts_compliant
    assert report.min_font_pt is not None and report.min_font_pt >= 13.0
    assert report.checks["min_native_object_ratio"]["ok"] is True
    assert report.checks["require_ea_font"]["ok"] is True
    again = evaluate_editability(deck)
    assert report.to_json() == again.to_json()
    assert EditabilityReport.model_validate_json(report.to_json()) == report
    assert str(tmp_path) not in report.to_json()
    assert _sha(deck) == before
    native_policy = GatePolicy.native()
    assert native_policy.min_native_object_ratio == 0.85
    assert native_policy.require_notes is True
    assert GatePolicy.from_dict(native_policy.to_dict()) == native_policy


def test_editability_image_only_and_svg_only_decks_fail(tmp_path: Path) -> None:
    image_only = _image_only_deck(tmp_path)
    report = evaluate_editability(image_only)
    assert not report.ok
    assert report.native_object_ratio == 0.0
    assert report.native_object_count == 0
    assert report.image_object_count >= 1
    assert report.editable_text_chars == 0
    assert report.text_shape_count == 0
    assert report.non_editable_text_pages == [1]
    assert not report.checks["min_native_object_ratio"]["ok"]
    assert not report.checks["require_all_text_editable"]["ok"]

    svg_only = _svg_only_deck(tmp_path)
    svg_report = evaluate_editability(svg_only)
    assert not svg_report.ok
    assert svg_report.native_object_ratio == 0.0
    assert svg_report.svg_media_count == 1
    assert svg_report.svg_only_blip_count == 1
    assert svg_report.svg_only_blip_pages == [1]
    assert not svg_report.checks["forbid_svg_only_blip"]["ok"]
    assert any("SVG-only" in issue for issue in svg_report.issues)
    assert str(tmp_path) not in svg_report.to_json()

    fallback = _svg_with_png_fallback_deck(tmp_path)
    fallback_report = evaluate_editability(fallback)
    assert fallback_report.svg_media_count == 1
    assert fallback_report.svg_only_blip_count == 0
    assert fallback_report.checks["forbid_svg_only_blip"]["ok"] is True


def test_editability_notes_ratio_font_size_external_and_hook(tmp_path: Path) -> None:
    no_notes = _native_deck(tmp_path, name="no-notes.pptx", note="")
    assert evaluate_editability(no_notes, GatePolicy(require_notes=False)).checks[
        "require_notes"
    ]["ok"]
    notes_report = evaluate_editability(no_notes, GatePolicy(require_notes=True))
    assert not notes_report.checks["require_notes"]["ok"]
    assert notes_report.missing_notes_pages == [1, 2]

    high = evaluate_editability(
        _native_deck(tmp_path, name="ratio.pptx"), GatePolicy(min_native_object_ratio=0.9)
    )
    assert high.checks["min_native_object_ratio"]["ok"]
    bad_ratio = evaluate_editability(
        _image_only_deck(tmp_path, name="ratio-bad.pptx"),
        GatePolicy(min_native_object_ratio=0.8),
    )
    assert not bad_ratio.checks["min_native_object_ratio"]["ok"]

    font_deck = _native_deck(tmp_path, name="font-bad.pptx")
    prs = Presentation(str(font_deck))
    slide = prs.slides[0]
    for shape in slide.shapes:
        if shape.has_text_frame:
            for para in shape.text_frame.paragraphs:
                for run in para.runs:
                    run.font.name = "Arial"
                    r_pr = run._r.get_or_add_rPr()
                    for tag in ("a:ea", "a:cs"):
                        child = r_pr.find(f"{{http://schemas.openxmlformats.org/drawingml/2006/main}}{tag[2:]}")
                        if child is not None:
                            child.set("typeface", "Arial")
    small_deck = tmp_path / "small.pptx"
    prs.save(str(small_deck))
    font_report = evaluate_editability(small_deck)
    assert not font_report.checks["require_font_family"]["ok"]
    assert not font_report.checks["require_ea_font"]["ok"]

    size_deck_path = _native_deck(tmp_path, name="size-bad.pptx")
    size_prs = Presentation(str(size_deck_path))
    size_slide = size_prs.slides[0]
    changed = False
    for shape in size_slide.shapes:
        if changed:
            break
        if shape.has_text_frame:
            for para in shape.text_frame.paragraphs:
                for run in para.runs:
                    run.font.size = Pt(10)
                    changed = True
                    break
                if changed:
                    break
    assert changed
    size_deck = tmp_path / "size-bad-saved.pptx"
    size_prs.save(str(size_deck))
    size_report = evaluate_editability(size_deck)
    assert size_report.min_font_pt is not None and size_report.min_font_pt <= 10.0
    assert size_report.below_min_font_runs >= 1
    assert not size_report.checks["min_font_pt"]["ok"]

    external = _external_rel_deck(tmp_path)
    external_report = evaluate_editability(external)
    assert external_report.external_relationships == 1
    assert not external_report.checks["forbid_external_relationships"]["ok"]
    assert all(
        "/home/alice" not in target
        for target in external_report.external_relationship_targets
    )
    assert "/home/alice" not in external_report.to_json()
    assert "<redacted-path>" in external_report.to_json()

    adapter_report = {
        "slide_count": 2,
        "native_object_count": 20,
        "total_object_count": 20,
        "native_object_ratio": 1.0,
        "editable_text_chars": 120,
        "notes_page_count": 2,
        "notes_chars": 40,
        "font_runs": 10,
        "fonts_missing_ea_cs": 0,
        "min_font_pt": 18.0,
        "external_relationships": 0,
        "svg_media_count": 0,
        "font_family": "Microsoft YaHei",
        "picture_count": 0,
    }
    hook = editability_from_adapter_report(adapter_report)
    assert hook.ok
    assert hook.native_object_ratio == 1.0
    with pytest.raises(DesignInputError):
        editability_from_adapter_report({"slide_count": 1})
    with pytest.raises(DesignInputError):
        evaluate_editability(tmp_path / "nope.pptx")
    corrupt = tmp_path / "corrupt-edit.pptx"
    corrupt.write_bytes(b"bad")
    with pytest.raises(DesignInputError):
        evaluate_editability(corrupt)


def test_vlm_success_local_server_request_and_report_redaction(tmp_path: Path) -> None:
    deck = _native_deck(tmp_path, name="vlm-real.pptx")
    good = _good_png(tmp_path / "vlm-page.png")
    secret = "sk-test-vlm-secret-1234567890"
    with _VLMServer() as server:
        server.content = json.dumps(
            _vlm_payload(findings=[_vlm_finding()]), ensure_ascii=False
        )
        critic = VLMVisualCritic.from_env(
            env={
                "PPTFORGE_VISION_BASE_URL": server.base_url,
                "PPTFORGE_VISION_API_KEY": secret,
                "PPTFORGE_VISION_MODEL": "mock-vision",
            },
            retry_backoff=0.0,
        )
        review = review_deck(deck, renders=[good, good], critic=critic)
        assert review.verdict == "pass"
        assert review.backend.kind == "vlm"
        assert review.backend.name == "vlm_visual"
        assert review.backend.metadata["model"] == "mock-vision"
        assert review.backend.metadata["images"] == 2
        assert [finding.rule_id for finding in review.findings] == ["VIS002"]
        assert len(server.requests) == 1
        request = server.requests[0]
        assert request["path"] == "/v1/chat/completions"
        assert request["headers"]["authorization"] == f"Bearer {secret}"
        body = request["body"]
        assert body["model"] == "mock-vision"
        assert body["response_format"] == {"type": "json_object"}
        messages = body["messages"]
        system_text = messages[0]["content"]
        assert "consulting" in system_text
        assert "SLOP001" in system_text
        assert "VIS002" in system_text
        assert "评分锚点" in system_text
        user_parts = messages[1]["content"]
        image_parts = [part for part in user_parts if part["type"] == "image_url"]
        assert len(image_parts) == 2
        assert image_parts[0]["image_url"]["url"].startswith("data:image/jpeg;base64,")
        assert "第 1 页渲染图" in json.dumps(user_parts, ensure_ascii=False)
        text = review.to_json()
        assert secret not in text
        assert server.base_url not in text
        assert str(tmp_path) not in text
        assert "<redacted" not in text
    with pytest.raises(CriticError) as exc_unused:
        VLMVisualCritic.from_env(env={"PPTFORGE_LLM_BASE_URL": "https://x.invalid/v1",
                                      "PPTFORGE_LLM_MODEL": "x",
                                      "PPTFORGE_LLM_API_KEY": secret})
    assert exc_unused.value.code == "vlm_not_configured"
    assert secret not in str(exc_unused.value)
    reused = VLMVisualCritic.from_env(
        env={
            "PPTFORGE_LLM_BASE_URL": "http://127.0.0.1:9/v1",
            "PPTFORGE_LLM_API_KEY": secret,
            "PPTFORGE_LLM_MODEL": "llm-model",
        },
        reuse_llm_env=True,
    )
    assert reused.name == "vlm_visual"
    with pytest.raises(ValueError):
        VLMVisualCritic(
            base_url="http://127.0.0.1:9/v1",
            api_key=secret,
            model="m",
            timeout=0,
        )


def test_vlm_http_errors_timeout_retry_and_size_limit(tmp_path: Path) -> None:
    deck = _native_deck(tmp_path, name="vlm-err.pptx")
    good = _good_png(tmp_path / "vlm-err.png")
    secret = "sk-test-vlm-secret-1234567890"
    with _VLMServer() as server:
        server.status = 400
        server.raw_body = (
            f"bad key {secret} see /home/alice/secret.txt".encode()
        )
        critic = VLMVisualCritic(
            base_url=server.base_url,
            api_key=secret,
            model="mock",
            retry_backoff=0.0,
        )
        with pytest.raises(CriticError) as exc_info:
            critic.critique(
                ReviewRequest(
                    profile=default_profile(),
                    structure=extract_structure(deck),
                    render_paths=(good, good),
                )
            )
        assert exc_info.value.code == "vlm_http_error"
        assert "400" in str(exc_info.value)
        assert secret not in str(exc_info.value)
        assert "/home/alice" not in str(exc_info.value)
        assert "<redacted-secret>" in str(exc_info.value)
        assert "<redacted-path>" in str(exc_info.value)
        assert len(server.requests) == 1

        server.status = 200
        server.raw_body = _envelope(json.dumps(_vlm_payload()))
        tiny_limit = VLMVisualCritic(
            base_url=server.base_url,
            api_key=secret,
            model="mock",
            max_response_bytes=128,
            retry_backoff=0.0,
        )
        with pytest.raises(CriticError) as too_large:
            tiny_limit.critique(
                ReviewRequest(
                    profile=default_profile(),
                    structure=extract_structure(deck),
                    render_paths=(good, good),
                )
            )
        assert too_large.value.code == "vlm_response_too_large"

    attempts = {"count": 0}

    def timeout_transport(
        url: str,
        headers: dict[str, str],
        body: bytes,
        *,
        timeout: float,
        max_response_bytes: int,
    ) -> tuple[int, bytes]:
        attempts["count"] += 1
        raise TimeoutError("simulated timeout")

    timeout_critic = VLMVisualCritic(
        base_url="http://127.0.0.1:9/v1",
        api_key=secret,
        model="mock",
        max_retries=1,
        retry_backoff=0.0,
        transport=timeout_transport,
    )
    with pytest.raises(CriticError) as timeout_exc:
        timeout_critic.critique(
            ReviewRequest(
                profile=default_profile(),
                structure=extract_structure(deck),
                render_paths=(good, good),
            )
        )
    assert timeout_exc.value.code == "vlm_timeout"
    assert attempts["count"] == 2

    retry_calls = {"count": 0}

    def retry_transport(
        url: str,
        headers: dict[str, str],
        body: bytes,
        *,
        timeout: float,
        max_response_bytes: int,
    ) -> tuple[int, bytes]:
        retry_calls["count"] += 1
        if retry_calls["count"] == 1:
            return 503, b"temporarily unavailable"
        return 200, _envelope(json.dumps(_vlm_payload()))

    retry_critic = VLMVisualCritic(
        base_url="http://127.0.0.1:9/v1",
        api_key=secret,
        model="mock",
        max_retries=1,
        retry_backoff=0.0,
        transport=retry_transport,
    )
    retried = retry_critic.critique(
        ReviewRequest(
            profile=default_profile(),
            structure=extract_structure(deck),
            render_paths=(good, good),
        )
    )
    assert retried.backend.metadata["attempts"] == 2
    assert retry_calls["count"] == 2


def test_vlm_invalid_json_missing_fields_unknown_rules_and_free_text(
    tmp_path: Path,
) -> None:
    request, _ = _vlm_request(tmp_path)
    cases: list[tuple[str, str]] = [
        ("vlm_invalid_json", "not-json-at-all"),
        ("vlm_invalid_json", "[1, 2, 3]"),
        ("vlm_missing_field", json.dumps({"verdict": "pass", "summary": "ok"})),
        (
            "vlm_missing_field",
            json.dumps(
                {
                    key: value
                    for key, value in _vlm_payload().items()
                    if key != "confidence"
                }
            ),
        ),
        (
            "vlm_missing_field",
            json.dumps(
                _vlm_payload(
                    findings=[{k: v for k, v in _vlm_finding().items() if k != "evidence"}]
                )
            ),
        ),
        (
            "vlm_unknown_finding",
            json.dumps(
                _vlm_payload(findings=[_vlm_finding(rule_id="XYZ999", dimension="layout")])
            ),
        ),
        (
            "vlm_invalid_response",
            json.dumps(_vlm_payload(findings=[_vlm_finding(dimension="color")])),
        ),
    ]
    for expected_code, content in cases:
        critic = _make_critic(content)
        with pytest.raises(CriticError) as exc_info:
            critic.critique(request)
        assert exc_info.value.code == expected_code, content

    truncated_body = _envelope(json.dumps(_vlm_payload()), finish_reason="length")

    def truncated_transport(
        url: str,
        headers: dict[str, str],
        body: bytes,
        *,
        timeout: float,
        max_response_bytes: int,
    ) -> tuple[int, bytes]:
        return 200, truncated_body

    critic = VLMVisualCritic(
        base_url="http://127.0.0.1:9/v1",
        api_key="sk-test-vlm-secret-1234567890",
        model="mock",
        max_retries=0,
        retry_backoff=0.0,
        transport=truncated_transport,
    )
    with pytest.raises(CriticError) as exc_trunc:
        critic.critique(request)
    assert exc_trunc.value.code == "vlm_truncated"



def test_vlm_missing_required_envelope_fields_and_invalid_types(
    tmp_path: Path,
) -> None:
    request, _ = _vlm_request(tmp_path)
    base = _vlm_payload()
    for key in (
        "schema_version",
        "status",
        "critic",
        "confidence",
        "dimension_scores",
        "findings",
    ):
        payload = dict(base)
        payload.pop(key)
        with pytest.raises(CriticError) as missing:
            _make_critic(json.dumps(payload)).critique(request)
        assert missing.value.code == "vlm_missing_field", key

    for key in ("name", "version"):
        payload = dict(base)
        payload["critic"] = {
            critic_key: critic_value
            for critic_key, critic_value in base["critic"].items()
            if critic_key != key
        }
        with pytest.raises(CriticError) as missing_critic:
            _make_critic(json.dumps(payload)).critique(request)
        assert missing_critic.value.code == "vlm_missing_field"

    invalid_cases: list[tuple[str, Any]] = [
        ("schema_version", "1"),
        ("schema_version", True),
        ("schema_version", 2),
        ("status", "weird"),
        ("status", None),
        ("critic", []),
        ("critic", {}),
        ("confidence", "0.9"),
        ("dimension_scores", []),
        ("findings", {}),
    ]
    for key, value in invalid_cases:
        payload = dict(base)
        if key == "critic" and value == {}:
            payload[key] = {"name": "", "version": "1.0.0"}
        else:
            payload[key] = value
        with pytest.raises(CriticError) as invalid:
            _make_critic(json.dumps(payload)).critique(request)
        assert invalid.value.code in (
            "vlm_invalid_response",
            "vlm_missing_field",
        ), (key, value)

def test_vlm_input_binding_renders_validation_and_image_compression(
    tmp_path: Path,
) -> None:
    request, pngs = _vlm_request(tmp_path)
    matching_content = json.dumps(
        _vlm_payload(input_sha256=request.input_sha256)
    )
    result = _make_critic(matching_content).critique(request)
    assert result.dimension_scores == dict(VALID_PAYLOAD_DIMS)
    mismatched = _make_critic(json.dumps(_vlm_payload(input_sha256="0" * 64)))
    with pytest.raises(CriticError) as mismatch:
        mismatched.critique(request)
    assert mismatch.value.code == "vlm_input_mismatch"

    no_render_request = ReviewRequest(
        profile=default_profile(),
        structure=request.structure,
        input_sha256=request.input_sha256,
    )
    with pytest.raises(CriticError) as missing_render:
        _make_critic(matching_content).critique(no_render_request)
    assert missing_render.value.code == "vlm_missing_renders"

    second = _good_png(tmp_path / "extra.png")
    mismatch_request = ReviewRequest(
        profile=default_profile(),
        structure=request.structure,
        input_sha256=request.input_sha256,
        render_paths=tuple(pngs + [second]),
    )
    with pytest.raises(CriticError) as render_mismatch:
        _make_critic(matching_content).critique(mismatch_request)
    assert render_mismatch.value.code == "vlm_render_mismatch"

    bad_image = tmp_path / "bad-render.png"
    bad_image.write_text("not an image", encoding="utf-8")
    bad_request = ReviewRequest(
        profile=default_profile(),
        structure=request.structure,
        render_paths=(bad_image, bad_image),
    )
    with pytest.raises(CriticError) as invalid_render:
        _make_critic(matching_content).critique(bad_request)
    assert invalid_render.value.code == "vlm_invalid_render"

    huge = tmp_path / "huge.png"
    Image.new("RGB", (3200, 1800), (220, 230, 240)).save(huge)
    huge_request = ReviewRequest(
        profile=default_profile(),
        structure=request.structure,
        render_paths=(huge, huge),
    )
    calls: list[bytes] = []
    _make_critic(matching_content, calls=calls).critique(huge_request)
    sent = json.loads(calls[0].decode("utf-8"))
    image_url = next(
        part["image_url"]["url"]
        for part in sent["messages"][1]["content"]
        if part["type"] == "image_url"
    )
    raw = base64.b64decode(image_url.split(",", 1)[1])
    with Image.open(io.BytesIO(raw)) as compressed:
        assert compressed.format == "JPEG"
        assert max(compressed.width, compressed.height) <= 1280
    assert len(raw) < huge.stat().st_size


def test_vlm_without_credentials_fails_before_network() -> None:
    env = {
        "PPTFORGE_LLM_BASE_URL": "https://example.invalid/v1",
        "PPTFORGE_LLM_API_KEY": "sk-test-llm-secret-1234567890",
        "PPTFORGE_LLM_MODEL": "llm",
    }
    with pytest.raises(CriticError) as exc_info:
        VLMVisualCritic.from_env(env=env)
    assert exc_info.value.code == "vlm_not_configured"
    assert "PPTFORGE_VISION_BASE_URL" in str(exc_info.value)
    assert "sk-test-llm-secret" not in str(exc_info.value)
    with pytest.raises(CriticError) as missing_key:
        VLMVisualCritic.from_env(
            env={
                "PPTFORGE_VISION_BASE_URL": "https://example.invalid/v1",
                "PPTFORGE_VISION_MODEL": "m",
            }
        )
    assert missing_key.value.code == "vlm_not_configured"
    assert "PPTFORGE_VISION_API_KEY" in str(missing_key.value)
    with pytest.raises(CriticError) as bad_url:
        VLMVisualCritic.from_env(
            env={
                "PPTFORGE_VISION_BASE_URL": "ftp://example.invalid/v1",
                "PPTFORGE_VISION_API_KEY": "sk-test-vlm-secret-1234567890",
                "PPTFORGE_VISION_MODEL": "m",
            }
        )
    assert bad_url.value.code == "vlm_not_configured"
    local_no_key = VLMVisualCritic.from_env(
        env={
            "PPTFORGE_VISION_BASE_URL": "http://127.0.0.1:9/v1",
            "PPTFORGE_VISION_MODEL": "m",
        }
    )
    assert local_no_key.name == "vlm_visual"



def test_vlm_https_enforced_for_non_loopback_and_loopback_http_allowed(
    tmp_path: Path,
) -> None:
    secret = "sk-test-vlm-secret-1234567890"
    calls: list[tuple[str, str | None]] = []

    def transport(
        url: str,
        headers: dict[str, str],
        body: bytes,
        *,
        timeout: float,
        max_response_bytes: int,
    ) -> tuple[int, bytes]:
        calls.append((url, headers.get("Authorization")))
        return 200, _envelope(json.dumps(_vlm_payload()))

    with pytest.raises(CriticError) as exc_http:
        VLMVisualCritic(
            base_url="http://api.example.com/v1",
            api_key=secret,
            model="mock",
            transport=transport,
        )
    assert exc_http.value.code == "vlm_not_configured"
    assert "https" in str(exc_http.value)
    assert secret not in str(exc_http.value)
    assert calls == []

    with pytest.raises(CriticError) as exc_env_http:
        VLMVisualCritic.from_env(
            env={
                "PPTFORGE_VISION_BASE_URL": "http://api.example.com/v1",
                "PPTFORGE_VISION_API_KEY": secret,
                "PPTFORGE_VISION_MODEL": "mock",
            }
        )
    assert exc_env_http.value.code == "vlm_not_configured"
    assert "https" in str(exc_env_http.value)

    request, _ = _vlm_request(tmp_path)
    https = VLMVisualCritic(
        base_url="https://api.example.com/v1",
        api_key=secret,
        model="mock",
        transport=transport,
    )
    result = https.critique(request)
    assert result.dimension_scores == dict(VALID_PAYLOAD_DIMS)
    assert calls and calls[0][0].startswith("https://api.example.com/v1/")
    assert calls[0][1] == f"Bearer {secret}"

    for host in ("127.0.0.1", "localhost", "[::1]"):
        calls.clear()
        local = VLMVisualCritic(
            base_url=f"http://{host}:9/v1",
            api_key=secret,
            model="mock",
            max_retries=0,
            retry_backoff=0.0,
            transport=transport,
        )
        local_result = local.critique(request)
        assert calls and calls[0][0].startswith(f"http://{host}:9/v1/")
        assert calls[0][1] == f"Bearer {secret}"
        assert local_result.dimension_scores == dict(VALID_PAYLOAD_DIMS)


def test_vlm_summary_metadata_contract_and_normalize(tmp_path: Path) -> None:
    request, _ = _vlm_request(tmp_path)
    calls: list[bytes] = []
    payload = _vlm_payload(
        summary="一句话结论",
        metadata={"source": "mock", "nested": {"ok": True}},
    )
    result = _make_critic(
        json.dumps(payload, ensure_ascii=False), calls=calls
    ).critique(request)
    assert result.backend.metadata["summary"] == "一句话结论"
    assert result.backend.metadata["response_metadata"]["source"] == "mock"
    assert result.backend.metadata["response_metadata"]["nested"]["ok"] is True
    sent = json.loads(calls[0].decode("utf-8"))
    system_text = sent["messages"][0]["content"]
    assert '"summary"' in system_text
    assert '"metadata"' in system_text

    for bad_payload in (
        _vlm_payload(summary=123),
        _vlm_payload(metadata=["not-object"]),
    ):
        with pytest.raises(CriticError) as bad:
            _make_critic(json.dumps(bad_payload)).critique(request)
        assert bad.value.code == "vlm_invalid_response"


def test_vlm_redacts_all_free_text_output_fields(tmp_path: Path) -> None:
    request, _ = _vlm_request(tmp_path)
    secret = "sk-test-vlm-secret-1234567890"
    payload = _vlm_payload(
        findings=[
            _vlm_finding(
                message=f"问题 /home/alice/private.txt token=supersecret123456 {secret}",
                evidence="C:\\Users\\alice\\evidence.txt Bearer abcdefghijklmnopqrstuv",
                actionable_fix="清理 ~/.ssh/id_rsa 与 token=fixsecret123456",
                element="p1-/home/alice/element",
            )
        ],
        needs_human=True,
        needs_human_reasons=["人工确认 /home/alice/needs.md token=reasonsecret123456"],
        summary=f"总结 /home/alice/summary.md {secret}",
        metadata={
            "trace": "/home/alice/trace.json",
            "nested": {"token": "metasecret123456"},
            "api_key": "plainkeyvalue",
        },
    )
    result = _make_critic(
        json.dumps(payload, ensure_ascii=False)
    ).critique(request)
    leaked_values = (
        "/home/alice",
        "C:\\Users\\alice",
        "alice",
        "supersecret123456",
        secret,
        "id_rsa",
        "reasonsecret123456",
        "metasecret123456",
        "plainkeyvalue",
        "fixsecret123456",
    )
    blob = json.dumps(result.to_dict(), ensure_ascii=False)
    for leaked in leaked_values:
        assert leaked not in blob
    assert "<redacted-path>" in result.findings[0].message
    assert "<redacted-secret>" in result.findings[0].message
    assert result.findings[0].element is not None
    assert "alice" not in result.findings[0].element
    assert result.needs_human_reasons
    assert "<redacted-path>" in result.needs_human_reasons[0]
    assert result.backend.metadata["summary"].startswith("总结 <redacted-path>")
    assert result.backend.metadata["response_metadata"]["nested"]["token"] == (
        "<redacted-secret>"
    )

    deck = _native_deck(tmp_path, name="vlm-redact.pptx")
    good = _good_png(tmp_path / "vlm-redact.png")
    review = review_deck(
        deck,
        renders=[good, good],
        critic=_make_critic(json.dumps(payload, ensure_ascii=False)),
    )
    assert review.verdict == "needs_human"
    emitted = review.to_json() + render_critique_markdown(review)
    for leaked in leaked_values:
        assert leaked not in emitted

def test_cli_legacy_review_spec_unchanged(capsys) -> None:
    rc, out, err = _run_cli(capsys, ["review", str(SAMPLE_SPEC), "--json"])
    assert rc == 0, err
    payload = json.loads(out)
    assert payload["ok"] is True
    assert "findings" in payload


def test_cli_review_no_render_outputs_report_markdown_json_and_no_path_leaks(
    tmp_path: Path, capsys
) -> None:
    deck = _native_deck(tmp_path, name="cli-deck.pptx")
    before = _sha(deck)
    report = tmp_path / "design-review.json"
    markdown = tmp_path / "critique.md"
    rc, out, err = _run_cli(
        capsys,
        [
            "review",
            str(deck),
            "--no-render",
            "--profile",
            "consulting",
            "--critic",
            "heuristic",
            "--report",
            str(report),
            "--markdown",
            str(markdown),
            "--json",
        ],
    )
    assert rc == 2
    assert err == ""
    payload = json.loads(out)
    assert payload["verdict"] == "needs_human"
    assert payload["profile_id"] == "consulting"
    assert payload["appendix"]["editability"]["ok"] is True
    assert payload["appendix"]["render"]["rendered"] is False
    assert payload["appendix"]["semantic_gate"] == {
        "required": False,
        "ok": True,
        "issues": [],
    }
    assert report.is_file() and markdown.is_file()
    loaded = load_review_json(report)
    assert loaded.verdict == "needs_human"
    assert loaded.appendix is not None
    assert str(tmp_path) not in report.read_text(encoding="utf-8")
    md_text = markdown.read_text(encoding="utf-8")
    assert str(tmp_path) not in md_text
    assert "# 设计评审报告" in md_text
    assert "可编辑语义门" in md_text
    assert _sha(deck) == before


def test_cli_review_json_stdout_and_error_contract_without_implicit_files(
    tmp_path: Path, capsys, monkeypatch
) -> None:
    monkeypatch.chdir(tmp_path)
    deck = _native_deck(tmp_path, name="contract-deck.pptx")
    before = sorted(path.name for path in tmp_path.iterdir())
    rc, out, err = _run_cli(
        capsys, ["review", str(deck), "--no-render", "--json"]
    )
    assert rc == 2
    assert err == ""
    assert out.strip().startswith("{") and out.strip().endswith("}")
    payload = json.loads(out)
    assert payload["verdict"] == "needs_human"
    assert payload["appendix"]["render"]["rendered"] is False
    after = sorted(path.name for path in tmp_path.iterdir())
    assert after == before
    assert not (tmp_path / "design-review.json").exists()
    assert not (tmp_path / "critique.md").exists()

    rc, out, err = _run_cli(
        capsys,
        ["review", str(deck), "--no-render", "--profile", "unknown-profile"],
    )
    assert rc == 2
    assert out == ""
    assert err.startswith("错误：")
    assert "Traceback" not in err
    assert sorted(path.name for path in tmp_path.iterdir()) == before

def test_cli_review_pass_via_replay_exit_zero_and_binding(tmp_path: Path, capsys) -> None:
    deck = _native_deck(tmp_path, name="replay-deck.pptx")
    replay = tmp_path / "replay.json"
    replay.write_text(
        json.dumps(_vlm_payload(input_sha256=_sha(deck)), ensure_ascii=False),
        encoding="utf-8",
    )
    report = tmp_path / "design-review.json"
    markdown = tmp_path / "critique.md"
    rc, out, err = _run_cli(
        capsys,
        [
            "review",
            str(deck),
            "--critic",
            "replay",
            "--replay",
            str(replay),
            "--profile",
            "consulting",
            "--report",
            str(report),
            "--markdown",
            str(markdown),
            "--json",
        ],
    )
    assert rc == 0, err
    payload = json.loads(out)
    assert payload["verdict"] == "pass"
    assert payload["appendix"]["critic"] == "replay"
    assert payload["appendix"]["render"]["rendered"] is False
    assert report.is_file() and markdown.is_file()
    assert load_review_json(report).verdict == "pass"
    assert str(tmp_path) not in report.read_text(encoding="utf-8")
    assert "结果" not in out or payload["verdict"] == "pass"


def test_cli_review_render_dir_contact_sheet_and_dpi(
    tmp_path: Path, capsys, monkeypatch
) -> None:
    deck = _native_deck(tmp_path, name="render-cli.pptx")
    before = _sha(deck)
    seen_dpi: list[int] = []

    def fake_preview(pptx, out_dir=None, *, dpi=110):
        seen_dpi.append(dpi)
        out = Path(out_dir)
        out.mkdir(parents=True, exist_ok=True)
        count = len(Presentation(str(pptx)).slides)
        return [_good_png(out / f"slide-{page}.png") for page in range(1, count + 1)]

    monkeypatch.setattr(render_module, "preview_pptx", fake_preview)
    render_dir = tmp_path / "render"
    report = tmp_path / "design-review.json"
    markdown = tmp_path / "critique.md"
    rc, out, err = _run_cli(
        capsys,
        [
            "review",
            str(deck),
            "--render-dir",
            str(render_dir),
            "--dpi",
            "150",
            "--report",
            str(report),
            "--markdown",
            str(markdown),
        ],
    )
    assert rc == 2
    assert err == ""
    assert seen_dpi == [150]
    assert sorted(path.name for path in render_dir.iterdir()) == [
        "contact-sheet.png",
        "slide-1.png",
        "slide-2.png",
    ]
    payload = json.loads(report.read_text(encoding="utf-8"))
    render_info = payload["appendix"]["render"]
    assert render_info["rendered"] is True
    assert render_info["persisted"] is True
    assert render_info["dpi"] == 150
    assert render_info["pages"] == [1, 2]
    assert render_info["files"] == [
        "render/slide-1.png",
        "render/slide-2.png",
    ]
    assert render_info["contact_sheet"] == "render/contact-sheet.png"
    assert (report.parent / render_info["contact_sheet"]).is_file()
    md_text = markdown.read_text(encoding="utf-8")
    assert "contact-sheet.png" in md_text
    assert "render/contact-sheet.png" in md_text
    assert str(tmp_path) not in report.read_text(encoding="utf-8")
    assert str(tmp_path) not in md_text
    assert _sha(deck) == before


def test_cli_review_vlm_mock_success_and_secret_redaction(
    tmp_path: Path, capsys, monkeypatch
) -> None:
    deck = _native_deck(tmp_path, name="vlm-cli.pptx")
    secret = "sk-test-vlm-cli-secret-1234567890"

    def fake_preview(pptx, out_dir=None, *, dpi=110):
        out = Path(out_dir)
        out.mkdir(parents=True, exist_ok=True)
        count = len(Presentation(str(pptx)).slides)
        return [_good_png(out / f"slide-{page}.png") for page in range(1, count + 1)]

    monkeypatch.setattr(render_module, "preview_pptx", fake_preview)
    with _VLMServer() as server:
        server.content = json.dumps(
            _vlm_payload(
                findings=[
                    _vlm_finding(
                        message=f"见 /home/alice/secret.txt token=supersecret123456 {secret}",
                        evidence="C:\\Users\\alice\\evidence.txt",
                        actionable_fix="清理 /home/alice/fix.txt token=fixsecret123456",
                        element="p1-/home/alice/element",
                    )
                ],
                summary="总结 /home/alice/summary.md token=summarysecret123456",
                metadata={"trace": "/home/alice/trace.json", "token": "metasecret123456"},
            ),
            ensure_ascii=False,
        )
        monkeypatch.setenv("PPTFORGE_VISION_BASE_URL", server.base_url)
        monkeypatch.setenv("PPTFORGE_VISION_API_KEY", secret)
        monkeypatch.setenv("PPTFORGE_VISION_MODEL", "mock-vision")
        report = tmp_path / "design-review.json"
        markdown = tmp_path / "critique.md"
        rc, out, err = _run_cli(
            capsys,
            [
                "review",
                str(deck),
                "--critic",
                "vlm",
                "--report",
                str(report),
                "--markdown",
                str(markdown),
                "--json",
            ],
        )
        assert rc == 0, err
        payload = json.loads(out)
        assert payload["verdict"] == "pass"
        assert payload["backend"]["kind"] == "vlm"
        assert payload["appendix"]["critic"] == "vlm"
        assert len(server.requests) == 1
        assert server.requests[0]["headers"]["authorization"] == f"Bearer {secret}"
        text = (
            out
            + report.read_text(encoding="utf-8")
            + markdown.read_text(encoding="utf-8")
        )
        for leaked in (
            secret,
            "/home/alice",
            "C:\\Users\\alice",
            "alice",
            "supersecret123456",
            "fixsecret123456",
            "summarysecret123456",
            "metasecret123456",
        ):
            assert leaked not in text
        assert server.base_url not in text
        assert str(tmp_path) not in text


def test_cli_review_errors_no_report_overwrite_and_path_safety(
    tmp_path: Path, capsys, monkeypatch
) -> None:
    deck = _native_deck(tmp_path, name="err-deck.pptx")
    before = _sha(deck)
    report = tmp_path / "design-review.json"
    markdown = tmp_path / "critique.md"
    report.write_text("OLD-REPORT", encoding="utf-8")
    markdown.write_text("OLD-MD", encoding="utf-8")

    rc, _, err = _run_cli(capsys, ["review", str(deck), "--no-render", "--profile", "nope"])
    assert rc == 2 and err.startswith("错误：") and "profile" in err
    assert report.read_text(encoding="utf-8") == "OLD-REPORT"
    assert markdown.read_text(encoding="utf-8") == "OLD-MD"

    rc, _, err = _run_cli(
        capsys, ["review", str(tmp_path / "missing.pptx"), "--no-render", "--report", str(report)]
    )
    assert rc == 2 and err.startswith("错误：")
    assert report.read_text(encoding="utf-8") == "OLD-REPORT"

    rc, _, err = _run_cli(capsys, ["review", str(deck), "--no-render", "--critic", "replay"])
    assert rc == 2 and err.startswith("错误：") and "--replay" in err
    assert report.read_text(encoding="utf-8") == "OLD-REPORT"

    rc, _, err = _run_cli(
        capsys,
        ["review", str(deck), "--no-render", "--replay", str(tmp_path / "r.json")],
    )
    assert rc == 2 and err.startswith("错误：") and "replay" in err
    assert report.read_text(encoding="utf-8") == "OLD-REPORT"

    rc, _, err = _run_cli(
        capsys,
        ["review", str(deck), "--no-render", "--render-dir", str(tmp_path / "r")],
    )
    assert rc == 2 and err.startswith("错误：")

    rc, _, err = _run_cli(
        capsys,
        ["review", str(deck), "--no-render", "--report", str(deck)],
    )
    assert rc == 2 and err.startswith("错误：")
    assert _sha(deck) == before

    rc, _, err = _run_cli(
        capsys,
        ["review", str(deck), "--no-render", "--report", str(tmp_path)],
    )
    assert rc == 2 and err.startswith("错误：")

    def unavailable(*_args, **_kwargs):
        raise PreviewUnavailableError("未找到 LibreOffice/soffice，无法执行渲染预览与视觉门")

    monkeypatch.setattr(render_module, "preview_pptx", unavailable)
    rc, _, err = _run_cli(
        capsys,
        ["review", str(deck), "--report", str(report), "--markdown", str(markdown)],
    )
    assert rc == 2 and err.startswith("错误：") and "soffice" in err
    assert report.read_text(encoding="utf-8") == "OLD-REPORT"
    assert markdown.read_text(encoding="utf-8") == "OLD-MD"

    monkeypatch.delenv("PPTFORGE_VISION_BASE_URL", raising=False)
    monkeypatch.delenv("PPTFORGE_VISION_API_KEY", raising=False)
    monkeypatch.delenv("PPTFORGE_VISION_MODEL", raising=False)
    monkeypatch.delenv("PPTFORGE_LLM_BASE_URL", raising=False)
    monkeypatch.delenv("PPTFORGE_LLM_API_KEY", raising=False)
    monkeypatch.delenv("PPTFORGE_LLM_MODEL", raising=False)
    rc, _, err = _run_cli(
        capsys,
        ["review", str(deck), "--critic", "vlm", "--report", str(report)],
    )
    assert rc == 2 and err.startswith("错误：") and "PPTFORGE_VISION" in err
    assert report.read_text(encoding="utf-8") == "OLD-REPORT"


def test_cli_review_atomic_write_failure_preserves_existing(
    tmp_path: Path, capsys, monkeypatch
) -> None:
    deck = _native_deck(tmp_path, name="atomic.pptx")
    report = tmp_path / "design-review.json"
    markdown = tmp_path / "critique.md"
    report.write_text("OLD-REPORT", encoding="utf-8")
    markdown.write_text("OLD-MD", encoding="utf-8")

    def boom(*_args, **_kwargs):
        raise OSError("disk full")

    monkeypatch.setattr(cli.os, "replace", boom)
    rc, _, err = _run_cli(
        capsys,
        [
            "review",
            str(deck),
            "--no-render",
            "--report",
            str(report),
            "--markdown",
            str(markdown),
        ],
    )
    assert rc == 2 and err.startswith("错误：")
    assert report.read_text(encoding="utf-8") == "OLD-REPORT"
    assert markdown.read_text(encoding="utf-8") == "OLD-MD"
    leftovers = [path.name for path in tmp_path.iterdir() if path.name.endswith(".tmp")]
    assert leftovers == []



def test_cli_review_parameter_errors_unified_contract(
    tmp_path: Path, capsys
) -> None:
    deck = _native_deck(tmp_path, name="param-contract.pptx")
    report = tmp_path / "design-review.json"
    markdown = tmp_path / "critique.md"
    report.write_text("OLD-REPORT", encoding="utf-8")
    markdown.write_text("OLD-MD", encoding="utf-8")
    base = [
        "review",
        str(deck),
        "--no-render",
        "--report",
        str(report),
        "--markdown",
        str(markdown),
    ]
    cases = [
        (["--dpi", "abc"], "DPI"),
        (["--dpi", "150.5"], "DPI"),
        (["--dpi", ""], "DPI"),
        (["--dpi", "71"], "DPI"),
        (["--dpi", "301"], "DPI"),
        (["--dpi", "-5"], "DPI"),
        (["--min-native-ratio", "abc"], "--min-native-ratio"),
        (["--min-native-ratio", "nan"], "--min-native-ratio"),
        (["--min-native-ratio", "inf"], "--min-native-ratio"),
        (["--min-native-ratio", "1.5"], "--min-native-ratio"),
        (["--min-native-ratio", "-0.1"], "--min-native-ratio"),
        (["--min-native-ratio", ""], "--min-native-ratio"),
        (["--profile", "unknown-profile"], "profile"),
        (["--critic", "unknown-critic"], "--critic"),
    ]
    for extra, needle in cases:
        rc, out, err = _run_cli(capsys, base + extra)
        assert rc == 2, extra
        assert out == "", extra
        assert err.startswith("错误："), (extra, err)
        assert needle in err, (extra, err)
        assert "Traceback" not in err, extra
        assert "usage:" not in err, extra
        assert report.read_text(encoding="utf-8") == "OLD-REPORT"
        assert markdown.read_text(encoding="utf-8") == "OLD-MD"
    assert [path.name for path in tmp_path.iterdir() if path.name.endswith(".tmp")] == []

def test_cli_review_semantic_gate_flags_and_force_fail(tmp_path: Path, capsys) -> None:
    image_only = _image_only_deck(tmp_path)
    report = tmp_path / "editable-review.json"
    rc, out, _ = _run_cli(
        capsys,
        [
            "review",
            str(image_only),
            "--no-render",
            "--require-editable",
            "--report",
            str(report),
        ],
    )
    assert rc == 2
    assert "未通过" in out
    payload = json.loads(report.read_text(encoding="utf-8"))
    assert payload["verdict"] == "fail"
    assert payload["appendix"]["semantic_gate"]["required"] is True
    assert payload["appendix"]["semantic_gate"]["ok"] is False
    assert payload["appendix"]["editability"]["ok"] is False
    issues = payload["appendix"]["editability"]["issues"]
    assert any("min_native_object_ratio" in issue for issue in issues)
    assert any("可编辑语义门未通过" in reason for reason in payload["needs_human_reasons"])

    native = _native_deck(tmp_path, name="editable-native.pptx")
    report_native = tmp_path / "native-review.json"
    rc, out, err = _run_cli(
        capsys,
        [
            "review",
            str(native),
            "--no-render",
            "--native-mode",
            "--min-native-ratio",
            "0.9",
            "--report",
            str(report_native),
        ],
    )
    assert rc == 2
    assert err == ""
    native_payload = json.loads(report_native.read_text(encoding="utf-8"))
    assert native_payload["appendix"]["semantic_gate"]["required"] is True
    assert native_payload["appendix"]["semantic_gate"]["ok"] is True
    policy = native_payload["appendix"]["editability"]["policy"]
    assert policy["min_native_object_ratio"] == 0.9
    assert policy["require_notes"] is True

    rc, _, err = _run_cli(
        capsys,
        ["review", str(native), "--no-render", "--min-native-ratio", "1.5"],
    )
    assert rc == 2 and err.startswith("错误：")



def test_editability_resolves_inherited_font_sizes(tmp_path: Path) -> None:
    master_small = _placeholder_slide_deck(
        tmp_path, name="master-small.pptx", master_size=900
    )
    master_report = evaluate_editability(master_small)
    assert not master_report.ok
    assert master_report.font_runs_missing_size == 0
    assert master_report.min_font_pt == 9.0
    assert master_report.below_min_font_runs >= 1
    assert not master_report.checks["min_font_pt"]["ok"]
    assert master_report.checks["require_font_family"]["ok"]
    assert master_report.checks["min_native_object_ratio"]["ok"]

    layout_small = _placeholder_slide_deck(
        tmp_path, name="layout-small.pptx", layout_size=900
    )
    layout_report = evaluate_editability(layout_small)
    assert not layout_report.ok
    assert layout_report.font_runs_missing_size == 0
    assert layout_report.min_font_pt == 9.0
    assert not layout_report.checks["min_font_pt"]["ok"]

    default_small = _textbox_default_style_deck(
        tmp_path, name="default-small.pptx", default_size=900
    )
    default_report = evaluate_editability(default_small)
    assert not default_report.ok
    assert default_report.font_runs_missing_size == 0
    assert default_report.min_font_pt == 9.0
    assert not default_report.checks["min_font_pt"]["ok"]

    explicit_ok = _placeholder_slide_deck(
        tmp_path,
        name="explicit-body.pptx",
        master_size=900,
        explicit_body_pt=18.0,
    )
    ok_report = evaluate_editability(explicit_ok)
    assert ok_report.ok
    assert ok_report.font_runs_missing_size == 0
    assert ok_report.min_font_pt == 18.0
    assert ok_report.checks["min_font_pt"]["ok"]

    unresolved = _textbox_default_style_deck(
        tmp_path, name="default-missing.pptx", remove_default_style=True
    )
    unresolved_report = evaluate_editability(unresolved)
    assert not unresolved_report.ok
    assert unresolved_report.font_runs == 1
    assert unresolved_report.font_runs_missing_size == 1
    assert unresolved_report.runs_missing_size == 1
    assert unresolved_report.min_font_pt is None
    assert not unresolved_report.checks["min_font_pt"]["ok"]
    assert unresolved_report.checks["min_font_pt"]["font_runs_missing_size"] == 1


def test_editability_adapter_hook_fonts_and_notes_pages() -> None:
    base = _adapter_report_base()
    yahei = editability_from_adapter_report(base)
    assert yahei.ok
    assert yahei.checks["require_font_family"]["ok"] is True
    assert yahei.font_family_violations == 0
    assert yahei.fonts == ["Microsoft YaHei"]
    assert yahei.missing_notes_pages == []

    require_notes = GatePolicy(require_notes=True)
    no_pages = editability_from_adapter_report(base, require_notes)
    assert no_pages.missing_notes_pages == []
    assert not no_pages.checks["require_notes"]["ok"]
    assert no_pages.checks["require_notes"]["missing_pages"] == []

    partial = dict(base, notes_pages=[2])
    partial_report = editability_from_adapter_report(partial, require_notes)
    assert partial_report.missing_notes_pages == [1, 3]
    assert partial_report.checks["require_notes"]["missing_pages"] == [1, 3]
    assert not partial_report.checks["require_notes"]["ok"]

    explicit_missing = dict(base, missing_notes_pages=[1, 3])
    assert (
        editability_from_adapter_report(explicit_missing, require_notes).missing_notes_pages
        == [1, 3]
    )
    by_page = dict(base, notes_by_page={1: "note", 2: "", 3: "  "})
    assert (
        editability_from_adapter_report(by_page, require_notes).missing_notes_pages
        == [2, 3]
    )

    arial = editability_from_adapter_report(dict(base, font_family="Arial"))
    assert not arial.checks["require_font_family"]["ok"]
    assert not arial.ok
    assert arial.font_family_violations == 10
    assert arial.font_family == "Arial"

    arial_list = dict(base)
    arial_list.pop("font_family")
    arial_list["fonts"] = ["Arial"]
    arial_list_report = editability_from_adapter_report(arial_list)
    assert not arial_list_report.checks["require_font_family"]["ok"]
    assert arial_list_report.fonts == ["Arial"]

    missing_font = dict(base)
    missing_font.pop("font_family")
    missing_report = editability_from_adapter_report(missing_font)
    assert not missing_report.checks["require_font_family"]["ok"]
    assert missing_report.font_family == ""
    assert missing_report.fonts == []
    assert missing_report.font_family_violations == 10

    mixed = dict(base, font_family="Microsoft YaHei", fonts=["Arial"])
    mixed_report = editability_from_adapter_report(mixed)
    assert not mixed_report.checks["require_font_family"]["ok"]

    zero_native = dict(
        base,
        native_object_count=0,
        total_object_count=10,
        native_object_ratio=0.0,
        min_native_object_ratio=0.0,
    )
    zero_report = editability_from_adapter_report(zero_native)
    assert zero_report.policy["min_native_object_ratio"] == 0.8
    assert not zero_report.checks["min_native_object_ratio"]["ok"]
    assert not zero_report.ok

    low_ratio = dict(
        base,
        native_object_count=5,
        total_object_count=10,
        native_object_ratio=0.5,
        min_native_object_ratio=0.1,
    )
    low_ratio_report = editability_from_adapter_report(low_ratio)
    assert low_ratio_report.policy["min_native_object_ratio"] == 0.8
    assert not low_ratio_report.checks["min_native_object_ratio"]["ok"]
    assert not low_ratio_report.ok

    low_font = dict(base, min_font_pt=9.0, min_font_policy=9.0)
    low_font_report = editability_from_adapter_report(low_font)
    assert low_font_report.policy["min_font_pt"] == 13.0
    assert low_font_report.min_font_pt == 9.0
    assert not low_font_report.checks["min_font_pt"]["ok"]
    assert not low_font_report.ok

    explicit = editability_from_adapter_report(
        low_font, GatePolicy(min_font_pt=9.0)
    )
    assert explicit.checks["min_font_pt"]["ok"]
    assert explicit.ok

    malformed_cases: list[tuple[str, Any]] = [
        ("native_object_ratio", "not-a-number"),
        ("native_object_ratio", float("nan")),
        ("native_object_ratio", True),
        ("min_font_pt", "18"),
        ("font_runs", "10"),
        ("notes_page_count", True),
        ("notes_chars", {"bad": 1}),
        ("text_shape_count", "many"),
        ("picture_area_ratio", []),
        ("picture_count", "1"),
        ("svg_media_count", "2"),
        ("table_count", 1.5),
        ("theme_style_refs", -1),
        ("external_relationships", "0"),
        ("noncompliant_font_runs", "x"),
    ]
    for key, value in malformed_cases:
        bad = dict(base)
        bad[key] = value
        with pytest.raises(DesignValidationError):
            editability_from_adapter_report(bad)


def test_vlm_rejects_redirects_without_forwarding_authorization(
    tmp_path: Path,
) -> None:
    request, _ = _vlm_request(tmp_path)
    secret = "sk-test-vlm-redirect-secret-1234567890"
    for status in (301, 302, 303, 307, 308):
        with _RedirectServer() as redirect:
            redirect.status = status
            redirect.location = f"http://127.0.0.1:{redirect.port}/redirect-target"
            critic = VLMVisualCritic(
                base_url=redirect.base_url,
                api_key=secret,
                model="mock",
                max_retries=1,
                retry_backoff=0.0,
            )
            with pytest.raises(CriticError) as exc_info:
                critic.critique(request)
            assert exc_info.value.code == "vlm_http_error"
            assert "重定向" in str(exc_info.value)
            assert secret not in str(exc_info.value)
            assert len(redirect.requests) == 1
            assert redirect.requests[0]["path"] == "/v1/chat/completions"
            assert redirect.requests[0]["headers"]["authorization"] == f"Bearer {secret}"

    with _RedirectServer() as redirect, _VLMServer() as target:
        redirect.status = 302
        redirect.location = target.base_url + "/chat/completions"
        critic = VLMVisualCritic(
            base_url=redirect.base_url,
            api_key=secret,
            model="mock",
            max_retries=1,
            retry_backoff=0.0,
        )
        with pytest.raises(CriticError) as cross_info:
            critic.critique(request)
        assert cross_info.value.code == "vlm_http_error"
        assert "重定向" in str(cross_info.value)
        assert len(redirect.requests) == 1
        assert target.requests == []
        assert secret not in str(cross_info.value)

    with _RedirectServer() as redirect, _VLMServer() as target:
        redirect.status = 307
        redirect.location = target.base_url + "/chat/completions"
        critic = VLMVisualCritic(
            base_url=redirect.base_url,
            api_key=secret,
            model="mock",
            max_retries=1,
            retry_backoff=0.0,
        )
        with pytest.raises(CriticError) as cross_307:
            critic.critique(request)
        assert cross_307.value.code == "vlm_http_error"
        assert target.requests == []
        assert secret not in str(cross_307.value)


def test_cli_review_validates_dpi_even_without_render(
    tmp_path: Path, capsys
) -> None:
    deck = _native_deck(tmp_path, name="dpi-deck.pptx")
    report = tmp_path / "design-review.json"
    markdown = tmp_path / "critique.md"
    report.write_text("OLD-REPORT", encoding="utf-8")
    markdown.write_text("OLD-MD", encoding="utf-8")
    for bad in ("71", "0", "301", "-5"):
        rc, _, err = _run_cli(
            capsys,
            [
                "review",
                str(deck),
                "--no-render",
                "--dpi",
                bad,
                "--report",
                str(report),
                "--markdown",
                str(markdown),
            ],
        )
        assert rc == 2
        assert err.startswith("错误：")
        assert "DPI" in err and ("72" in err or "300" in err)
        assert "Traceback" not in err
        assert report.read_text(encoding="utf-8") == "OLD-REPORT"
        assert markdown.read_text(encoding="utf-8") == "OLD-MD"

    for bad in ("abc", "150.5", ""):
        rc, out, err = _run_cli(
            capsys,
            [
                "review",
                str(deck),
                "--no-render",
                "--dpi",
                bad,
                "--report",
                str(report),
                "--markdown",
                str(markdown),
            ],
        )
        assert rc == 2
        assert out == ""
        assert err.startswith("错误：")
        assert "--dpi" in err or "DPI" in err
        assert "Traceback" not in err
        assert report.read_text(encoding="utf-8") == "OLD-REPORT"
        assert markdown.read_text(encoding="utf-8") == "OLD-MD"
    assert [path.name for path in tmp_path.iterdir() if path.name.endswith(".tmp")] == []

    rc, _, err = _run_cli(
        capsys, ["review", str(deck), "--critic", "replay", "--dpi", "10"]
    )
    assert rc == 2 and err.startswith("错误：") and "DPI" in err

    valid_report = tmp_path / "dpi-ok.json"
    rc, _, err = _run_cli(
        capsys,
        [
            "review",
            str(deck),
            "--no-render",
            "--dpi",
            "150",
            "--report",
            str(valid_report),
        ],
    )
    assert rc == 2
    assert err == ""
    payload = json.loads(valid_report.read_text(encoding="utf-8"))
    assert payload["appendix"]["render"]["dpi"] == 150


def test_editability_report_redacts_fonts_checks_issues_and_derived_strings(
    tmp_path: Path,
) -> None:
    secret = "sk-test-editability-secret-1234567890"
    report = EditabilityReport(
        slide_count=1,
        fonts=[
            "/home/alice/secret.ttf",
            secret,
            "C:\\Users\\alice\\font.ttf",
        ],
        font_family="token=fontsecret123456 /home/alice/family.ttf",
        checks={
            "/home/alice/check-key": {
                "ok": False,
                "detail": "路径 /home/alice/check.txt token=checksecret123456",
                "secret_font": secret,
            }
        },
        issues=[f"issue /home/alice/issue.txt token=issuesecret123456 {secret}"],
        external_relationship_targets=[
            "/home/alice/ext.txt token=extsecret123456"
        ],
        policy={"note": "/home/alice/policy.txt token=policysecret123456"},
    )
    leaked_values = (
        "/home/alice",
        "C:\\Users\\alice",
        "alice",
        secret,
        "sk-test-editability",
        "fontsecret123456",
        "checksecret123456",
        "issuesecret123456",
        "extsecret123456",
        "policysecret123456",
    )
    for container in (report.to_dict(), report.to_json()):
        blob = (
            container
            if isinstance(container, str)
            else json.dumps(container, ensure_ascii=False)
        )
        for leaked in leaked_values:
            assert leaked not in blob
    assert "alice" not in report.font_family
    assert all("alice" not in font for font in report.fonts)
    assert all("alice" not in issue for issue in report.issues)
    assert all("alice" not in target for target in report.external_relationship_targets)
    assert "<redacted-path>" in report.to_json()
    assert "<redacted-secret>" in report.to_json()
    assert EditabilityReport.model_validate_json(report.to_json()) == report

    deck = _native_deck(tmp_path, name="redact-font.pptx")
    prs = Presentation(str(deck))
    mutated = False
    for shape in prs.slides[0].shapes:
        if not shape.has_text_frame:
            continue
        for paragraph in shape.text_frame.paragraphs:
            for run in paragraph.runs:
                if not run.text:
                    continue
                run.font.name = "/home/alice/secret-font.ttf"
                r_pr = run._r.get_or_add_rPr()
                for tag in ("ea", "cs"):
                    child = r_pr.find(qn(f"a:{tag}"))
                    if child is not None:
                        child.set("typeface", secret)
                mutated = True
                break
            if mutated:
                break
        if mutated:
            break
    assert mutated
    redacted_path = tmp_path / "redact-font-saved.pptx"
    prs.save(str(redacted_path))
    derived = evaluate_editability(redacted_path)
    derived_text = derived.to_json()
    for leaked in ("/home/alice", "alice", secret):
        assert leaked not in derived_text
    assert all("alice" not in font for font in derived.fonts)
    assert all(secret not in font for font in derived.fonts)
    assert "<redacted" in derived_text

def test_critique_markdown_renders_appendix_and_sanitizes_paths(tmp_path: Path) -> None:
    deck = _native_deck(tmp_path, name="md.pptx")
    good = _good_png(tmp_path / "md-page.png")
    review = review_deck(deck, renders=[good, good], profile="consulting")
    editability = evaluate_editability(deck)
    appendix = {
        "critic": "heuristic",
        "editability": editability.to_dict(),
        "render": {
            "rendered": True,
            "dpi": 110,
            "pages": [1, 2],
            "files": ["slide-1.png", "slide-2.png"],
            "contact_sheet": "contact-sheet.png",
            "persisted": True,
        },
        "semantic_gate": {"required": False, "ok": editability.ok, "issues": []},
    }
    final = attach_review_appendix(review, appendix)
    md = render_critique_markdown(final, contact_sheet_path="render/contact-sheet.png")
    assert "# 设计评审报告" in md
    assert "render/contact-sheet.png" in md
    assert "可编辑语义门" in md
    assert str(tmp_path) not in md
    assert "/home/" not in md
    assert "timestamp" not in final.to_json()
    assert final.appendix is not None
    assert final.__class__.model_validate_json(final.to_json()) == final
