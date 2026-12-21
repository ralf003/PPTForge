"""RF-004 regression: template/theme profile extraction and layout matching."""

from __future__ import annotations

import hashlib
import json
import re
import xml.etree.ElementTree as ET
import zipfile
from pathlib import Path

import pytest
from pptx import Presentation
from pptx.util import Inches

from pptforge.gates.ooxml import validate_pptx_package
from pptforge.refine.template import (
    FallbackNote,
    LayoutMatch,
    TemplateProfile,
    load_template_profile,
    match_layout,
)
from pptforge.theme import DEFAULT_THEME, FONT_FAMILY

_A = "http://schemas.openxmlformats.org/drawingml/2006/main"


def _pptx(
    path: Path, *, width_in: float = 10.0, height_in: float = 7.5
) -> Path:
    prs = Presentation()
    prs.slide_width = Inches(width_in)
    prs.slide_height = Inches(height_in)
    prs.slides.add_slide(prs.slide_layouts[6])
    prs.save(str(path))
    return path


def _sha(path: Path) -> str:
    return hashlib.sha256(path.read_bytes()).hexdigest()


def _rewrite_theme(pptx: Path, transform) -> None:
    with zipfile.ZipFile(pptx) as zf:
        infos = zf.infolist()
        payload = {info.filename: zf.read(info.filename) for info in infos}
    theme_names = [
        name
        for name in payload
        if name.startswith("ppt/theme/theme") and name.endswith(".xml")
    ]
    assert theme_names
    payload[theme_names[0]] = transform(payload[theme_names[0]])
    tmp = pptx.with_suffix(".tmp")
    with zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as out:
        for info in infos:
            out.writestr(info, payload[info.filename])
    tmp.replace(pptx)


def _customize_theme(pptx: Path, *, accent1: str, major: str, minor: str) -> None:
    def transform(data: bytes) -> bytes:
        root = ET.fromstring(data)
        ns = {"a": _A}
        clr = root.find(".//a:clrScheme", ns)
        assert clr is not None
        slot = clr.find("a:accent1", ns)
        assert slot is not None
        for child in list(slot):
            slot.remove(child)
        srgb = ET.SubElement(slot, f"{{{_A}}}srgbClr")
        srgb.set("val", accent1)
        font_scheme = root.find(".//a:fontScheme", ns)
        assert font_scheme is not None
        major_latin = font_scheme.find("a:majorFont/a:latin", ns)
        minor_latin = font_scheme.find("a:minorFont/a:latin", ns)
        assert major_latin is not None and minor_latin is not None
        major_latin.set("typeface", major)
        minor_latin.set("typeface", minor)
        return ET.tostring(root, xml_declaration=True, encoding="UTF-8")

    _rewrite_theme(pptx, transform)


def _empty_theme(pptx: Path) -> None:
    payload = (
        f'<a:theme xmlns:a="{_A}" name="Empty"><a:themeElements/></a:theme>'
    ).encode()
    _rewrite_theme(pptx, lambda _data: payload)


def test_source_profile_extracts_theme_and_layouts(tmp_path: Path) -> None:
    src = _pptx(tmp_path / "src.pptx")
    profile = load_template_profile(src)
    assert isinstance(profile, TemplateProfile)
    assert profile.origin == "source"
    assert profile.path == str(src.resolve())
    assert profile.sha256 == _sha(src)
    assert profile.aspect == "4:3"
    assert profile.slide_width_in == pytest.approx(10.0)
    assert profile.slide_height_in == pytest.approx(7.5)
    assert profile.master_count == 1
    assert len(profile.layouts) >= 11
    assert any(layout.name == "Title Slide" for layout in profile.layouts)
    assert profile.fallbacks == []

    theme = profile.theme
    assert theme.source == "source"
    assert theme.theme_part == "ppt/theme/theme1.xml"
    assert {"dk1", "lt1", "dk2", "lt2", "accent1"}.issubset(theme.colors)
    assert all(re.fullmatch(r"[0-9A-F]{6}", value) for value in theme.colors.values())
    assert theme.major_latin
    assert theme.minor_latin
    assert theme.fallback_reason is None


def test_template_priority_and_theme_override(tmp_path: Path) -> None:
    src = _pptx(tmp_path / "src.pptx")
    tpl = _pptx(tmp_path / "tpl.pptx", width_in=13.333, height_in=7.5)
    _customize_theme(tpl, accent1="A1B2C3", major="Template Major", minor="Template Minor")
    src_sha = _sha(src)
    tpl_sha = _sha(tpl)
    profile = load_template_profile(src, template=tpl)
    assert profile.origin == "template"
    assert profile.path == str(tpl.resolve())
    assert profile.sha256 == tpl_sha
    assert profile.aspect == "16:9"
    assert profile.slide_width_in == pytest.approx(13.333, abs=0.01)
    assert profile.theme.source == "template"
    assert profile.theme.colors["accent1"] == "A1B2C3"
    assert profile.theme.major_latin == "Template Major"
    assert profile.theme.minor_latin == "Template Minor"
    assert profile.fallbacks == []
    assert _sha(src) == src_sha and _sha(tpl) == tpl_sha
    assert validate_pptx_package(tpl).ok


def test_unavailable_theme_falls_back_to_default_tokens(tmp_path: Path) -> None:
    src = _pptx(tmp_path / "src.pptx")
    _empty_theme(src)
    profile = load_template_profile(src)
    assert profile.origin == "source"
    assert profile.theme.source == "default"
    assert profile.theme.colors["dk1"] == DEFAULT_THEME.palette.dark
    assert profile.theme.colors["accent1"] == DEFAULT_THEME.palette.blue
    assert profile.theme.major_latin == FONT_FAMILY
    assert profile.theme.fallback_reason == "theme_xml_unavailable"
    assert "RD001" in {note.code for note in profile.fallbacks}
    assert any("默认主题" in note.message for note in profile.fallbacks)
    assert len(profile.layouts) >= 11


def test_unavailable_template_falls_back_to_source_with_note(tmp_path: Path) -> None:
    src = _pptx(tmp_path / "src.pptx")
    bad = tmp_path / "bad.pptx"
    bad.write_text("not a pptx", encoding="utf-8")
    profile = load_template_profile(src, template=bad)
    assert profile.origin == "source"
    assert profile.path == str(src.resolve())
    assert any(
        note.code == "RD001" and "模板不可用" in note.message for note in profile.fallbacks
    )
    with pytest.raises(FileNotFoundError):
        load_template_profile(tmp_path / "missing.pptx")
    with pytest.raises(FileNotFoundError):
        load_template_profile(src, template=tmp_path / "missing.pptx")
    bad_src = tmp_path / "bad-src.pptx"
    bad_src.write_text("not a pptx", encoding="utf-8")
    with pytest.raises(ValueError):
        load_template_profile(bad_src)


def test_aspect_ratio_variants(tmp_path: Path) -> None:
    cases = [
        ("wide.pptx", 13.333, 7.5, "16:9"),
        ("classic.pptx", 10.0, 7.5, "4:3"),
        ("custom.pptx", 12.0, 7.0, "custom"),
    ]
    for name, width_in, height_in, expected in cases:
        profile = load_template_profile(
            _pptx(tmp_path / name, width_in=width_in, height_in=height_in)
        )
        assert profile.aspect == expected, name


def test_layout_match_by_name_role_and_placeholders(tmp_path: Path) -> None:
    profile = load_template_profile(_pptx(tmp_path / "src.pptx"))
    by_name = match_layout(profile, layout_name="Title and Content")
    assert isinstance(by_name, LayoutMatch)
    assert by_name.matched_by == "name"
    assert by_name.layout is not None and by_name.layout.name == "Title and Content"
    assert by_name.fallback_code is None

    lower = match_layout(profile, layout_name="title slide")
    assert lower.layout is not None and lower.layout.name == "Title Slide"

    cover = match_layout(profile, role_hint="cover")
    assert cover.matched_by == "role"
    assert cover.layout is not None and cover.layout.name == "Title Slide"

    section = match_layout(profile, role_hint="section")
    assert section.matched_by == "role"
    assert section.layout is not None and section.layout.name == "Section Header"

    content = match_layout(profile, role_hint="content")
    assert content.matched_by == "role"
    assert content.layout is not None and content.layout.name == "Title and Content"

    summary = match_layout(profile, role_hint="summary")
    assert summary.matched_by == "role"
    assert summary.layout is not None and summary.layout.name == "Title and Content"

    placeholders = match_layout(
        profile, required_placeholders=["CENTER_TITLE", "SUBTITLE"]
    )
    assert placeholders.matched_by == "placeholders"
    assert placeholders.layout is not None
    assert placeholders.layout.name == "Title Slide"


def test_layout_match_fallbacks_are_explicit(tmp_path: Path) -> None:
    profile = load_template_profile(_pptx(tmp_path / "src.pptx"))
    missing_name = match_layout(profile, layout_name="不存在的版式")
    assert missing_name.layout is None
    assert missing_name.matched_by == "fallback"
    assert missing_name.fallback_code == "RD006"
    assert "不存在的版式" in missing_name.reason
    assert missing_name.to_dict()["layout"] is None

    missing_role = match_layout(profile, role_hint="unknown-role")
    assert missing_role.layout is None and missing_role.matched_by == "fallback"

    missing_ph = match_layout(profile, required_placeholders=["NOPE"])
    assert missing_ph.layout is None and missing_ph.fallback_code == "RD006"
    assert "NOPE" in missing_ph.reason

    nothing = match_layout(profile)
    assert nothing.layout is None and "未提供" in nothing.reason


def test_layout_match_falls_through_to_role_and_placeholders(tmp_path: Path) -> None:
    profile = load_template_profile(_pptx(tmp_path / "src.pptx"))
    fallthrough_role = match_layout(
        profile, layout_name="没有这个", role_hint="cover"
    )
    assert fallthrough_role.matched_by == "role"
    assert fallthrough_role.layout is not None
    assert fallthrough_role.layout.name == "Title Slide"

    fallthrough_ph = match_layout(
        profile, layout_name="没有这个", required_placeholders=["CENTER_TITLE"]
    )
    assert fallthrough_ph.matched_by == "placeholders"
    assert fallthrough_ph.layout is not None
    assert fallthrough_ph.layout.name == "Title Slide"


def test_profile_and_match_are_json_serializable(tmp_path: Path) -> None:
    src = _pptx(tmp_path / "src.pptx")
    profile = load_template_profile(src)
    payload = json.loads(json.dumps(profile.to_dict(), ensure_ascii=False))
    assert payload["origin"] == "source"
    assert payload["theme"]["colors"]["accent1"]
    assert payload["layout_count"] == len(payload["layouts"])
    assert payload["layouts"][0]["name"]
    assert "placeholders" in payload["layouts"][0]
    assert payload["fallbacks"] == []

    empty = _pptx(tmp_path / "empty.pptx")
    _empty_theme(empty)
    fallback_payload = json.loads(
        json.dumps(load_template_profile(empty).to_dict(), ensure_ascii=False)
    )
    assert fallback_payload["fallbacks"][0]["code"] == "RD001"
    assert fallback_payload["theme"]["source"] == "default"

    match_payload = match_layout(profile, role_hint="cover").to_dict()
    json.dumps(match_payload, ensure_ascii=False)
    assert match_payload["matched_by"] == "role"
    assert match_payload["layout"]["name"] == "Title Slide"


def test_fallback_note_and_ooxml_gate(tmp_path: Path) -> None:
    note = FallbackNote(code="RD001", message="x", detail="y")
    assert note.to_dict() == {"code": "RD001", "message": "x", "detail": "y"}
    src = _pptx(tmp_path / "src.pptx")
    assert validate_pptx_package(src).ok
    tpl = _pptx(tmp_path / "tpl.pptx", width_in=13.333, height_in=7.5)
    _customize_theme(tpl, accent1="112233", major="M", minor="N")
    assert validate_pptx_package(tpl).ok
