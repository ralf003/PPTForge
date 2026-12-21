"""RF-001 regression: template/source base preservation and slide stripping."""

from __future__ import annotations

import hashlib
import zipfile
from pathlib import Path

import pytest

from pptforge.engine.renderer import render_deck
from pptforge.gates.ooxml import validate_pptx_package
from pptforge.models import Deck, Page
from pptforge.refine.ooxml import (
    add_slide_with_layout,
    find_layout,
    get_layout,
    list_layouts,
    load_template_base,
    save_presentation,
    strip_slides,
)


def _pptx(tmp_path: Path, name: str = "source.pptx") -> Path:
    deck = Deck(title="template-base", pages=[Page(role="cover", title="封面", note="封面备注")])
    return render_deck(deck, tmp_path / name)


def _sha(path: Path) -> str:
    return hashlib.sha256(path.read_bytes()).hexdigest()


def test_load_source_base_and_layouts(tmp_path: Path) -> None:
    src = _pptx(tmp_path)
    base = load_template_base(src)
    assert base.origin == "source"
    assert base.path == src.resolve()
    assert len(base.presentation.slides) == 1
    layouts = list_layouts(base.presentation)
    assert len(layouts) >= 11
    assert any(layout.name == "Blank" for layout in layouts)
    assert any(layout.placeholders for layout in layouts)
    assert [layout.index for layout in layouts] == list(range(len(layouts)))
    blank = find_layout(base.presentation, name="blank")
    assert blank.name == "Blank"
    assert get_layout(base.presentation, blank).name == "Blank"
    assert find_layout(base.presentation, index=blank.index) == blank


def test_load_prefers_template_over_source(tmp_path: Path) -> None:
    src = _pptx(tmp_path, "src.pptx")
    tpl = _pptx(tmp_path, "tpl.pptx")
    base = load_template_base(src, template=tpl)
    assert base.origin == "template"
    assert base.path == tpl.resolve()


def test_load_errors(tmp_path: Path) -> None:
    with pytest.raises(FileNotFoundError):
        load_template_base(tmp_path / "missing.pptx")
    src = _pptx(tmp_path)
    with pytest.raises(FileNotFoundError):
        load_template_base(src, template=tmp_path / "missing-tpl.pptx")
    bad = tmp_path / "bad.pptx"
    bad.write_text("not a pptx", encoding="utf-8")
    with pytest.raises(ValueError):
        load_template_base(bad)


def test_strip_and_rebuild_preserves_theme_master_layout(tmp_path: Path) -> None:
    src = _pptx(tmp_path)
    before_hash = _sha(src)
    base = load_template_base(src)
    removed = strip_slides(base.presentation)
    assert removed == 1
    assert len(base.presentation.slides) == 0

    blank = find_layout(base.presentation, name="Blank")
    slide = add_slide_with_layout(base.presentation, blank)
    box = slide.shapes.add_textbox(100000, 100000, 3000000, 500000)
    box.text_frame.text = "Refined"
    out = save_presentation(base.presentation, tmp_path / "out" / "rebuilt.pptx")

    assert _sha(src) == before_hash
    assert validate_pptx_package(out).ok
    with zipfile.ZipFile(out) as zf:
        names = zf.namelist()
        assert "ppt/theme/theme1.xml" in names
        assert any(n.startswith("ppt/slideMasters/slideMaster") for n in names)
        assert sum(
            n.startswith("ppt/slideLayouts/slideLayout") and n.endswith(".xml")
            for n in names
        ) >= 11
        slides = [
            n for n in names if n.startswith("ppt/slides/slide") and n.endswith(".xml")
        ]
        assert slides == ["ppt/slides/slide1.xml"]
        theme_xml = zf.read("ppt/theme/theme1.xml").decode("utf-8")
        assert "Microsoft YaHei" in theme_xml


def test_find_layout_errors(tmp_path: Path) -> None:
    base = load_template_base(_pptx(tmp_path))
    with pytest.raises(KeyError):
        find_layout(base.presentation, name="does-not-exist")
    with pytest.raises(KeyError):
        find_layout(base.presentation, index=999)
    with pytest.raises(ValueError):
        find_layout(base.presentation)
