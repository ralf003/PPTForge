"""OOXML 包校验回归：有效包通过、坏 zip/缺部件/悬空关系/安全限制被抓。"""

from __future__ import annotations

import io
import zipfile
from pathlib import Path

from pptforge.engine import bridge
from pptforge.engine.renderer import render_deck
from pptforge.gates import ooxml
from pptforge.gates.checks import GateReport
from pptforge.gates.ooxml import validate_pptx_package
from pptforge.models import Deck, Page

SIMPLE = Deck(title="包校验", pages=[Page(role="cover", title="封面", note="备注")])


def test_valid_pptx_package_passes(tmp_path: Path) -> None:
    out = render_deck(SIMPLE, tmp_path / "ok.pptx")
    report = validate_pptx_package(out)
    assert report.ok, report.issues


def test_non_zip_reports_ooxml001(tmp_path: Path) -> None:
    bad = tmp_path / "bad.pptx"
    bad.write_bytes(b"not a zip")
    report = validate_pptx_package(bad)
    assert any("OOXML001" in issue for issue in report.issues)


def test_missing_required_part_reports_ooxml002(tmp_path: Path) -> None:
    bad = tmp_path / "empty.pptx"
    with zipfile.ZipFile(bad, "w") as zf:
        zf.writestr("placeholder.txt", "x")
    report = validate_pptx_package(bad)
    assert any("OOXML002" in issue for issue in report.issues)


def test_dangling_relationship_reports_ooxml004(tmp_path: Path) -> None:
    out = render_deck(SIMPLE, tmp_path / "base.pptx")
    broken = tmp_path / "broken.pptx"
    with zipfile.ZipFile(out) as src, zipfile.ZipFile(broken, "w") as dst:
        for item in src.infolist():
            data = src.read(item.filename)
            if item.filename == "ppt/slides/_rels/slide1.xml.rels":
                data = data.replace(
                    b"../slideLayouts/slideLayout7.xml",
                    b"../slideLayouts/missing.xml",
                )
            dst.writestr(item, data)
    report = validate_pptx_package(broken)
    assert any("OOXML004" in issue for issue in report.issues)


def test_zip_member_count_limit_reports_ooxml008(monkeypatch, tmp_path: Path) -> None:
    monkeypatch.setattr(ooxml, "MAX_ZIP_MEMBERS", 2)
    bad = tmp_path / "many.pptx"
    with zipfile.ZipFile(bad, "w") as zf:
        zf.writestr("a.txt", "a")
        zf.writestr("b.txt", "b")
        zf.writestr("c.txt", "c")
    report = validate_pptx_package(bad)
    assert any("OOXML008" in issue and "成员数" in issue for issue in report.issues)


def test_zip_unsafe_member_paths_report_ooxml009(tmp_path: Path) -> None:
    out = render_deck(SIMPLE, tmp_path / "base.pptx")
    bad = tmp_path / "unsafe.pptx"
    with zipfile.ZipFile(out) as src, zipfile.ZipFile(bad, "w") as dst:
        for item in src.infolist():
            dst.writestr(item, src.read(item.filename))
        dst.writestr("../evil.txt", "x")
        dst.writestr("/abs.txt", "x")
        dst.writestr("C:/drive.txt", "x")
    report = validate_pptx_package(bad)
    assert sum("OOXML009" in issue for issue in report.issues) >= 3


def test_zip_total_uncompressed_limit(monkeypatch, tmp_path: Path) -> None:
    out = render_deck(SIMPLE, tmp_path / "base.pptx")
    monkeypatch.setattr(ooxml, "MAX_TOTAL_UNCOMPRESSED", 10)
    report = validate_pptx_package(out)
    assert any("OOXML008" in issue and "解压总大小" in issue for issue in report.issues)


def test_zip_single_member_limit(monkeypatch, tmp_path: Path) -> None:
    out = render_deck(SIMPLE, tmp_path / "base.pptx")
    monkeypatch.setattr(ooxml, "MAX_MEMBER_UNCOMPRESSED", 5)
    report = validate_pptx_package(out)
    assert any("OOXML008" in issue and "成员过大" in issue for issue in report.issues)


def test_xml_size_limit(monkeypatch, tmp_path: Path) -> None:
    out = render_deck(SIMPLE, tmp_path / "base.pptx")
    monkeypatch.setattr(ooxml, "MAX_XML_BYTES", 50)
    report = validate_pptx_package(out)
    assert any("OOXML008" in issue and "XML" in issue for issue in report.issues)


def test_oversized_xml_bounded_read_with_dishonest_header() -> None:
    class FakeInfo:
        filename = "ppt/presentation.xml"
        file_size = 1

    class FakeZip:
        def open(self, info, mode="r"):
            del info, mode
            return io.BytesIO(b"x" * 100)

    assert ooxml._read_bounded(FakeZip(), FakeInfo(), 10) is None  # type: ignore[arg-type]


def test_bridge_merges_package_gate_failure(monkeypatch, tmp_path: Path) -> None:
    monkeypatch.setattr(
        bridge,
        "validate_pptx_package",
        lambda _path: GateReport(issues=["[OOXML999] package: 故意违规"]),
    )
    _out, report = bridge.render_deck_with_report(SIMPLE, tmp_path / "gated.pptx")
    assert not report.ok
    assert any("OOXML999" in issue for issue in report.issues)


def _rewrite_pptx(src: Path, dst: Path, edits: dict[str, bytes]) -> None:
    with zipfile.ZipFile(src) as zin, zipfile.ZipFile(dst, "w") as zout:
        for item in zin.infolist():
            data = edits.get(item.filename, zin.read(item.filename))
            zout.writestr(item, data)


def test_malformed_xml_reports_ooxml003(tmp_path: Path) -> None:
    out = render_deck(SIMPLE, tmp_path / "base.pptx")
    bad = tmp_path / "badxml.pptx"
    _rewrite_pptx(out, bad, {"ppt/slides/slide1.xml": b"<broken"})
    report = validate_pptx_package(bad)
    assert any("OOXML003" in issue for issue in report.issues)


def test_duplicate_zip_member_reports_ooxml008(tmp_path: Path) -> None:
    out = render_deck(SIMPLE, tmp_path / "base.pptx")
    dup = tmp_path / "dup.pptx"
    with zipfile.ZipFile(out) as zin, zipfile.ZipFile(dup, "w") as zout:
        for item in zin.infolist():
            zout.writestr(item, zin.read(item.filename))
        zout.writestr("extra.txt", "one")
        zout.writestr("extra.txt", "two")
    report = validate_pptx_package(dup)
    assert any("OOXML008" in issue and "重复成员" in issue for issue in report.issues)


def test_xml_dtd_is_rejected(tmp_path: Path) -> None:
    out = render_deck(SIMPLE, tmp_path / "base.pptx")
    dtd = tmp_path / "dtd.pptx"
    payload = b'<!DOCTYPE foo [<!ENTITY x "y">]><foo>&x;</foo>'
    _rewrite_pptx(out, dtd, {"ppt/presentation.xml": payload})
    report = validate_pptx_package(dtd)
    assert any("OOXML008" in issue and "DTD/ENTITY" in issue for issue in report.issues)


def test_percent_encoded_relationship_target_is_resolved(tmp_path: Path) -> None:
    out = render_deck(SIMPLE, tmp_path / "base.pptx")
    encoded = tmp_path / "encoded.pptx"
    with zipfile.ZipFile(out) as zin, zipfile.ZipFile(encoded, "w") as zout:
        for item in zin.infolist():
            data = zin.read(item.filename)
            if item.filename == "ppt/slides/_rels/slide1.xml.rels":
                data = data.replace(
                    b"../slideLayouts/slideLayout7.xml",
                    b"../slideLayouts/slideLayout%37.xml",
                )
            zout.writestr(item, data)
    report = validate_pptx_package(encoded)
    assert report.ok, report.issues
