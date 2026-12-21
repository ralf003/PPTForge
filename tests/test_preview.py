"""渲染预览编排回归：假 soffice/pdftoppm 验证参数、失败提示、页序与缺依赖。"""

from __future__ import annotations

import os
from pathlib import Path

import pytest

from pptforge.engine import preview as preview_mod
from pptforge.engine.preview import PreviewUnavailableError, preview_pptx
from pptforge.engine.renderer import render_deck
from pptforge.models import Deck, Page


def _make_exe(path: Path, body: str) -> None:
    path.write_text("#!/usr/bin/env bash\nset -euo pipefail\n" + body, encoding="utf-8")
    path.chmod(0o755)


def _install_fakes(tmp_path: Path, monkeypatch, *, soffice_body: str, pdftoppm_body: str):
    bin_dir = tmp_path / "bin"
    bin_dir.mkdir(exist_ok=True)
    _make_exe(bin_dir / "soffice", soffice_body)
    _make_exe(bin_dir / "pdftoppm", pdftoppm_body)
    monkeypatch.setenv("PATH", str(bin_dir) + os.pathsep + os.environ.get("PATH", ""))
    return bin_dir


def _sample_pptx(tmp_path: Path) -> Path:
    deck = Deck(title="预览", pages=[Page(role="cover", title="封面", note="备注")])
    return render_deck(deck, tmp_path / "deck.pptx")


SOFFICE_OK = r'''
outdir=""
src=""
args=("$@")
while [[ $# -gt 0 ]]; do
  case "$1" in
    --outdir) outdir="$2"; shift 2 ;;
    *.pptx) src="$1"; shift ;;
    *) shift ;;
  esac
done
printf '%s\n' "${args[@]}" > "$outdir/soffice-args.txt"
base="$(basename "$src" .pptx)"
printf 'pdf' > "$outdir/$base.pdf"
'''

PDFTOPPM_OK = r'''
args=("$@")
prefix="${@: -1}"
dir="$(dirname "$prefix")"
printf '%s\n' "${args[@]}" > "$dir/pdftoppm-args.txt"
# 故意按 10,2,1 顺序创建，验证按数字页序排序而不是字典序
printf 'png' > "${prefix}-10.png"
printf 'png' > "${prefix}-2.png"
printf 'png' > "${prefix}-1.png"
'''


def test_preview_invokes_tools_and_sorts_pages_numerically(tmp_path: Path, monkeypatch) -> None:
    pptx = _sample_pptx(tmp_path)
    _install_fakes(
        tmp_path,
        monkeypatch,
        soffice_body=SOFFICE_OK,
        pdftoppm_body=PDFTOPPM_OK,
    )
    out_dir = tmp_path / "preview"
    pngs = preview_pptx(pptx, out_dir, dpi=90)
    assert [p.name for p in pngs] == ["slide-1.png", "slide-2.png", "slide-10.png"]
    soffice_args = (out_dir / "soffice-args.txt").read_text(encoding="utf-8").splitlines()
    assert "--headless" in soffice_args
    assert "--convert-to" in soffice_args
    assert "pdf" in soffice_args
    assert (out_dir / "deck.pdf").exists()
    poppler_args = (out_dir / "pdftoppm-args.txt").read_text(encoding="utf-8").splitlines()
    assert "-png" in poppler_args
    assert "-r" in poppler_args
    assert "90" in poppler_args


def test_preview_missing_source(tmp_path: Path) -> None:
    with pytest.raises(PreviewUnavailableError, match="PPTX 不存在"):
        preview_pptx(tmp_path / "missing.pptx")


def test_preview_missing_soffice(tmp_path: Path, monkeypatch) -> None:
    pptx = _sample_pptx(tmp_path)
    real_which = preview_mod.shutil.which
    monkeypatch.setattr(
        preview_mod.shutil,
        "which",
        lambda name: None if name == "soffice" else real_which(name),
    )
    with pytest.raises(PreviewUnavailableError, match="LibreOffice/soffice"):
        preview_pptx(pptx, tmp_path / "out")


def test_preview_missing_pdftoppm(tmp_path: Path, monkeypatch) -> None:
    pptx = _sample_pptx(tmp_path)
    _install_fakes(
        tmp_path,
        monkeypatch,
        soffice_body=SOFFICE_OK,
        pdftoppm_body=PDFTOPPM_OK,
    )
    # 仅让 pdftoppm 不可见：用独立 PATH 只放 soffice
    only_soffice = tmp_path / "only_soffice"
    only_soffice.mkdir()
    _make_exe(only_soffice / "soffice", SOFFICE_OK)
    monkeypatch.setattr(
        preview_mod.shutil,
        "which",
        lambda name: (
            str(only_soffice / name) if name == "soffice" else None
        ),
    )
    with pytest.raises(PreviewUnavailableError, match="pdftoppm"):
        preview_pptx(pptx, tmp_path / "out")


def test_preview_soffice_failure_reports_stderr(tmp_path: Path, monkeypatch) -> None:
    pptx = _sample_pptx(tmp_path)
    _install_fakes(
        tmp_path,
        monkeypatch,
        soffice_body='echo "boom soffice" >&2\nexit 7\n',
        pdftoppm_body=PDFTOPPM_OK,
    )
    with pytest.raises(PreviewUnavailableError) as exc_info:
        preview_pptx(pptx, tmp_path / "out")
    assert "soffice 转换 PDF 失败" in str(exc_info.value)
    assert "boom soffice" in str(exc_info.value)


def test_preview_pdftoppm_failure_reports_stderr(tmp_path: Path, monkeypatch) -> None:
    pptx = _sample_pptx(tmp_path)
    _install_fakes(
        tmp_path,
        monkeypatch,
        soffice_body=SOFFICE_OK,
        pdftoppm_body='echo "boom poppler" >&2\nexit 3\n',
    )
    with pytest.raises(PreviewUnavailableError) as exc_info:
        preview_pptx(pptx, tmp_path / "out")
    assert "pdftoppm 出图失败" in str(exc_info.value)
    assert "boom poppler" in str(exc_info.value)


def test_preview_no_png_generated(tmp_path: Path, monkeypatch) -> None:
    pptx = _sample_pptx(tmp_path)
    _install_fakes(
        tmp_path,
        monkeypatch,
        soffice_body=SOFFICE_OK,
        pdftoppm_body="exit 0\n",
    )
    with pytest.raises(PreviewUnavailableError, match="未生成任何 PNG"):
        preview_pptx(pptx, tmp_path / "out")


def test_verify_deck_forwards_preview_dir_and_dpi(tmp_path: Path, monkeypatch) -> None:
    from pptforge.engine.verify import verify_deck

    deck = Deck(title="verify", pages=[Page(role="cover", title="封面", note="备注")])
    calls: dict[str, object] = {}

    def fake_preview(pptx, out_dir=None, *, dpi=110):
        calls["pptx"] = Path(pptx)
        calls["out_dir"] = out_dir
        calls["dpi"] = dpi
        png = tmp_path / "fake-slide-1.png"
        from PIL import Image

        Image.new("RGB", (200, 112), (244, 246, 250)).save(png)
        return [png]

    monkeypatch.setattr("pptforge.engine.verify.preview_pptx", fake_preview)
    preview_dir = tmp_path / "preview-dir"
    result = verify_deck(deck, tmp_path / "out.pptx", preview_dir=preview_dir, dpi=72)
    assert calls["out_dir"] == preview_dir
    assert calls["dpi"] == 72
    assert result.pptx.exists()
    assert result.pngs[0].name == "fake-slide-1.png"
