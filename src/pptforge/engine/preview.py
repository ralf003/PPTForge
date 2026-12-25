"""渲染预览：PPTX → PDF → 逐页 PNG（LibreOffice + pdftoppm）。

视觉门必须吃真实渲染产物；本模块把转换链路收进库，供 CLI `verify` 使用。
缺少 soffice/pdftoppm 时显式抛 PreviewUnavailableError，不静默跳过。
"""

from __future__ import annotations

import os
import shutil
import subprocess
import tempfile
from pathlib import Path


class PreviewUnavailableError(RuntimeError):
    """渲染预览依赖（soffice / pdftoppm）不可用或转换失败。"""


def _page_sort_key(path: Path) -> tuple[int, str]:
    stem = path.stem
    tail = stem.rsplit("-", 1)[-1]
    try:
        return int(tail), stem
    except ValueError:
        return 0, stem


def preview_pptx(
    pptx: str | Path,
    out_dir: str | Path | None = None,
    *,
    dpi: int = 110,
) -> list[Path]:
    """把 PPTX 渲染为逐页 PNG，按页序返回文件路径列表。"""
    source = Path(pptx)
    if not source.exists():
        raise PreviewUnavailableError(f"PPTX 不存在：{source}")
    soffice = shutil.which("soffice")
    if soffice is None:
        raise PreviewUnavailableError(
            "未找到 LibreOffice/soffice，无法执行渲染预览与视觉门"
        )
    pdftoppm = shutil.which("pdftoppm")
    if pdftoppm is None:
        raise PreviewUnavailableError(
            "未找到 pdftoppm（poppler-utils），无法把 PDF 转为逐页 PNG"
        )

    if out_dir is not None:
        workdir = Path(out_dir)
    else:
        workdir = Path(tempfile.mkdtemp(prefix="pptforge-preview-"))
    workdir.mkdir(parents=True, exist_ok=True)

    # LibreOffice 默认复用统一用户配置并可能尝试连接 X11（DISPLAY）；
    # 并行转换时会相互抢配置/窗口导致 BadWindow 或“无输出”。每次转换使用
    # 独立临时 UserInstallation，并强制无头 VCL 后端、移除 DISPLAY。
    profile_dir = Path(tempfile.mkdtemp(prefix="pptforge-lo-profile-"))
    env = dict(os.environ)
    env.pop("DISPLAY", None)
    env.pop("WAYLAND_DISPLAY", None)
    env["SAL_USE_VCLPLUGIN"] = "svp"
    try:
        proc = subprocess.run(
            [
                soffice,
                "--headless",
                "--convert-to",
                "pdf",
                "--outdir",
                str(workdir),
                f"-env:UserInstallation={profile_dir.resolve().as_uri()}",
                str(source),
            ],
            capture_output=True,
            text=True,
            check=False,
            env=env,
        )
    finally:
        shutil.rmtree(profile_dir, ignore_errors=True)
    pdf = workdir / f"{source.stem}.pdf"
    if proc.returncode != 0 or not pdf.exists():
        detail = (proc.stderr or proc.stdout or "").strip()[-400:]
        raise PreviewUnavailableError(f"soffice 转换 PDF 失败：{detail or '无输出'}")

    prefix = workdir / "slide"
    proc = subprocess.run(
        [pdftoppm, "-png", "-r", str(dpi), str(pdf), str(prefix)],
        capture_output=True,
        text=True,
        check=False,
    )
    if proc.returncode != 0:
        detail = (proc.stderr or proc.stdout or "").strip()[-400:]
        raise PreviewUnavailableError(f"pdftoppm 出图失败：{detail or '无输出'}")

    pngs = sorted(workdir.glob("slide-*.png"), key=_page_sort_key)
    if not pngs:
        raise PreviewUnavailableError("pdftoppm 未生成任何 PNG")
    return pngs
