"""文本度量：优先使用本机可用字体（Pillow + fc-match），失败回退字符宽度估算。

不提交商业字体；缺失 Microsoft YaHei 时由 fontconfig 回退字体度量，结果仅用于
静态门溢出估算，最终视觉确认仍由渲染回看与人工完成。
"""

from __future__ import annotations

import shutil
import subprocess
from functools import lru_cache

from PIL import ImageFont

from pptforge.theme import FONT_FAMILY


@lru_cache(maxsize=8)
def _font_file(family: str) -> str | None:
    fc_match = shutil.which("fc-match")
    if fc_match is None:
        return None
    try:
        proc = subprocess.run(
            [fc_match, "-f", "%{file}", family],
            capture_output=True,
            text=True,
            timeout=5,
            check=False,
        )
    except (OSError, subprocess.SubprocessError):
        return None
    path = proc.stdout.strip().splitlines()[0] if proc.stdout.strip() else ""
    return path or None


@lru_cache(maxsize=16)
def _font(font_path: str, size_px: int = 100):
    try:
        return ImageFont.truetype(font_path, size_px)
    except OSError:
        return None


def measure_text_width_in(
    text: str, size_pt: float, family: str = FONT_FAMILY
) -> float | None:
    """返回文本单行宽度（英寸）；无可用字体/度量失败返回 None（调用方回退估算）。"""
    if not text:
        return 0.0
    path = _font_file(family)
    if path is None:
        return None
    font = _font(path, 100)
    if font is None:
        return None
    try:
        width_px = float(font.getlength(text))
    except Exception:
        return None
    return width_px / 100.0 * size_pt / 72.0
