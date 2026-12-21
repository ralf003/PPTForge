"""共享形状工具：RGB 转换与彻底移除主题样式/阴影。

python-pptx 的 add_shape 会写入 <p:style> 引用主题 effectRef，只设
shadow.inherit=False 无法在 PowerPoint/LibreOffice 中去掉阴影，必须删除
整个 <p:style> 元素。所有形状创建统一经过 strip_theme_style()。
"""

from __future__ import annotations

from pptx.dml.color import RGBColor
from pptx.oxml.ns import qn


def rgb(hex_color: str) -> RGBColor:
    return RGBColor.from_string(hex_color)


def strip_theme_style(shape) -> None:
    """删除形状的 <p:style> 并关闭阴影继承。"""
    sp = shape._element
    for el in sp.findall(qn("p:style")):
        sp.remove(el)
    shape.shadow.inherit = False
