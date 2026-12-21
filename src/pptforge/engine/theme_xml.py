"""写入 PPTX 主题（theme1.xml）：字体与配色方案与 theme.py 保持同步。

让生成物在 PowerPoint 中编辑主题/母版时可联动；显式 RGB 仍作为兜底保证
跨端渲染一致。仅修改主题字体与核心色槽，不改动版式关系。
"""

from __future__ import annotations

import xml.etree.ElementTree as ET

from pptx.presentation import Presentation

from pptforge.theme import Theme

_A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"
ET.register_namespace("a", _A_NS)

_COLOR_SLOTS = (
    ("dk1", "dark"),
    ("lt1", "white"),
    ("dk2", "panel"),
    ("lt2", "bg"),
    ("accent1", "blue"),
    ("accent2", "cyan"),
    ("accent3", "amber"),
    ("accent4", "red"),
    ("accent5", "tint"),
    ("accent6", "tint_alt"),
    ("hlink", "blue"),
    ("folHlink", "mute"),
)


def _tag(name: str) -> str:
    return f"{{{_A_NS}}}{name}"


def _set_scheme_color(clr_scheme: ET.Element, slot: str, hex_color: str) -> None:
    node = clr_scheme.find(_tag(slot))
    if node is None:
        return
    for child in list(node):
        node.remove(child)
    srgb = ET.SubElement(node, _tag("srgbClr"))
    srgb.set("val", hex_color.upper())


def _set_font(font_node: ET.Element, family: str) -> None:
    for script in ("latin", "ea", "cs"):
        node = font_node.find(_tag(script))
        if node is None:
            node = ET.SubElement(font_node, _tag(script))
        node.set("typeface", family)


def theme_xml_bytes(blob: bytes, theme: Theme) -> bytes:
    """把 Theme 的字体/色板写入 theme XML 字节；解析失败时原样返回。"""
    try:
        root = ET.fromstring(blob)
    except ET.ParseError:
        return blob
    root.set("name", "PPTForge")
    elements = root.find(_tag("themeElements"))
    if elements is None:
        return blob
    clr_scheme = elements.find(_tag("clrScheme"))
    if clr_scheme is not None:
        clr_scheme.set("name", "PPTForge")
        palette = theme.palette
        for slot, attr in _COLOR_SLOTS:
            _set_scheme_color(clr_scheme, slot, getattr(palette, attr))
    font_scheme = elements.find(_tag("fontScheme"))
    if font_scheme is not None:
        font_scheme.set("name", "PPTForge")
        for kind in ("majorFont", "minorFont"):
            font_node = font_scheme.find(_tag(kind))
            if font_node is not None:
                _set_font(font_node, theme.font_family)
    return ET.tostring(root, encoding="UTF-8", xml_declaration=True)


def apply_theme_xml(prs: Presentation, theme: Theme) -> int:
    """将主题应用到演示文稿所有主题部件，返回修改的部件数。"""
    changed = 0
    seen: set[int] = set()
    for master in prs.slide_masters:
        for rel in master.part.rels.values():
            if "theme" not in rel.reltype:
                continue
            part = rel.target_part
            if id(part) in seen:
                continue
            seen.add(id(part))
            new_blob = theme_xml_bytes(part.blob, theme)
            if new_blob != part.blob:
                part._blob = new_blob
                changed += 1
    return changed
