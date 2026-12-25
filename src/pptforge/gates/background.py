"""Shared tri-state DrawingML p:bg parser for gates and refine extraction.

States:
- ``absent``: no p:bg on slide/layout/master.
- ``solid``: p:bgPr/a:solidFill plain sRGB/scheme/sys color (no transforms).
- ``solid-ref``: p:bgRef idx="1001" single plain color reference (legacy theme
  background color style; treated as safe pure color by extraction, while the
  contrast gate deliberately keeps prior unknown semantics for bgRef).
- ``unsupported``: gradFill/blipFill/patternFill/bgRef other/noFill/color
  transforms (tint/shade/lumMod/lumOff/satMod/alpha/unknown) etc. Callers must
  stop downward fallback rather than reuse a lower-level background color.
"""

from __future__ import annotations

from pptx.oxml.ns import qn

BG_ABSENT = "absent"
BG_SOLID = "solid"
BG_SOLID_REF = "solid-ref"
BG_UNSUPPORTED = "unsupported"

_A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"
_SCHEME_ALIASES = {
    "tx1": "dk1",
    "bg1": "lt1",
    "tx2": "dk2",
    "bg2": "lt2",
    "dk1": "tx1",
    "lt1": "bg1",
    "dk2": "tx2",
    "lt2": "bg2",
}


def valid_hex(value: str | None) -> str | None:
    if not isinstance(value, str):
        return None
    raw = value.strip()
    if len(raw) == 6 and all(ch in "0123456789abcdefABCDEF" for ch in raw):
        return raw.upper()
    return None


def theme_color_map(slide) -> dict[str, str]:
    """Read clrScheme from the theme related to slide's master."""
    try:
        master = slide.slide_layout.slide_master
        theme_blob = None
        for rel in master.part.rels.values():
            if not rel.is_external and rel.reltype.endswith("/theme"):
                theme_blob = rel.target_part.blob
                break
        if theme_blob is None:
            return {}
        from xml.etree import ElementTree as ET

        root = ET.fromstring(theme_blob)
        clr_scheme = root.find(f".//{{{_A_NS}}}clrScheme")
        if clr_scheme is None:
            return {}
        colors: dict[str, str] = {}
        for slot in clr_scheme:
            slot_name = slot.tag.rsplit("}", 1)[-1]
            for child in slot:
                child_tag = child.tag.rsplit("}", 1)[-1]
                raw = None
                if child_tag == "srgbClr":
                    raw = child.get("val")
                elif child_tag == "sysClr":
                    raw = child.get("lastClr") or child.get("val")
                color = valid_hex(raw)
                if color is not None:
                    colors[slot_name] = color
                    break
        return colors
    except Exception:
        return {}


def _resolve_plain_color(
    color_el, theme_colors: dict[str, str]
) -> tuple[str | None, str | None]:
    """Resolve a plain srgb/scheme/sys color; any transform is unsupported.

    DrawingML color transforms use linear-RGB/HSL semantics that differ from
    naive sRGB math; until implemented exactly, transformed backgrounds are
    explicitly unsupported so contrast checks skip instead of pairing wrong
    foreground/background colors.
    """
    if len(color_el) > 0:
        first = color_el[0].tag.rsplit("}", 1)[-1]
        return None, f"unsupported background color transform: {first}"
    tag = color_el.tag.rsplit("}", 1)[-1]
    if tag == "srgbClr":
        base = valid_hex(color_el.get("val"))
    elif tag == "schemeClr":
        key = (color_el.get("val") or "").strip()
        candidates = [key]
        alias = _SCHEME_ALIASES.get(key)
        if alias:
            candidates.append(alias)
        base = next(
            (
                color
                for candidate in candidates
                if (color := valid_hex(theme_colors.get(candidate))) is not None
            ),
            None,
        )
    elif tag == "sysClr":
        base = valid_hex(color_el.get("lastClr") or color_el.get("val"))
    else:
        return None, f"unsupported background color model: {tag}"
    if base is None:
        return None, "invalid background color value"
    return base, None


def xml_bg_state(
    root, theme_colors: dict[str, str]
) -> tuple[str, str | None]:
    c_sld = root.find(qn("p:cSld"))
    if c_sld is None:
        return BG_ABSENT, None
    bg = c_sld.find(qn("p:bg"))
    if bg is None:
        return BG_ABSENT, None
    bg_pr = bg.find(qn("p:bgPr"))
    if bg_pr is not None:
        solid = bg_pr.find(qn("a:solidFill"))
        if solid is None:
            # gradFill / blipFill / patternFill / noFill: background art/unknown
            return BG_UNSUPPORTED, None
        children = list(solid)
        if len(children) != 1:
            return BG_UNSUPPORTED, None
        color, reason = _resolve_plain_color(children[0], theme_colors)
        if color is None or reason is not None:
            return BG_UNSUPPORTED, None
        return BG_SOLID, color
    bg_ref = bg.find(qn("p:bgRef"))
    if bg_ref is not None:
        if bg_ref.get("idx") != "1001" or len(bg_ref) != 1:
            return BG_UNSUPPORTED, None
        color, reason = _resolve_plain_color(bg_ref[0], theme_colors)
        if color is None or reason is not None:
            return BG_UNSUPPORTED, None
        return BG_SOLID_REF, color
    return BG_UNSUPPORTED, None


def p_bg_state(slide) -> tuple[str, str | None, str | None]:
    """Return (state, color, level) for slide/layout/master p:bg tri-state."""
    try:
        roots = [
            ("slide", slide._element),
            ("layout", slide.slide_layout._element),
            ("master", slide.slide_layout.slide_master._element),
        ]
    except Exception:
        roots = []
    theme_colors: dict[str, str] | None = None
    for level, root in roots:
        if root is None:
            continue
        if theme_colors is None:
            theme_colors = theme_color_map(slide)
        state, color = xml_bg_state(root, theme_colors)
        if state == BG_ABSENT:
            continue
        return state, color, level
    return BG_ABSENT, None, None


def sparse_background_state(slide) -> tuple[str, str | None]:
    """Background safety state for sparse cover/summary semantic rebuild.

    Only absent or reconstructible plain solid colors are safe. Explicit
    slide/layout bgRef, gradFill/blipFill/patternFill, transforms, etc. are
    background art/unknown and must keep the preserve/layout path.
    """
    state, color, level = p_bg_state(slide)
    if state == BG_ABSENT:
        return "absent", None
    if state == BG_SOLID:
        return "solid", color
    if state == BG_SOLID_REF and level == "master":
        # Default master theme bg1 background reference is a plain solid color.
        return "solid", color
    return "unsupported", None
