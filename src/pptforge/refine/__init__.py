"""Refine package: existing PPTX diagnosis, extraction and controlled rebuild."""

from pptforge.refine.ooxml import (
    LayoutInfo,
    PlaceholderInfo,
    TemplateBase,
    add_slide_with_layout,
    find_layout,
    get_layout,
    list_layouts,
    load_template_base,
    save_presentation,
    strip_slides,
)

__all__ = [
    "LayoutInfo",
    "PlaceholderInfo",
    "TemplateBase",
    "add_slide_with_layout",
    "find_layout",
    "get_layout",
    "list_layouts",
    "load_template_base",
    "save_presentation",
    "strip_slides",
]
