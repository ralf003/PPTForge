"""Refine package: existing PPTX diagnosis, extraction and controlled rebuild."""

from pptforge.refine.diagnose import (
    RULE_CODES,
    CheckStatus,
    DiagnoseReport,
    RefineFinding,
    diagnose_file,
    diagnose_ir,
)
from pptforge.refine.extract import extract_deck
from pptforge.refine.ir import (
    ChartSeriesData,
    ContentIR,
    MediaAsset,
    SourceElement,
    SourceSlide,
    TextParagraph,
    TextRun,
)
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
    "RULE_CODES",
    "ChartSeriesData",
    "CheckStatus",
    "ContentIR",
    "DiagnoseReport",
    "LayoutInfo",
    "MediaAsset",
    "PlaceholderInfo",
    "RefineFinding",
    "SourceElement",
    "SourceSlide",
    "TemplateBase",
    "TextParagraph",
    "TextRun",
    "add_slide_with_layout",
    "diagnose_file",
    "diagnose_ir",
    "extract_deck",
    "find_layout",
    "get_layout",
    "list_layouts",
    "load_template_base",
    "save_presentation",
    "strip_slides",
]
