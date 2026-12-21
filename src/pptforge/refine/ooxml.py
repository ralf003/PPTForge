"""Thin OOXML template-base utilities for Refine v1.

The Refine v1 strategy keeps the target template's (or source deck's)
theme/master/layout package as the new deck base. python-pptx has no public
slide-delete API, so stripping slides is an explicit OOXML operation here.
Source files are never modified: callers load a Presentation in memory and save
to a new output path.
"""

from __future__ import annotations

from dataclasses import dataclass
from pathlib import Path

from pptx import Presentation
from pptx.oxml.ns import qn
from pptx.presentation import Presentation as PptxPresentation
from pptx.slide import Slide, SlideLayout


@dataclass(frozen=True)
class PlaceholderInfo:
    idx: int
    type_name: str
    name: str


@dataclass(frozen=True)
class LayoutInfo:
    index: int
    master_index: int
    layout_index: int
    name: str
    placeholders: tuple[PlaceholderInfo, ...]


@dataclass
class TemplateBase:
    path: Path
    origin: str  # "template" or "source"
    presentation: PptxPresentation


def load_template_base(
    source: str | Path,
    template: str | Path | None = None,
) -> TemplateBase:
    """Open template (preferred) or source PPTX as the in-memory base deck."""
    source_path = Path(source)
    if not source_path.is_file():
        raise FileNotFoundError(f"源 PPTX 不存在：{source_path}")
    chosen = Path(template) if template is not None else source_path
    if template is not None and not chosen.is_file():
        raise FileNotFoundError(f"模板 PPTX 不存在：{chosen}")
    try:
        prs = Presentation(str(chosen))
    except Exception as exc:
        raise ValueError(f"无法打开 PPTX（{chosen}）：{exc}") from exc
    return TemplateBase(
        path=chosen.resolve(),
        origin="template" if template is not None else "source",
        presentation=prs,
    )


def strip_slides(prs: PptxPresentation) -> int:
    """Remove all slides from a Presentation while keeping theme/master/layout.

    Each sldId entry is removed and its presentation relationship dropped so
    python-pptx does not serialize the old slide/notes parts. Theme, masters
    and slide layouts stay reachable through the presentation part.
    """
    sld_id_list = prs.slides._sldIdLst
    removed = 0
    for sld_id in list(sld_id_list):
        r_id = sld_id.get(qn("r:id"))
        sld_id_list.remove(sld_id)
        if r_id:
            prs.part.drop_rel(r_id)
        removed += 1
    return removed


def list_layouts(prs: PptxPresentation) -> list[LayoutInfo]:
    """Enumerate all layouts across slide masters in a stable flattened order."""
    layouts: list[LayoutInfo] = []
    flat_index = 0
    for master_index, master in enumerate(prs.slide_masters):
        for layout_index, layout in enumerate(master.slide_layouts):
            placeholders: list[PlaceholderInfo] = []
            for placeholder in layout.placeholders:
                fmt = placeholder.placeholder_format
                ph_type = fmt.type
                type_name = getattr(ph_type, "name", str(ph_type))
                placeholders.append(
                    PlaceholderInfo(
                        idx=int(fmt.idx),
                        type_name=str(type_name),
                        name=str(placeholder.name),
                    )
                )
            layouts.append(
                LayoutInfo(
                    index=flat_index,
                    master_index=master_index,
                    layout_index=layout_index,
                    name=str(layout.name),
                    placeholders=tuple(placeholders),
                )
            )
            flat_index += 1
    return layouts


def get_layout(prs: PptxPresentation, layout: LayoutInfo) -> SlideLayout:
    """Resolve a LayoutInfo back to the python-pptx SlideLayout."""
    return prs.slide_masters[layout.master_index].slide_layouts[layout.layout_index]


def find_layout(
    prs: PptxPresentation,
    *,
    name: str | None = None,
    index: int | None = None,
) -> LayoutInfo:
    """Find a layout by flattened index or case-insensitive exact name."""
    layouts = list_layouts(prs)
    if index is not None:
        for layout in layouts:
            if layout.index == index:
                return layout
        raise KeyError(f"layout index 不存在：{index}")
    if name is not None:
        target = name.casefold()
        for layout in layouts:
            if layout.name.casefold() == target:
                return layout
        raise KeyError(f"layout 名称不存在：{name!r}")
    raise ValueError("必须提供 name 或 index")


def add_slide_with_layout(prs: PptxPresentation, layout: LayoutInfo) -> Slide:
    """Add a new slide using the selected layout from the base presentation."""
    return prs.slides.add_slide(get_layout(prs, layout))


def save_presentation(prs: PptxPresentation, output: str | Path) -> Path:
    """Save a rebuilt presentation to a separate output path."""
    out = Path(output)
    out.parent.mkdir(parents=True, exist_ok=True)
    prs.save(str(out))
    return out
