"""只读结构提取与渲染特征适配：PPTX → DeckStructure / PNG → RenderFeatures。

不修改源 PPTX；不写入路径到结构/报告。几何/字体提取是确定性只读遍历，
门禁判定复用 gates/checks.py 与 gates/visual.py（不复制阈值与算法）。
"""

from __future__ import annotations

import hashlib
from collections.abc import Sequence
from pathlib import Path
from typing import Any

from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE, MSO_SHAPE_TYPE, PP_PLACEHOLDER
from pptx.oxml.ns import qn

from pptforge.design.errors import DesignInputError
from pptforge.design.models import (
    DeckStructure,
    ElementStructure,
    PageRenderFeatures,
    PageStructure,
    RenderFeatures,
)
from pptforge.gates.visual import analyze
from pptforge.theme import SLIDE_HEIGHT_IN, SLIDE_WIDTH_IN

_EMU_PER_INCH = 914400.0


def file_sha256(path: str | Path, *, missing_code: str = "file_missing") -> str:
    """计算文件 SHA-256；只读，缺文件显式报错（消息不含绝对路径）。"""
    file_path = Path(path)
    if not file_path.is_file():
        raise DesignInputError("文件不存在", code=missing_code)
    try:
        digest = hashlib.sha256()
        with file_path.open("rb") as handle:
            for chunk in iter(lambda: handle.read(65536), b""):
                digest.update(chunk)
        return digest.hexdigest()
    except OSError as exc:
        raise DesignInputError("文件无法读取", code=missing_code) from exc


def _inches(value: Any) -> float | None:
    if value is None:
        return None
    try:
        return round(float(value) / _EMU_PER_INCH, 4)
    except (TypeError, ValueError):
        return None


def _safe_attr(shape: Any, attr: str) -> Any:
    try:
        return getattr(shape, attr)
    except Exception:
        return None


def _run_font_names(run: Any) -> list[str]:
    names: list[str] = []
    font = getattr(run, "font", None)
    name = _safe_attr(font, "name") if font is not None else None
    if isinstance(name, str) and name.strip():
        names.append(name.strip())
    r_el = getattr(run, "_r", None)
    if r_el is not None:
        r_pr = r_el.find(qn("a:rPr"))
        if r_pr is not None:
            for tag in ("a:ea", "a:cs"):
                el = r_pr.find(qn(tag))
                if el is not None:
                    typeface = el.get("typeface")
                    if typeface and typeface.strip():
                        names.append(typeface.strip())
    return names


def _collect_paragraphs(text_frame: Any) -> tuple[str, list[str], list[float]]:
    try:
        text = str(text_frame.text or "")
    except Exception:
        return "", [], []
    families: list[str] = []
    sizes: list[float] = []
    try:
        paragraphs = list(text_frame.paragraphs)
    except Exception:
        return text, families, sizes
    for paragraph in paragraphs:
        try:
            runs = list(paragraph.runs)
        except Exception:
            runs = []
        for run in runs:
            families.extend(_run_font_names(run))
            font = getattr(run, "font", None)
            size = _safe_attr(font, "size") if font is not None else None
            if size is not None:
                try:
                    pt = float(size.pt)
                except Exception:
                    continue
                if pt > 0:
                    sizes.append(round(pt, 2))
    return text, families, sizes


def _collect_group(
    group: Any,
) -> tuple[str, list[str], list[float]]:
    texts: list[str] = []
    families: list[str] = []
    sizes: list[float] = []
    try:
        children = list(group.shapes)
    except Exception:
        return "", [], []
    for child in children:
        if _shape_type_of(child) == MSO_SHAPE_TYPE.GROUP:
            text, child_fonts, child_sizes = _collect_group(child)
        elif _safe_attr(child, "has_text_frame"):
            text, child_fonts, child_sizes = _collect_paragraphs(child.text_frame)
        else:
            text, child_fonts, child_sizes = "", [], []
        if text:
            texts.append(text)
        families.extend(child_fonts)
        sizes.extend(child_sizes)
    return "\n".join(texts), families, sizes


def _shape_type_of(shape: Any) -> Any:
    return _safe_attr(shape, "shape_type")


def _is_title_placeholder(shape: Any) -> bool:
    try:
        if not getattr(shape, "is_placeholder", False):
            return False
        placeholder_type = shape.placeholder_format.type
        return placeholder_type in (PP_PLACEHOLDER.TITLE, PP_PLACEHOLDER.CENTER_TITLE)
    except Exception:
        return False


def _is_rounded(shape: Any) -> bool:
    try:
        return bool(shape.auto_shape_type == MSO_SHAPE.ROUNDED_RECTANGLE)
    except Exception:
        return False


def _fill_hex(shape: Any) -> str | None:
    try:
        fill = shape.fill
        if fill.type is None:
            return None
        color = str(fill.fore_color.rgb)
    except Exception:
        return None
    raw = color.strip()
    if len(raw) == 6 and all(ch in "0123456789abcdefABCDEF" for ch in raw):
        return raw.upper()
    return None


def _shape_kind(shape: Any) -> str:
    try:
        if bool(getattr(shape, "has_chart", False)):
            return "chart"
        if bool(getattr(shape, "has_table", False)):
            return "table"
        shape_type = _shape_type_of(shape)
        if shape_type == MSO_SHAPE_TYPE.PICTURE:
            return "picture"
        if shape_type == MSO_SHAPE_TYPE.LINE:
            return "line"
        if shape_type == MSO_SHAPE_TYPE.GROUP:
            return "other"
        element = getattr(shape, "_element", None)
        tag = str(getattr(element, "tag", ""))
        if tag.endswith("}cxnSp") or tag == "cxnSp":
            return "line"
        if bool(getattr(shape, "has_text_frame", False)):
            text = str(shape.text_frame.text or "")
            if text.strip():
                if shape_type == MSO_SHAPE_TYPE.TEXT_BOX or bool(
                    getattr(shape, "is_placeholder", False)
                ):
                    return "text"
                return "shape"
        return "shape"
    except Exception:
        return "other"


def _extract_element(shape: Any, page_no: int, idx: int) -> ElementStructure:
    kind = _shape_kind(shape)
    if _shape_type_of(shape) == MSO_SHAPE_TYPE.GROUP:
        text, families, sizes = _collect_group(shape)
    elif bool(_safe_attr(shape, "has_text_frame")):
        text, families, sizes = _collect_paragraphs(shape.text_frame)
    else:
        text, families, sizes = "", [], []
    unique_families = sorted(set(families))
    unique_sizes = sorted(set(sizes))
    return ElementStructure(
        element_id=f"p{page_no}-e{idx}",
        kind=kind,
        left_in=_inches(_safe_attr(shape, "left")),
        top_in=_inches(_safe_attr(shape, "top")),
        width_in=_inches(_safe_attr(shape, "width")),
        height_in=_inches(_safe_attr(shape, "height")),
        text=text,
        font_families=unique_families,
        font_sizes_pt=unique_sizes,
        is_title=_is_title_placeholder(shape),
        is_rounded=_is_rounded(shape),
        fill_color=_fill_hex(shape),
    )


def _slide_notes(slide: Any) -> str:
    try:
        if bool(getattr(slide, "has_notes_slide", False)):
            frame = slide.notes_slide.notes_text_frame
            return str(frame.text or "")
    except Exception:
        return ""
    return ""


def extract_structure(
    pptx: str | Path, *, roles: Sequence[str] | None = None
) -> DeckStructure:
    """只读提取 PPTX 结构特征；缺文件/坏 PPTX/空稿/角色数不符显式报错。"""
    path = Path(pptx)
    if not path.is_file():
        raise DesignInputError("PPTX 文件不存在", code="pptx_missing")
    try:
        prs = Presentation(str(path))
    except Exception as exc:
        raise DesignInputError("无法解析 PPTX 文件（损坏或非 PPTX）", code="pptx_invalid") from exc
    slides = list(prs.slides)
    if not slides:
        raise DesignInputError("PPTX 不包含任何幻灯片", code="pptx_empty")
    if roles is not None:
        if len(roles) != len(slides):
            raise DesignInputError(
                f"角色数量（{len(roles)}）与幻灯片数（{len(slides)}）不一致",
                code="roles_mismatch",
            )
        for idx, role_item in enumerate(roles):
            if not isinstance(role_item, str) or not role_item.strip():
                raise DesignInputError(
                    f"第 {idx + 1} 个角色必须是非空字符串", code="roles_invalid"
                )
    width = _inches(prs.slide_width) or SLIDE_WIDTH_IN
    height = _inches(prs.slide_height) or SLIDE_HEIGHT_IN
    pages: list[PageStructure] = []
    for page_no, slide in enumerate(slides, start=1):
        try:
            shapes = list(slide.shapes)
        except Exception as exc:
            raise DesignInputError(
                f"无法读取第 {page_no} 页元素", code="pptx_invalid"
            ) from exc
        elements = [
            _extract_element(shape, page_no, idx)
            for idx, shape in enumerate(shapes, start=1)
        ]
        page_role: str | None = roles[page_no - 1] if roles is not None else None
        pages.append(
            PageStructure(
                page=page_no,
                role=page_role,
                elements=elements,
                notes=_slide_notes(slide),
            )
        )
    return DeckStructure(
        pages=pages,
        slide_width_in=width,
        slide_height_in=height,
        source_kind="pptx",
    )


def analyze_render_images(
    renders: Sequence[str | Path],
    slide_count: int,
    *,
    roles: Sequence[str | None] | None = None,
) -> tuple[RenderFeatures, list[str]]:
    """用既有视觉门 analyze() 读取渲染 PNG 指标；返回特征与逐图 sha256。"""
    if len(renders) != slide_count:
        raise DesignInputError(
            f"渲染图数量（{len(renders)}）与幻灯片数（{slide_count}）不一致",
            code="render_mismatch",
        )
    if roles is not None and len(roles) != slide_count:
        raise DesignInputError(
            f"角色数量（{len(roles)}）与幻灯片数（{slide_count}）不一致",
            code="roles_mismatch",
        )
    pages: list[PageRenderFeatures] = []
    shas: list[str] = []
    for idx, item in enumerate(renders):
        path = Path(item)
        if not path.is_file():
            raise DesignInputError(f"第 {idx + 1} 张渲染图不存在", code="render_missing")
        try:
            data = path.read_bytes()
        except OSError as exc:
            raise DesignInputError(f"第 {idx + 1} 张渲染图无法读取", code="render_missing") from exc
        shas.append(hashlib.sha256(data).hexdigest())
        role: str | None = None
        if roles is not None and roles[idx] is not None:
            role = str(roles[idx])
        try:
            page_visual = analyze(path, page=idx + 1, role=role)
        except Exception as exc:
            raise DesignInputError(f"第 {idx + 1} 张渲染图无法解析", code="render_invalid") from exc
        empty_page = any("疑似空页" in issue for issue in page_visual.issues)
        excess_whitespace = any("大片留白" in issue for issue in page_visual.issues)
        pages.append(
            PageRenderFeatures(
                page=idx + 1,
                role=role,
                ink_ratio=round(float(page_visual.ink_ratio), 4),
                max_empty_ratio=round(float(page_visual.max_empty_ratio), 4),
                empty_page=empty_page,
                excess_whitespace=excess_whitespace,
            )
        )
    return RenderFeatures(pages=pages), shas
