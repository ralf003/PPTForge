"""Deterministic paragraph/sentence-level splitting for oversized text elements (RF-013).

仅针对 kind="text"：带文本 autoshape 的容量/溢出仍由 diagnose 诊断，
plan 对单元素溢出走 needs_user（不自动拆分装饰形状）。

只读、确定性：只做文本切分规划，不修改传入元素；供 ``plan`` 以 opt-in 方式使用。
切分优先保持完整段落；单段超出文本框容量时按句末标点/换行拆句；单句仍超出或段落
含多种 run 格式时显式拒绝（走 needs_user），不静默丢失格式或内容。
"""

from __future__ import annotations

import re
from dataclasses import dataclass, field

from pptforge.gates.checks import OVERFLOW_TOL_IN
from pptforge.refine.diagnose import (
    paragraph_need_in,
    text_box_width_in,
    text_need_in,
)
from pptforge.refine.ir import SourceElement, TextParagraph

MAX_SPLIT_FRAGMENTS = 12
_SENTENCE_RE = re.compile(r"[^。！？!?;；\n]*(?:[。！？!?;；]+|\n|$)")


@dataclass
class TextSplitPart:
    paragraph: int
    text: str

    def to_dict(self) -> dict[str, object]:
        return {"paragraph": self.paragraph, "text": self.text}


@dataclass
class TextSplitResult:
    fragments: list[list[TextSplitPart]] = field(default_factory=list)
    reason: str = ""

    @property
    def ok(self) -> bool:
        return bool(self.fragments)


def _runs_uniform(paragraph: TextParagraph) -> bool:
    styles = {
        (run.bold, run.italic, run.font_name, run.size_pt, run.color_hex)
        for run in paragraph.runs
    }
    return len(styles) <= 1


def _sentence_pieces(text: str) -> list[str]:
    return [piece for piece in _SENTENCE_RE.findall(text) if piece]


def split_text_element(element: SourceElement) -> TextSplitResult:
    """Split one oversized text element into page fragments; returns reason on failure."""
    if element.kind != "text" or not element.paragraphs:
        return TextSplitResult(reason="非文本元素或无段落，无法拆页")
    if element.height_in is None:
        return TextSplitResult(reason="缺少文本框几何信息，无法估算拆页容量")
    box_w = text_box_width_in(element)
    if box_w is None:
        return TextSplitResult(reason="缺少文本框几何信息，无法估算拆页容量")
    box_h = element.height_in
    if box_h <= OVERFLOW_TOL_IN:
        return TextSplitResult(reason="文本框高度过小，无法拆页")

    atoms: list[tuple[int, str, float]] = []
    for para_idx, para in enumerate(element.paragraphs):
        if not para.text:
            atoms.append((para_idx, "", 0.0))
            continue
        need = paragraph_need_in(para, box_w)
        if need is None:
            return TextSplitResult(reason="段落缺少字号信息，无法估算容量，需人工确认")
        if need <= box_h:
            atoms.append((para_idx, para.text, need))
            continue
        if not _runs_uniform(para):
            return TextSplitResult(reason="段落含多种 run 格式，无法无损按句拆页")
        pieces = _sentence_pieces(para.text)
        if len(pieces) <= 1:
            return TextSplitResult(reason="单段落无句级边界且超出容量，无法按句安全拆页")
        for piece in pieces:
            piece_need = text_need_in(piece, para, box_w)
            if piece_need is None:
                piece_need = 0.0
            if piece_need > box_h + OVERFLOW_TOL_IN:
                return TextSplitResult(reason="单句超出文本框容量，无法按句安全拆页")
            atoms.append((para_idx, piece, piece_need))

    fragments: list[list[TextSplitPart]] = []
    current: list[TextSplitPart] = []
    current_need = 0.0
    for para_idx, text, need in atoms:
        if current and current_need + need > box_h + 1e-9:
            fragments.append(current)
            if len(fragments) >= MAX_SPLIT_FRAGMENTS:
                return TextSplitResult(
                    reason=f"拆分页数超过上限 {MAX_SPLIT_FRAGMENTS}，需人工确认"
                )
            current = []
            current_need = 0.0
        current.append(TextSplitPart(paragraph=para_idx, text=text))
        current_need += need
    if current:
        fragments.append(current)
    if len(fragments) < 2:
        return TextSplitResult(reason="文本无法拆分为多页（内容不足）")
    return TextSplitResult(fragments=fragments)
