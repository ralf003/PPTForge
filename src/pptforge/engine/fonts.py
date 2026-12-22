"""字体辅助：同时设置 latin 与 eastAsia 字体，保证中文正确显示。"""

from __future__ import annotations

from pptx.oxml.ns import qn
from pptx.text.text import _Paragraph, _Run

from pptforge.theme import FONT_FAMILY


def set_run_font(run: _Run, family: str = FONT_FAMILY) -> None:
    """把 run 的 latin、ea、cs 字体统一设为指定字体名。"""

    run.font.name = family
    rPr = run._r.get_or_add_rPr()
    for tag in ("a:ea", "a:cs"):
        element = rPr.find(qn(tag))
        if element is None:
            element = rPr.makeelement(qn(tag), {})
            rPr.append(element)
        element.set("typeface", family)


def apply_paragraph_font(paragraph: _Paragraph, family: str = FONT_FAMILY) -> None:
    """对段落内所有 run 统一字体。"""

    for run in paragraph.runs:
        set_run_font(run, family)


def set_chart_font(chart, family: str = FONT_FAMILY) -> None:
    """设置图表全局字体：latin + ea/cs（按 schema 顺序插入，异常时降级）。"""
    try:
        chart.font.name = family
        chart_space = getattr(chart, "_chartSpace", None)
        if chart_space is None:
            return
        ns = {
            "c": "http://schemas.openxmlformats.org/drawingml/2006/chart",
            "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
        }
        def_rpr = chart_space.find("c:txPr/a:p/a:pPr/a:defRPr", ns)
        if def_rpr is None:
            return
        successors = tuple(
            qn(tag)
            for tag in (
                "a:sym",
                "a:hlinkClick",
                "a:hlinkMouseOver",
                "a:rtl",
                "a:extLst",
            )
        )
        for tag in ("a:ea", "a:cs"):
            element = def_rpr.find(qn(tag))
            if element is None:
                element = def_rpr.makeelement(qn(tag), {})
                inserted = False
                for successor in successors:
                    following = def_rpr.find(successor)
                    if following is not None:
                        following.addprevious(element)
                        inserted = True
                        break
                if not inserted:
                    def_rpr.append(element)
            element.set("typeface", family)
    except Exception:
        return
