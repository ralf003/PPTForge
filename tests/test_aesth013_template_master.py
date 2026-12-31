import copy
from dataclasses import replace

from lxml import etree
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.opc.constants import RELATIONSHIP_TYPE as RT
from pptx.oxml.ns import qn
from pptx.util import Inches

from pptforge.design.html_native import convert_html_to_native
from pptforge.design.html_template import (
    DeckOutline,
    SlideElement,
    SlideSpec,
    outline_to_snapshot,
    render_html_deck,
)
from pptforge.design.template import DesignOrigin, resolve_design_source
from pptforge.design.template_master import normalize_master_blueprint

_A = "http://schemas.openxmlformats.org/drawingml/2006/main"


def _deck(path, master_bg=None, layout_bg=None, slides=0):
    prs = Presentation()
    prs.slide_width, prs.slide_height = Inches(13.333), Inches(7.5)
    if slides:
        theme = prs.slide_masters[0].part.part_related_by(RT.THEME)
        root = etree.fromstring(theme.blob)
        el = root.find(".//a:clrScheme/a:accent1", {"a": _A})
        for ch in list(el):
            el.remove(ch)
        etree.SubElement(el, f"{{{_A}}}srgbClr").set("val", "C8102E")
        theme._blob = etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)
    for parent, color in (
        (prs.slide_masters[0]._element, master_bg),
        (prs.slide_layouts[0]._element, layout_bg),
    ):
        if not color:
            continue
        c_sld = parent.find(qn("p:cSld"))
        for old in c_sld.findall(qn("p:bg")):
            c_sld.remove(old)
        pr = etree.SubElement(etree.SubElement(c_sld, qn("p:bg")), qn("p:bgPr"))
        etree.SubElement(etree.SubElement(pr, qn("a:solidFill")), qn("a:srgbClr")).set("val", color)
        etree.SubElement(pr, qn("a:effectLst"))
    tmp = prs.slides.add_slide(prs.slide_layouts[6])
    sh = tmp.shapes.add_shape(
        MSO_SHAPE.ROUNDED_RECTANGLE, Inches(0.3), Inches(0.2), Inches(1.2), Inches(0.5)
    )
    sh.name = "Brand Logo"
    sh.fill.solid()
    sh.fill.fore_color.rgb = RGBColor(0xC8, 0x10, 0x2E)
    sh.line.color.rgb = RGBColor(0x11, 0x22, 0x33)
    el = copy.deepcopy(sh._element)
    prs.slides._sldIdLst.remove(prs.slides._sldIdLst[-1])
    el.find(".//" + qn("p:cNvPr")).set("id", "900")
    prs.slide_masters[0].shapes._spTree.append(el)
    for _ in range(slides):
        prs.slides.add_slide(prs.slide_layouts[6])
    prs.save(str(path))
    return path


def _outline():
    return DeckOutline(
        title="T",
        slides=(
            SlideSpec(role="cover", title="封面", subtitle="副标题"),
            SlideSpec(
                role="content",
                title="内容页",
                elements=(SlideElement(kind="bullets", items=("甲", "乙")),),
            ),
        ),
    )


def test_master_render_native_priority_and_degrade(tmp_path):
    tpl = _deck(tmp_path / "tpl.pptx", "FDF6E3", "E8F1EC")
    ds = resolve_design_source(template_path=tpl)
    m = ds.metadata.master
    assert ds.origin is DesignOrigin.user_template and m["background"] == "FDF6E3"
    assert m["roles"]["cover"]["background"] == "E8F1EC"
    assert m["logo"]["kind"] == "shape" and m["logo"]["shape_kind"] == "rounded_rect"
    assert m["logo"]["fill"] and set(m["typography"]) == {"title", "body", "emphasis"}
    snap = outline_to_snapshot(_outline(), "swiss", brand_tokens=ds)
    assert any(x["fill"] == "#E8F1EC" for x in snap["pages"][0]["shapes"])
    assert any(x["fill"] == "#FDF6E3" for x in snap["pages"][1]["shapes"])
    logos = [
        s for s in snap["pages"][0]["shapes"] if s["line_color"] and s["kind"] == "rounded_rect"
    ]
    assert len(logos) == 1 and logos[0]["fill"]
    html = render_html_deck(_outline(), "swiss", brand_tokens=ds)
    assert "brand-logo" in html.html and "background-color:#E8F1EC" in html.html
    assert "<svg" not in html.html.lower()
    res = convert_html_to_native(snap, tmp_path / "native", canvas="16x9")
    assert res.report["gates"]["static_ok"] and res.report["native_ratio"] == 1.0
    explicit = resolve_design_source(template_path=tpl, style_id="technical")
    assert explicit.origin is DesignOrigin.user_template and explicit.metadata.master["logo"]
    src = _deck(tmp_path / "src.pptx", "FDF6E3", slides=1)
    src_explicit = resolve_design_source(source_deck_path=src, style_id="swiss")
    assert (
        src_explicit.origin is DesignOrigin.user_style and not src_explicit.metadata.master["logo"]
    )
    src_brand = resolve_design_source(source_deck_path=src)
    assert src_brand.origin is DesignOrigin.source_theme
    assert src_brand.metadata.master["logo"]["kind"] == "shape"
    master = normalize_master_blueprint(
        {
            "logo": {"kind": "placeholder", "x": 0.04, "y": 0.04, "w": 0.12, "h": 0.06},
            "limitations": ["picture_logo_safe_degrade"],
        }
    )
    ds = replace(src_brand, metadata=replace(src_brand.metadata, master=master))
    html = render_html_deck(_outline(), "swiss", brand_tokens=ds)
    assert "brand-logo-placeholder" in html.html and any(
        "安全降级" in w for w in html.brand["warnings"]
    )
