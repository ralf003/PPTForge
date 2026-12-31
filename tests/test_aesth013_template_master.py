import copy
from dataclasses import replace
from types import SimpleNamespace

import pytest
from lxml import etree
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE, MSO_SHAPE_TYPE
from pptx.opc.constants import RELATIONSHIP_TYPE as RT
from pptx.oxml.ns import qn
from pptx.util import Inches

from pptforge.design.errors import DesignValidationError
from pptforge.design.html_native import convert_html_to_native
from pptforge.design.html_template import (
    DeckOutline,
    SlideElement,
    SlideSpec,
    _color_var,
    _validate_master_colors,
    outline_to_snapshot,
    render_html_deck,
)
from pptforge.design.stylepacks import get_stylepack
from pptforge.design.template import DesignOrigin, resolve_design_source
from pptforge.design.template_master import _bg, _color, _logo, normalize_master_blueprint

A = "http://schemas.openxmlformats.org/drawingml/2006/main"
NS = {"a": A}
def _deck(path, mbg=None, lbg=None, slides=0, custom=True):
    prs = Presentation()
    prs.slide_width, prs.slide_height = Inches(13.333), Inches(7.5)
    if custom:
        tp = prs.slide_masters[0].part.part_related_by(RT.THEME)
        root = etree.fromstring(tp.blob)
        for tag, val in (("dk1", "112233"), ("accent1", "C8102E")):
            el = root.find(f".//a:clrScheme/a:{tag}", NS)
            el.clear()
            etree.SubElement(el, f"{{{A}}}srgbClr").set("val", val)
        tp._blob = etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)
    parents = ((prs.slide_masters[0]._element, mbg), (prs.slide_layouts[0]._element, lbg))
    for parent, color in parents:
        if color:
            c = parent.find(qn("p:cSld"))
            for old in c.findall(qn("p:bg")):
                c.remove(old)
            pr = etree.SubElement(etree.SubElement(c, qn("p:bg")), qn("p:bgPr"))
            sf = etree.SubElement(pr, qn("a:solidFill"))
            etree.SubElement(sf, qn("a:srgbClr")).set("val", color)
            etree.SubElement(pr, qn("a:effectLst"))
    tmp = prs.slides.add_slide(prs.slide_layouts[6])
    sh = tmp.shapes.add_shape(
        MSO_SHAPE.ROUNDED_RECTANGLE, Inches(.3), Inches(.2), Inches(1.2), Inches(.5)
    )
    sh.fill.solid()
    sh.fill.fore_color.rgb = RGBColor(0xC8, 0x10, 0x2E)
    sh.line.color.rgb = RGBColor(0x11, 0x22, 0x33)
    el = copy.deepcopy(sh._element)
    ln = el.find(".//" + qn("a:ln"))
    if ln is not None:
        ln.attrib.pop("w", None)
    prs.slides._sldIdLst.remove(prs.slides._sldIdLst[-1])
    el.find(".//" + qn("p:cNvPr")).set("id", "900")
    prs.slide_masters[0].shapes._spTree.append(el)
    for _ in range(slides):
        prs.slides.add_slide(prs.slide_layouts[6])
    prs.save(str(path))
    return path
def _outline():
    return DeckOutline(title="T", slides=(
        SlideSpec(role="cover", title="封面", subtitle="副标题"),
        SlideSpec(role="content", title="内容页",
                  elements=(SlideElement(kind="bullets", items=("甲", "乙")),)),
    ))
def test_master_render_native_priority_degrade(tmp_path):
    tpl = _deck(tmp_path / "t.pptx", "FDF6E3", "E8F1EC")
    ds = resolve_design_source(template_path=tpl)
    m = ds.metadata.master
    assert ds.origin is DesignOrigin.user_template and m["background"] == "FDF6E3"
    assert m["roles"]["cover"]["background"] == "E8F1EC"
    assert m["logo"]["shape_kind"] == "rounded_rect"
    assert m["logo"]["line_width_pt"] == 0.75
    assert m["typography"] == {"title": "112233", "body": "112233", "emphasis": "C8102E"}
    snap = outline_to_snapshot(_outline(), "swiss", brand_tokens=ds)
    p0, p1 = snap["pages"]
    assert p0["shapes"][0]["fill"] == "#E8F1EC"
    logo = [s for s in p0["shapes"] if s["line_color"] and s["kind"] == "rounded_rect"]
    assert len(logo) == 1 and logo[0]["fill"] and logo[0]["line_width_px"] > 0
    html = render_html_deck(_outline(), "swiss", brand_tokens=ds)
    assert "brand-logo" in html.html and "background-color:#E8F1EC" in html.html
    assert "<svg" not in html.html
    assert html.html.index("brand-background") < html.html.index("brand-logo")
    res = convert_html_to_native(snap, tmp_path / "native", canvas="16x9")
    assert res.report["gates"]["static_ok"]
    src = _deck(tmp_path / "s.pptx", "FDF6E3", slides=1)
    explicit = resolve_design_source(source_deck_path=src, style_id="swiss")
    assert explicit.origin is DesignOrigin.user_style
    brand = resolve_design_source(source_deck_path=src)
    assert brand.origin is DesignOrigin.source_theme
    assert brand.metadata.master["logo"]["kind"] == "shape"
    ph = normalize_master_blueprint({
        "logo": {"kind": "placeholder", "x": .04, "y": .04, "w": .12, "h": .06},
        "limitations": ["picture_logo_safe_degrade"],
    })
    html = render_html_deck(
        _outline(), "swiss",
        brand_tokens=replace(brand, metadata=replace(brand.metadata, master=ph)),
    )
    assert "brand-logo-placeholder" in html.html
    assert any("降级" in w for w in html.brand["warnings"])
def test_master_edge_contracts(tmp_path, monkeypatch):
    from pptforge.design import template as tm
    for bad in ("#fff", "#ffffff;background:url(x)"):
        with pytest.raises(DesignValidationError):
            _color_var(bad)
    logo = {"kind": "shape", "shape_kind": "rect", "x": 0, "y": 0, "w": .1, "h": .1,
            "fill": "112233", "line": None, "line_width_pt": 1}
    for bad in ("false", "0"):
        with pytest.raises(DesignValidationError):
            normalize_master_blueprint({"logo": {**logo, "dashed": bad}})
    with pytest.raises(DesignValidationError):
        normalize_master_blueprint({"schema_version": True})
    safe = normalize_master_blueprint({"limitations": ["x" * 100, "<script>;drop"]})
    allowed = set("abcdefghijklmnopqrstuvwxyz0123456789_:=.-")
    assert all(len(x) <= 64 and set(x) <= allowed for x in safe["limitations"])
    pal = dict(get_stylepack("swiss").tokens.palette)
    master = normalize_master_blueprint({
        "background": "FFFFFF", "typography": {"title": "FFFFFF", "body": "000000"},
    })
    before = copy.deepcopy(master)
    warns = []
    out = _validate_master_colors(master, pal, warns)
    assert master == before and out is not master and out["background"] is None
    assert "title" not in out["typography"] and any("对比度" in w for w in warns)
    pic = SimpleNamespace(left=Inches(0), top=Inches(0), width=Inches(2), height=Inches(1),
                          shape_type=MSO_SHAPE_TYPE.PICTURE, name="photo", is_placeholder=False)
    rec, lims = _logo([pic], {}, 13.333, 7.5)
    assert rec["kind"] == "placeholder" and lims == ("picture_logo_safe_degrade",)
    prs = Presentation()
    sl = prs.slides.add_slide(prs.slide_layouts[6])
    sh = sl.shapes.add_shape(
        MSO_SHAPE.ROUNDED_RECTANGLE, Inches(0), Inches(0), Inches(.2), Inches(.1)
    )
    sh.name = "Brand Logo"
    sh.fill.solid()
    sh.fill.fore_color.rgb = RGBColor(0xC8, 0x10, 0x2E)
    rec, lims = _logo([pic, sh], {}, 13.333, 7.5)
    assert rec["kind"] == "shape" and lims == ()
    ns = f'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="{A}"'
    def sld(inner):
        return etree.fromstring(f'<p:sldMaster {ns}><p:cSld>{inner}</p:cSld></p:sldMaster>')
    nest = sld(
        '<p:spTree><p:bg><p:bgPr><a:solidFill>'
        '<a:srgbClr val="FF0000"/></a:solidFill></p:bgPr></p:bg></p:spTree>'
    )
    assert _bg(nest, {}, []) == (None, None)
    grad = sld('<p:bg><p:bgPr><a:gradFill/></p:bgPr></p:bg>')
    assert _bg(grad, {}, []) == (None, "background_gradient_unsupported")
    ref = sld('<p:bg><p:bgRef idx="1001"><a:schemeClr val="bg1"/></p:bgRef></p:bg>')
    assert _bg(ref, {}, []) == (None, "background_style_unsupported")
    def fill(inner):
        return etree.fromstring(f'<a:solidFill xmlns:a="{A}">{inner}</a:solidFill>')
    cl = []
    alpha = fill('<a:srgbClr val="112233"><a:alpha val="50000"/></a:srgbClr>')
    assert _color(alpha, {}, cl) == "112233"
    assert cl == ["color_transform_unsupported"]
    sysc = fill('<a:sysClr val="window" lastClr="0A0B0C"/>')
    assert _color(sysc, {}, []) == "0A0B0C"
    sch = fill('<a:schemeClr val="accent1"/>')
    assert _color(sch, {"accent1": "C8102E"}, []) == "C8102E"
    def boom(*a, **k):
        raise RuntimeError("private-detail")
    monkeypatch.setattr(tm, "extract_master_blueprint", boom)
    fail = resolve_design_source(template_path=_deck(tmp_path / "f.pptx"))
    assert fail.metadata.master["limitations"] == ["master_extraction_failed:runtimeerror"]
    monkeypatch.undo()
    ds = resolve_design_source(template_path=_deck(tmp_path / "o.pptx", "FDF6E3", "E8F1EC"))
    h = render_html_deck(_outline(), "swiss", brand_tokens=ds)
    assert h.html.index("brand-background") < h.html.index("brand-logo")
    assert render_html_deck(_outline(), "swiss", brand_tokens=ds).html == h.html
    src = _deck(tmp_path / "s2.pptx", "FDF6E3", slides=1)
    brand = resolve_design_source(source_deck_path=src)
    explicit = resolve_design_source(source_deck_path=src, style_id="swiss")
    sup = render_html_deck(
        _outline(), "swiss", brand_tokens=replace(explicit, metadata=brand.metadata)
    )
    assert "brand-background" not in sup.html and "brand-logo" not in sup.html
    pres = resolve_design_source(
        source_deck_path=_deck(tmp_path / "p.pptx", slides=1, custom=False)
    )
    assert pres.origin is DesignOrigin.preset_style
