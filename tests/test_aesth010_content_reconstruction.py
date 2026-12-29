from pptforge.design import content_semantics as cs
from pptforge.design.content_semantics import SemanticUnit as U


def at(k="card", lb="", v="", **w):
    return cs._Atom(kind=k, label=lb, value=v, **w)


def p(i, t, h, o=0, x=1):
    return at("plain", items=(i,), top=t, left=x, width=2, height=h, order=o)


def cr(lb, v, **w):
    return at("card", lb, v, **w)


def pt(e, t, z, o=0):
    return cs._REC_P(U(e, "text", o, o, t, z, 1, 1, 4, .5), t, z, False)


def test_atom_helpers():
    f = cr("L", "v", width=2, height=1, group_id="g")
    far = cr("R", "w", left=8, width=4, height=1, order=1, group_id="g")
    assert len(cs._apply_row_grouping([f, far], slide_width=13.333, merged_flag=[])) == 2
    near = cr("R", "w", left=2.2, width=4, height=1, order=1, group_id="g")
    g = cs._apply_row_grouping([f, near], slide_width=13.333, merged_flag=[])
    assert len(g) == 1 and "w" in g[0].value
    ng = cr("R", "w", left=2.2, width=4, height=1, order=1)
    assert len(cs._apply_row_grouping([f, ng], slide_width=13.333, merged_flag=[])) == 2
    gs1 = cr("X", "v", left=0, width=2, height=1, group_id="g")
    gs2 = cr("X", "v", left=8, width=2, height=1, order=1, group_id="g")
    assert len(cs._apply_row_grouping([gs1, gs2], slide_width=13.333, merged_flag=[])) == 2
    a, b, c = p("a", 1, .4), p("b", 1.45, .05, 1), p(",c", 1.55, .3, 2)
    g = cs._mfa([a, b, c], merged_flag=[])
    assert len(g) == 2 and g[0].items == ("a",)
    m, n = p("a：", 1, .4), p("b", 1.45, .4, 1)
    g = cs._mfa([m, n], merged_flag=[])
    assert len(g) == 1 and g[0].height > .8
    assert not cs._llc(["* a", "* b"]) and not cs._llc(["# a", "# b"])
    ha = p("a：", 1, .4)
    hb = p("b", 1, .4, 1, 3.1)
    hg = cs._mfa([ha, hb], merged_flag=[])
    assert len(hg) == 1 and hg[0].width > 4
    fg = cs._mfa([p("a：", 1, .4), p("b", 1.45, .4, 1), p("，c", 1.9, .4, 2)], merged_flag=[])
    assert len(fg) == 1 and "c" in fg[0].items[0]
    h1, h2 = (cr(x, "x", top=1, width=2, height=.3) for x in ("H1", "H2"))
    tg = at("stat", "L", "12%", note="n", top=1.4, width=2, height=1, order=2)
    cs._ah([h1, h2, tg], merged_flag=[])
    assert tg.label == "H1：x" and "H2" not in tg.note
    ps = [pt("s", "12%", 32), pt("s", "34%", 24, 1)]
    sa = cs._shape_atoms("s", ps)[0]
    assert sa.label == "" and sa.value == "12%" and "34%" in sa.note and sa.display_text() == "12%"
    cps = [pt("c", "#include <a>", 12), pt("c", "#define X 1", 12, 1), pt("c", "int x = 1;", 12, 2)]
    ca = cs._shape_atoms("c", cps)[0]
    assert ca.kind == "code" and ca.label == ""
    hh = cr("H", "h", left=1, top=1, width=2, height=.3)
    bb = p("body。", 1.4, .4)
    fc = cr("X", "v", left=10, top=6)
    cs._ah([hh, bb, fc], merged_flag=[])
    assert hh.consumed and bb.kind == "card" and bb.label == "H：h"
    us = [U("h", "text", 0, 0, "H", 12, 1, 1, 4, .3),
          U("b", "text", 1, 0, "body。", 12, 1, 1.4, 4, .4)]
    ats, cls, mg = cs.reconstruct_slide_atoms(us)
    assert ats and ats[0].label == "H" and cls == [] and mg >= 1
    assert not cs._llc(["Region: APAC", "Owner: Bob", "Stage: Prod"])
    assert not cs._llc(["*important*", "*note*", "*warning*"])
    assert not cs._llc(["参见 {x} 配置", "路径 a::b 说明", "说明 {y}"])
    assert cs._llc(["fn a() {", "let x = 1;", "}"])
    assert not cs._iha(at("plain", items=("12%",), size=12))
    assert not cs._iha(at("plain", items=("Tier 2",), size=12))
    assert not cs._iha(at("plain", items=("Label: long value",), size=12))
    assert cs._iha(at("plain", items=("标题",), size=12))
    assert cs._pps("www.example.com: value") is None
    assert cs._pps("mailto: a@b") is None and cs._pps("ftp: file") is None
