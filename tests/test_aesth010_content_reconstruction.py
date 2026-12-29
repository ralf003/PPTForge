from pptforge.design import content_semantics as cs


def at(k="card", lb="", v="", **w):
    return cs._Atom(kind=k, label=lb, value=v, **w)


def p(items, top, h, o=0):
    return at("plain", items=(items,), top=top, left=1, width=2, height=h, order=o)


def test_atom_helpers():
    f = at("card", "L", "v", width=2, height=1)
    far = at("card", "R", "w", left=8, width=4, height=1, order=1)
    assert len(cs._apply_row_grouping([f, far], slide_width=13.333, merged_flag=[])) == 2
    near = at("card", "R", "w", left=2.2, width=4, height=1, order=1)
    g = cs._apply_row_grouping([f, near], slide_width=13.333, merged_flag=[])
    assert len(g) == 1 and "w" in g[0].value
    a, b, c = p("a", 1, .4), p("b", 1.45, .05, 1), p(",c", 1.55, .3, 2)
    g = cs._mfa([a, b, c], merged_flag=[])
    assert len(g) == 2 and g[0].items == ("a",)
    m, n = p("a：", 1, .4), p("b", 1.45, .4, 1)
    g = cs._mfa([m, n], merged_flag=[])
    assert len(g) == 1 and g[0].height > .8
    assert not cs._llc(["* a", "* b"]) and not cs._llc(["# a", "# b"])
    its, _ = cs._compress_blocks_to_bullets(
        [at("code", "", "tC", top=9), at("card", "a", "1", top=1)])
    assert "tC" in its[-1]
    sm, dr = cs._ccv("fn a() {\nlet x = 1;\nlet y = 2;\n}", 20)
    assert sm and cs._display_width(sm) <= 20 and any("let y" in x for x in dr)
    va = at("card", "a", "1", left=1, top=1, width=2, height=1)
    vb = at("card", "b", "2", left=1, top=1.2, width=2, height=1, order=1)
    assert len(cs._compress_blocks_to_bullets([va, vb])[0]) == 2
    ha = p("a：", 1, .4)
    hb = at("plain", items=("b",), top=1, left=3.1, width=2, height=.4, order=1)
    hg = cs._mfa([ha, hb], merged_flag=[])
    assert len(hg) == 1 and hg[0].width > 4
    fg = cs._mfa([p("a：", 1, .4), p("b", 1.45, .4, 1), p("，c", 1.9, .4, 2)], merged_flag=[])
    assert len(fg) == 1 and "c" in fg[0].items[0]
    h1 = at("card", "H1", "x", top=1, width=2, height=.3)
    h2 = at("card", "H2", "x", top=1, width=2, height=.3)
    tg = at("stat", "L", "12%", note="n", top=1.4, width=2, height=1, order=2)
    cs._ah([h1, h2, tg], merged_flag=[])
    assert tg.label == "H1：x" and "H2" not in tg.note
