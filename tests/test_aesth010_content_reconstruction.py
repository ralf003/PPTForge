from pptforge.design import content_semantics as cs

A = cs._Atom


def at(k="card", lb="", v="", **w):
    return A(kind=k, label=lb, value=v, **w)


def test_atom_helpers():
    f = at("card", "L", "v", width=2, height=1)
    far = at("card", "R", "w", left=8, width=4, height=1, order=1)
    assert len(cs._apply_row_grouping([f, far], slide_width=13.333, merged_flag=[])) == 2
    near = at("card", "R", "w", left=2.2, width=4, height=1, order=1)
    g = cs._apply_row_grouping([f, near], slide_width=13.333, merged_flag=[])
    assert len(g) == 1 and "w" in g[0].value
    a = at("plain", items=("a",), top=1, left=1, width=2, height=.4)
    b = at("plain", items=("b",), top=1.45, left=1, width=2, height=.05, order=1)
    c = at("plain", items=("，c",), top=1.55, left=1, width=2, height=.3, order=2)
    g = cs._mfa([a, b, c], merged_flag=[])
    assert len(g) == 2 and g[0].items == ("a",)
    m = at("plain", items=("a：",), top=1, left=1, width=2, height=.4)
    n = at("plain", items=("b",), top=1.45, left=1, width=2, height=.4, order=1)
    g = cs._mfa([m, n], merged_flag=[])
    assert len(g) == 1 and g[0].height > .8
    assert not cs._llc(["* a", "* b"]) and not cs._llc(["# a", "# b"])
    p = at("stat", "L", "12%", note="n")
    assert cs._apply_heading(p, "H") and p.label == "H" and "L" in p.note
    its, _ = cs._compress_blocks_to_bullets(
        [at("code", "", "tailC", top=9), at("card", "a", "1", top=1)])
    assert "tailC" in its[-1]
    sm, dr = cs._ccv("fn a() {\nlet x = 1;\nlet y = 2;\n}", 20)
    assert sm and cs._display_width(sm) <= 20 and any("let y" in x for x in dr)
