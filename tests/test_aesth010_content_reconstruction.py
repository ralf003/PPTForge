import json

from pptforge.design import content_semantics as cs
from pptforge.design.content_semantics import SemanticUnit as U
from pptforge.design.errors import DesignValidationError as DV

A = cs._Atom
_O = 0


def at(k="card", lb="", v="", **w):
    return A(kind=k, label=lb, value=v, **w)

def u(e, t, z=12, x=1, y=1, w=4, h=.4):
    global _O
    _O += 1
    return U(e, "autoshape", _O, 0, t, z, x, y, w, h)


def r(us, **k):
    return cs.reconstruct_slide_body(
        us, slide_index=1, slide_width=13.333, slide_height=7.5, title="T", kicker="", **k )


def s(res):
    return json.dumps([e.to_dict() for e in res.elements], ensure_ascii=False)


def has(res, *xs):
    v = s(res)
    assert all(x in v for x in xs), (xs, v)


def test_heading_and_row():
    p = r([u("h", "H1", y=1, w=3, h=.3), u("b", "b1。", y=1.75), u("b", "b2。", y=2.25)])
    has(p, "H1", "b1", "b2")
    assert not p.needs_archive and not p.archive_lines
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


def test_fallback_cards_tails(monkeypatch):
    st = [u("s1", "现在", 11, .5, 1.4, 4, .7), u("s1", "424 MB", 32, .5, 2.2, 4, .7),
          u("s2", "拆开", 11, 5, 1.4, 4, .7), u("s2", "3.5 MB", 32, 5, 2.2, 4, .7)]
    tl = []
    for k, (a, b) in enumerate((("Q1", "底座"), ("Q2", "接口"), ("Q3", "生态"))):
        tl += [u(f"t{k}", a, 16, .5 + k * 2.6, 1.5, 4, .7),
               u(f"t{k}", b, 18, .5 + k * 2.6, 1.5, 4, .7)]
    orig = cs._new_slide_element
    ks = {"stat", "timeline"}
    def bad(*a, **k):
        if k.get("kind") in ks:
            raise DV("x")
        return orig(**k)
    monkeypatch.setattr(cs, "_new_slide_element", bad)
    for us, xs in ((st, ("424 MB", "3.5 MB")), (tl, ("Q1", "Q3", "底座"))):
        res = r(us)
        assert res.elements[0].kind == "bullets" and res.role_hint == "key-points"
        has(res, *xs)
    res = r([u("s", "现在", 11, .5, 1.4), u("s", "424 MB", 32, .5, 2, 3, .6),
             u("s", "注A", 10, .5, 2.7), u("c", "A", 14, 5, 1.4), u("c", "B", 10, 5, 1.9)])
    assert res.elements[0].kind == "bullets" and "注A" in s(res)
    cd = []
    for i in range(6):
        x, y = .5 + (i % 3) * 4.2, 1.5 + (i // 3) * 2
        cd += [u(f"c{i}", f"k{i}", 14, x, y, 3.8, 1.5),
               u(f"c{i}", "甲" * 27 + f"溢A{i}", 10, x, y, 3.8, 1.5)]
    res = r(cd)
    assert res.elements[0].kind == "cards" and len(res.elements[0].pairs) <= 6
    assert res.stats["trimmed_units"] >= 1 and any("溢A" in x for x in res.archive_lines)
    for us, tag in ( ([u("b", "甲" * 76 + "尾A", 20, 1, 1.5, 8, 1)], "尾A"),
        ([u("c", "c", 14, 1, 1.5),
          u("o", "结论：" + "丙" * 40 + "尾C", 11, 1, 5, 10.2, .4)], "尾C"),
        ([u("s1", "现在", 11, 1, 1.4, 4, .5), u("s1", "424 MB", 32, 1, 2, 3, .6),
          u("s2", "拆开", 11, 6, 1.4, 4, .5), u("s2", "3.5 MB", 32, 6, 2, 3, .6),
          u("ctx", "解释", 14, 1, 4.2, 5, .5),
          u("ctx", "甲" * 41 + "尾D", 10, 1, 4.7, 6, .5)], "尾D"), ):
        res = r(us)
        assert tag not in s(res) and any(tag in x for x in res.archive_lines)
        assert res.stats["trimmed_units"] >= 1 and res.stats["archived_lines"] >= 1
        assert res.stats["kept_units"] < res.stats["source_units"]
    ks.clear()
    monkeypatch.setattr(cs, "MAX_CARDS", 4)
    cc = [u(f"c{i}", f"k{i}:v{i}", 14, .5 + i * 2, 1, 1.8, .5) for i in range(3)]
    cc += [u(f"o{i}", f"c{i} note tail{i}。", 11, .8, 4 + i * .5, 10.5, .35) for i in range(3)]
    res = r(cc)
    out = s(res) + "".join(res.archive_lines)
    assert all(f"tail{i}" in out for i in range(3))
    monkeypatch.setattr(cs, "MAX_CARDS", 1)
    res = r([u("q0", "k0", 11, .2, 1, 2.8, .4), u("q0", "1%", 24, .2, 1.5, 2.8, .5),
             u("q1", "k1", 11, 3.3, 1, 2.8, .4), u("q1", "2%", 24, 3.3, 1.5, 2.8, .5),
             u("q1", "nN1", 10, 3.3, 2, 2.8, .4)])
    assert any("nN1" in x for x in res.archive_lines)
    pr, bl = ["k"], {}
    ks.update(("text", "bullets"))
    assert not cs._add(pr, bl, "text", text="x") and pr == ["k"] and bl == {}
    res = r([u("b", "tT", 20, 1, 1.5, 8, 1)])
    assert not res.elements and any("tT" in x for x in res.archive_lines)
    its, _ = cs._compress_blocks_to_bullets( [at("code", "", "tailC", top=9),
         at("card", "a", "1", top=1)])
    assert "tailC" in its[-1]
    ks.clear()
    assert not r([u("o", " " * 70, 11, .8, 4, 10.5, .35)]).elements
    sm, dr = cs._ccv("fn a() {\nlet x = 1;\nlet y = 2;\n}", 20)
    assert sm and cs._display_width(sm) <= 20 and any("let y" in x for x in dr)
    res = r([u("code", "fn a() {", 12, 1, 1, 4, .4), u("code", "let x = 1;", 12, 1, 1, 4, .4),
             u("code", "let y = 2;", 12, 1, 1, 4, .4)])
    out = s(res) + "".join(res.archive_lines)
    assert res.elements and all(x in out for x in ("fn a() {", "let x = 1;", "let y = 2;"))
    assert res.stats["archived_lines"] >= 1 and res.needs_archive


def test_archive_extra():
    ts = ["p1。", "p2。", "p3。", "p4。", "ovfP", "p6。", "p7。", "p8。"]
    res = r([U("p", "text", i, i, t, 16, 1, 1, 6, 4) for i, t in enumerate(ts)],
            raw_lines=tuple(f"raw{i:03d}" for i in range(125)))
    assert res.needs_archive and len(res.archive_lines) <= cs.MAX_ARCHIVE_LINES
    assert any("ovfP" in x for x in res.archive_lines) and res.stats["overflow_units"] >= 1
    assert res.stats["dropped_units"] >= 1 and res.stats["archived_lines"] >= 1
    assert res.stats["kept_units"] < res.stats["source_units"]
