from pptforge.design import content_semantics as cs
from pptforge.design.content_semantics import SemanticUnit as U
from pptforge.design.content_semantics import SlideAtom as A
from pptforge.design.errors import DesignValidationError as DV

rec = cs.reconstruct_slide_atoms


def at(k="card", lb="", v="", **w):
    return A(kind=k, label=lb, value=v, **w)


def p(i, t, h, o=0, x=1):
    return at("plain", items=(i,), top=t, left=x, width=2, height=h, order=o, element_id="box")


def _u(e, t, z=12, x=1, y=1, w=4, h=.4, o=0, i=0, b=False):
    return U(e, "text", o, i, t, z, x, y, w, h, b)


def test_reconstruction_pipeline():
    assert rec([]) == ([], [], 0)
    line = "一段完整结论带文本示例。"
    bu = _u("body", line, 11, 1, 4, 10.5, .4)
    ats, lines, _ = rec([bu])
    assert ats == [] and len(lines) == 1 and isinstance(lines[0], cs.SlideTextLine)
    assert (
        lines[0].text, lines[0].left, lines[0].top, lines[0].width, lines[0].height,
        lines[0].order, lines[0].element_id, lines[0].size,
    ) == (line, 1, 4, 10.5, .4, 0, "body", 11)
    ats, lines, _ = rec([bu, _u("cap", "caption", 9, 1, 1, 2, .3, o=1)])
    assert len(lines) == 1 and lines[0].text == line
    assert len(ats) == 1 and ats[0].items == ("caption",)
    boxes = [_u("box", "A: 1", 12, 0, 0, 2, .5, o=0, i=0),
             _u("box", "B: 22", 12, 4, 0, 5, .8, o=1, i=1)]
    ats, _, _ = rec(boxes)
    cards = [a for a in ats if a.kind == "card"]
    assert {(c.label, c.width, c.height) for c in cards} == {
        ("A", 2, .5), ("B", 5, .8)
    }
    code = [_u("c", "fn a() {", 12, 1, 1, 4, .4, o=0, i=0),
            _u("c", "let x = 1;", 12, 1.5, 1.4, 4, .4, o=1, i=1),
            _u("c", "}", 12, .5, 1.8, 5, .4, o=2, i=2)]
    ats, _, _ = rec(code)
    assert len(ats) == 1 and ats[0].kind == "code" and ats[0].label == ""
    assert ats[0].value == "fn a() {\nlet x = 1;\n}"
    assert (ats[0].left, ats[0].top, round(ats[0].width, 2), round(ats[0].height, 2)) == (
        .5, 1, 5, 1.2)
    hd = [_u("f", "标题文字", 20, 1, 1, 4, .5, o=0, i=0),
          _u("f", "正文内容。", 12, 1, 1.4, 4, .5, o=1, i=1)]
    ats, _, _ = rec(hd)
    assert ats[0].kind == "card" and ats[0].label == "标题文字"
    fr = [_u("fr", "Overview：", 12, 1, 1, 4, .4, o=0, i=0),
          _u("fr", "a", 12, 1, 1.4, 4, .4, o=1, i=1),
          _u("fr", "b", 12, 1, 1.8, 4, .4, o=2, i=2)]
    ats, _, _ = rec(fr)
    assert ats[0].kind == "plain" and ats[0].display_text() == "Overview：a；b"
    long_text = "这是一段很长很长" * 20 + "。"
    ats, _, mg = rec([_u("outer", long_text, 12, 0, 0, 8, 5, o=0),
                      _u("child", "K: V", 12, 1, 1, 2, 1, o=1)])
    assert len(ats) == 1 and ats[0].kind == "card" and ats[0].label == ""
    assert long_text in ats[0].value and "K：V" in ats[0].value and mg >= 1
    ats, _, mg = rec([_u("cc", "fn a() {", 12, 0, 0, 10, 2, o=0, i=0),
                      _u("cc", "let x = 1;", 12, 0, 2, 10, 2, o=1, i=1),
                      _u("cc", "}", 12, 0, 4, 10, 2, o=2, i=2),
                      _u("cckid", "K: V", 12, 1, 1, 2, 1, o=3, i=3)])
    assert len(ats) == 1 and ats[0].kind == "code" and "K：V" in ats[0].value
    assert ats[0].value.count("\n") >= 3 and mg >= 1
    ats, _, mg = rec([_u("mp", "Line one。", 12, 0, 0, 8, 2, o=0, i=0),
                      _u("mp", "Line two。", 12, 0, 2, 8, 2, o=1, i=1),
                      _u("mpkid", "K: V", 12, 1, 1, 2, 1, o=2, i=2)])
    assert len(ats) == 1 and ats[0].kind == "card" and ats[0].label == ""
    assert ats[0].value == "Line one。Line two。K：V" and mg >= 1
    assert cs._rec_join_plain(["Line one。", "Line two。"]) == "Line one。Line two。"
    assert cs._rec_join_plain(["One.", "Two."]) == "One. Two."
    assert cs._rec_join_plain(["a", "b"]) == "a；b"
    assert "\n" in cs._rec_atom_bullet_text(at("code", "fn a", "x\ny"))
    ats, _, mg = rec([_u("pc", "Box: x", 12, 0, 0, 10, 6, o=0),
                      _u("cc2", "// note", 12, 1, 1, 2, .4, o=1, i=1),
                      _u("cc2", "let x = 1;", 12, 2, 2, 2, .4, o=2, i=2),
                      _u("cc2", "}", 12, 1, 3, 2, .4, o=3, i=3)])
    assert len(ats) == 1 and ats[0].kind == "card"
    assert ats[0].value == "x；// note\nlet x = 1;\n}" and mg >= 1
    ats, _, _ = rec([_u("py", "# load data", 12, 0, 0, 10, 2, o=0, i=0),
                     _u("py", "import pandas as pd", 12, 0, 2, 10, 2, o=1, i=1),
                     _u("py", 'df = pd.read_csv("x.csv")', 12, 0, 4, 10, 2, o=2, i=2)])
    assert len(ats) == 1 and ats[0].kind == "code" and ats[0].label == "load data"
    assert ats[0].value == '# load data\nimport pandas as pd\ndf = pd.read_csv("x.csv")'
    outer = at("card", "Out", "x", left=0, top=0, width=10, height=5, order=0, element_id="O")
    empty = at("plain", items=("",), left=1, top=1, width=1, height=1, order=1, element_id="E")
    mgs: list[int] = []
    got = cs._rec_absorb_containers([outer, empty], merged_flag=mgs)
    assert len(got) == 1 and got[0] is outer and mgs == [1]
    inner = at("card", "Inner", "i", left=8, top=1, width=3, height=1, order=1, element_id="I")
    grand = at("card", "Grand", "g", left=10.5, top=1, width=1, height=1, order=2,
               element_id="G")
    mgs2: list[int] = []
    got2 = cs._rec_absorb_containers([outer, inner, grand], merged_flag=mgs2)
    assert len(got2) == 1 and got2[0] is outer and "g" in outer.value and mgs2 == [1, 1]
    ats, _, mg = rec([_u("h", "Summary", 12, 1, 1, 4, .3, o=0),
                      _u("t1", "A: 1", 12, 1, 1.4, 2, .6, o=1),
                      _u("t2", "B: 2", 12, 3.2, 1.4, 2, .6, o=2)])
    assert len(ats) == 1 and ats[0].kind == "card" and ats[0].label == "Summary"
    assert ats[0].value == "A：1；B：2" and mg >= 2
    ats, _, _ = rec([_u("", "alpha。", 12, 1, 1, 2, .4, o=0),
                     _u("", "beta。", 12, 5, 3, 3, .5, o=1)])
    assert [(a.items, a.left, a.top, a.width, a.height) for a in ats] == [
        (("alpha。",), 1, 1, 2, .4), (("beta。",), 5, 3, 3, .5)]
    assert not cs._rec_is_code_block(["Region: APAC", "Owner: Bob", "Stage: Prod"])
    assert not cs._rec_is_code_block(["*one*", "*two*", "*three*"])
    assert not cs._rec_is_code_block(["参见 {x} 配置", "路径 a::b 说明", "说明 {y}"])
    assert cs._rec_is_code_block(["fn a() {", "let x = 1;", "}"])
    assert cs._rec_is_code_line("# load data") and not cs._rec_is_code_line("## Overview")
    assert cs._rec_is_code_block(["from x.y import Z", "def f():", "    return Z"])
    assert cs._rec_is_code_block(["from pathlib import Path", "import os", "print(Path.cwd())"])
    assert not cs._rec_is_code_block(["fn a() {", "let x = 1;", "if the cache is cold"])
    assert not cs._rec_is_code_block(["Revenue = $5M", "Cost = $2M", "Margin = $4M"])
    assert not cs._rec_is_code_block(["x = 1", "y = " + "2" * 110, "z = 3"])
    assert cs._rec_is_code_block(["x = 1", "y = 2", "z = x + y"])
    for prose in ("if the cache is cold", "for each region", "from the data below",
                  "class is in session"):
        assert not cs._rec_is_code_line(prose)
    assert not cs._rec_is_code_block(["if the cache is cold", "for each region",
                                      "from the data below"])
    assert not cs._rec_is_heading_atom(at("plain", items=("12%",), size=12))
    assert not cs._rec_is_heading_atom(at("plain", items=("Tier 2",), size=12))
    assert not cs._rec_is_heading_atom(at("plain", items=("Label: long",), size=12))
    assert cs._rec_is_heading_atom(at("plain", items=("标题",), size=12))
    assert not cs._rec_is_heading_atom(at("card", "A", "1", width=2, height=.3))
    r1 = at("card", "Region", "APAC", top=1, left=0, width=1.5, height=.3)
    r2 = at("card", "Owner", "Bob", top=1, left=2, width=1.5, height=.3, order=1)
    kc = at("card", "Keep", "v", top=1.4, left=0, width=3, height=.6, order=2)
    cs._rec_assign_headings([r1, r2, kc], merged_flag=[])
    assert kc.label == "Keep" and kc.value == "v" and not r1.consumed and not r2.consumed
    assert cs._rec_is_heading_atom(at("card", "H", "x", width=2, height=.3))
    assert cs._rec_parse_pair_strict("www.example.com: value") is None
    assert cs._rec_parse_pair_strict("mailto: a@b") is None
    assert cs._rec_parse_pair_strict("ftp: file") is None
    x, y, z = p("a", 1, .4), p("b", 1.45, .05, 1), p(",c", 1.55, .3, 2)
    assert len(cs._rec_merge_fragment_atoms([x, y, z], merged_flag=[])) == 2
    f1, f2 = p("a：", 1, .4), p("b", 1.45, .4, 1)
    f3 = p("，c", 1.9, .4, 2)
    fg = cs._rec_merge_fragment_atoms([f1, f2, f3], merged_flag=[])
    assert len(fg) == 1 and "c" in fg[0].items[0]
    ha = p("a：", 1, .4)
    hb = at("plain", items=("b",), top=1, left=3.1, width=2, height=.4, order=1,
            element_id="box")
    hg = cs._rec_merge_fragment_atoms([ha, hb], merged_flag=[])
    assert len(hg) == 1 and hg[0].width > 4
    ha2 = at("plain", items=("a：",), top=1, left=1, width=2, height=.4, element_id="A",
             group_id="g")
    hb2 = at("plain", items=("b",), top=1, left=3.1, width=2, height=.4, order=1,
             element_id="B", group_id="g")
    assert len(cs._rec_merge_fragment_atoms([ha2, hb2], merged_flag=[])) == 2
    va = at("plain", items=("a：",), top=1, left=1, width=2, height=.4, element_id="box")
    vb = at("plain", items=("b", "c"), top=1, left=1, width=2, height=.8, order=1,
            element_id="box")
    vm = cs._rec_merge_fragment_atoms([va, vb], merged_flag=[])
    assert len(vm) == 1 and vm[0].items == ("a：b", "c") and vm[0].value == "a：b；c"
    ba, bl, _ = rec([_u("bul", line, 11, 1, 4, 10.5, .4, b=True)])
    assert not bl and len(ba) == 1 and ba[0].kind == "plain" and ba[0].bullet
    ua, ul, _ = rec([_u("l1", "第一条完整结论带文本示例。", 11, 1, 5, 10.5, .4, o=1),
                     _u("l2", "第二条完整结论带文本示例。", 11, 2, 3, 10.5, .4, o=0)])
    assert not ua and [x.text for x in ul] == [
        "第二条完整结论带文本示例。", "第一条完整结论带文本示例。"]
    h1, h2 = (at("card", x, "x", top=1, width=2, height=.3) for x in ("H1", "H2"))
    tg = at("stat", "L", "12%", note="n", top=1.4, width=2, height=1, order=2)
    cs._rec_assign_headings([h1, h2, tg], merged_flag=[])
    assert tg.label == "H1：x" and "H2" not in tg.note
    f = at("card", "L", "v", width=2, height=1, group_id="g")
    far = at("card", "R", "w", left=8, width=4, height=1, order=1, group_id="g")
    near = at("card", "R", "w", left=2.2, width=4, height=1, order=1, group_id="g")
    ng = at("card", "R", "w", left=2.2, width=4, height=1, order=1)
    assert len(cs._rec_apply_row_grouping([f, far], slide_width=13.333, merged_flag=[])) == 2
    got = cs._rec_apply_row_grouping([f, near], slide_width=13.333, merged_flag=[])
    assert len(got) == 1 and "w" in got[0].value
    assert len(cs._rec_apply_row_grouping([f, ng], slide_width=13.333, merged_flag=[])) == 2
    fs = at("card", "Summary", "A：1", top=0, left=0, width=1.5, height=.4, group_id="g")
    ss = at("card", "Summary", "B：2", top=0, left=2, width=4, height=.4, order=1, group_id="g")
    sm = cs._rec_apply_row_grouping([fs, ss], slide_width=13.333, merged_flag=[])
    assert len(sm) == 1 and sm[0].value == "A：1；B：2"
    assert sm[0].display_text() == "Summary：A：1；B：2"


_bc = iter(range(10**6))


def u(e, tx, z=12, x=1, y=1, w=4, h=.4):
    return U(e, "text", next(_bc), 0, tx, z, x, y, w, h)


def B(us, **kw):
    return cs.reconstruct_slide_body(us, slide_index=1, slide_width=13.333,
                                     slide_height=7.5, title="T", kicker="", **kw)


def bs(r):
    return str([e.to_dict() for e in r.elements])


def h(r, *xs):
    return all(x in bs(r) for x in xs)


def K(lb, v, x=1, t=1, w=2, h=.5, o=0, note="", items=()):
    return at("card", lb, v, left=x, top=t, width=w, height=h, order=o, note=note, items=items)


def S(lb, v, x=1, t=1, w=2, h=.5, o=0, note="", items=()):
    return at("stat", lb, v, left=x, top=t, width=w, height=h, order=o, note=note, items=items)


def P(it=(), x=1, t=1, w=2, h=.4, o=0, lb="", v="", note=""):
    return at("plain", lb, v, items=it, left=x, top=t, width=w, height=h, order=o, note=note)


def test_body_foundation(monkeypatch):
    m = cs
    og = m._new_slide_element
    def bad(*a, **kw):
        if kw.get("kind") in ("text", "bullets"):
            raise DV("x")
        return og(**kw)
    monkeypatch.setattr(m, "_new_slide_element", bad)
    pr, bl = ["k"], {}
    assert not m._add(pr, bl, "text", text="x") and pr == ["k"] and bl == {}
    monkeypatch.setattr(m, "_new_slide_element", og)
    e2, b2 = [], {}
    assert m._add(e2, b2, "callout", text="a") and m._add(e2, b2, "callout", text="b")
    assert b2["callout"] == 2
    sm, dr = m._ccv("a=1;\nbb=2;\ncc=3;\n", 8)
    assert sm and m._display_width(sm) <= 8 and any("cc" in x for x in dr)
    s3, d3 = m._ccv("abcdefgh;\nz;\n", 6)
    assert s3 and s3 not in d3 and "abcdefgh;" not in d3
    assert any("gh" in x for x in d3) and "z;" in d3
    s2, d2 = m._ccv("a=1;\n" * 3, 12)
    assert s2.count("a=1;") + sum(x.count("a=1;") for x in d2) == 3
    dc = K("2026", "d", 1, 1, 2, .3)
    lo = K("K", "V", 1, 1.4, 2, .4, 1, "U")
    m3 = []
    att = m._rec_attach_below([dc, lo], merged_flag=m3)
    assert len(att) == 1 and "U" in att[0].value and m3 == [1]
    d2 = K("L", "v", 5, 1, 2, .4)
    pv = P((), 5, 1.5, 2, .4, 1, "", "P", "N")
    m4 = []
    at2 = m._rec_attach_below([d2, pv], merged_flag=m4)
    assert len(at2) == 1 and all(x in at2[0].value for x in ("P", "N"))
    sp = m._rec_split_long_pairs([m._new_label_value("L", "甲" * (m.MAX_ITEM_CHARS * 2))])
    assert len(sp) > 1 and all("续" not in x.label for x in sp)
    def kp(us, *its):
        w, ss = m._rec_emitted_streams([m._new_slide_element(kind="bullets", items=its)])
        return len(m._rec_kept_units([U("x", "text", 0, 0, x, 12, 1, 1, 2, .4) for x in us], w, ss))
    assert kp(["a", "abc"], "abc") == 1 and kp(["abcd"], "ab", "cd") == 1
    assert kp(["1", "12"], "12") == 1 and kp(["ab"], "xa", "b") == 0
    assert kp(["my_var", "a_"], "my_var", "a_") == 2
    p1 = P(("a",), 1, 1.5, 3, .4)
    p2 = P(("b",), 2, 1, 3, .4, 1)
    mp = []
    pm = m._rec_merge_plain_lines([p1, p2], merged_flag=mp)
    assert len(pm) == 1 and pm[0].items == ("b；a",) and mp == [1]
    vf, vs = P((), 1, 1, 3, .4, 0, "", "A", "B"), P((), 2, 1.5, 3, .4, 1, "", "C", "D")
    mv = []
    vm = m._rec_merge_plain_lines([vf, vs], merged_flag=mv)
    assert len(vm) == 1 and vm[0].items == ("A；B；C；D",) and vm[0].value == "" and mv == [1]
    ee, ef = P((), 1, 1), P((), 2, 1.5, 3, .4, 1)
    me = []
    assert len(m._rec_merge_plain_lines([ee, ef], merged_flag=me)) == 2 and me == []
    a, b = S("A", "1"), S("B", "2")
    assert m._rec_is_stat_layout([a, b], [a, b], 1, 6)
    its, _ = m._compress_blocks_to_bullets([K("A", "1", 1, 1, 2, .4), K("B", "2", 1, 1.3, 2, .4)])
    assert len(its) == 2
    its, _ = m._compress_blocks_to_bullets([at("code", "", "tC", top=9), K("a", "1", 1, 1, 2, .5)])
    assert "tC" in its[-1]
