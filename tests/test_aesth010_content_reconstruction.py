from pptforge.design import content_semantics as cs
from pptforge.design.content_semantics import SemanticUnit as U
from pptforge.design.content_semantics import SlideAtom as A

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


def B(us, **kw):
    return cs.reconstruct_slide_body(
        us, slide_index=1, slide_width=13.333, slide_height=7.5,
        title="T", kicker="", **kw)


def test_reconstruct_slide_body_core(monkeypatch):
    m = cs
    r = B([_u("p1", "第一条要点说明。", 12), _u("p2", "第二条要点说明。", 12)])
    e = r.elements[0]
    assert e.kind == "bullets" and e.items == ("第一条要点说明。", "第二条要点说明。")
    assert (r.role_hint, r.block_counts.get("bullets"), r.stats["kept_units"]) == (
        "key-points", 2, 2)
    assert not r.needs_archive and r.archive_lines == ()
    r = B([_u("c1", "名称一: 值一", 14), _u("c2", "名称二: 值二", 14)])
    e = r.elements[0]
    assert e.kind == "cards" and [(x.label, x.value) for x in e.pairs] == [
        ("名称一", "值一"), ("名称二", "值二")]
    assert r.role_hint == "cards" and r.block_counts.get("cards") == 2
    assert r.stats["kept_units"] == 2 and not r.needs_archive
    r = B([_u("c1", "A: 1", 14), _u("p1", "补充说明文本。", 12)])
    e = r.elements[0]
    assert e.kind == "bullets" and any("补充说明文本" in x for x in e.items)
    assert any("A" in x and "1" in x for x in e.items)
    r = B([_u("code", "// note", 12), _u("code", "a=1;", 12), _u("code", "bb=2;", 12)])
    assert r.elements
    texts = " ".join(
        [e.text or "" for e in r.elements] + [x.value for e in r.elements for x in e.pairs]
        + [x for e in r.elements for x in (e.items or ())]
        + list(r.archive_lines))
    assert "a=1;" in texts and "bb=2;" in texts
    line = "一段完整结论带文本示例。"
    r = B([_u("b", line, 11, 1, 4, 10.5, .4)])
    assert r.elements[0].kind == "callout" and line in r.elements[0].text
    r = B([_u("w", " " * 40, 12)])
    assert not r.elements and r.stats["kept_units"] == 0 and r.stats["dropped_units"] == 0
    assert not r.needs_archive and r.archive_lines == ()
    r = B([_u("b", "甲" * 76 + "tA", 20)])
    assert r.needs_archive and any("tA" in x for x in r.archive_lines)
    assert all("tA" not in (e.text or "") for e in r.elements)
    assert r.stats["trimmed_units"] >= 1 and r.stats["kept_units"] < r.stats["source_units"]
    w1 = at("plain", items=("wide",), top=1, left=1, width=8, height=.4)
    n2 = at("plain", items=("narrow",), top=1.2, left=1, width=2, height=.4, order=1)
    mg = []
    assert len(m._rec_merge_plain_lines([w1, n2], merged_flag=mg)) == 2 and mg == []
    vf = at("plain", "", "A", items=(), note="B", top=1, left=1, width=3, height=.3)
    vs = at("plain", "", "C", items=(), note="D", top=1.4, left=2, width=3, height=.3,
            order=1)
    mv = []
    pm = m._rec_merge_plain_lines([vf, vs], merged_flag=mv)
    assert len(pm) == 1 and pm[0].items == ("A；B；C；D",) and pm[0].value == ""
    assert pm[0].label == "" and pm[0].note == "" and mv == [1]
    class E:
        def to_dict(self):
            return {"label": "L", "value": "V", "items": ["ITEM"],
                    "pairs": [{"label": "P", "value": "Q"}]}
    ws, _ = m._rec_emitted_streams([E()])
    assert all(x in ws for x in ("item", "p", "q"))
    monkeypatch.setattr(m, "_trim_to_width", lambda text, limit: ("…" + text[:2], text[2:]))
    vis, dp = m._ccv("abcdefghij;\nklmnopqrst;\n", 8)
    assert vis and "abcdefghij;" in dp and "klmnopqrst;" in dp
    cl0 = m.SlideTextLine("first", 0, 4, 10.5, .4, 0, "c0", 11)
    cl1 = m.SlideTextLine("Op: Extra one", 0, 5, 10.5, .4, 1, "c1", 11)
    cd = [at("card", "A", "1", element_id="card0"), at("card", "B", "2", element_id="card1"),
          at("card", "C", "3", element_id="card2")]
    ex, rem = m._rec_expand_callout_cards(cd, [], [cl0, cl1], 6)
    assert len(ex) == 4 and len({a.element_id for a in ex}) == 4 and len(rem) == 1
    assert (ex[-1].left, ex[-1].top, ex[-1].width, ex[-1].height, ex[-1].order) == (
        0, 5, 10.5, .4, 1)
    assert ex[-1].label == "Op" and ex[-1].value == "Extra one"
    un = m.SlideTextLine("plain callout text", 0, 6, 10.5, .4, 2, "c2", 11)
    ex2, rem2 = m._rec_expand_callout_cards(cd, [], [cl0, un], 6)
    assert len(ex2) == 3 and len(rem2) == 2
    st = m._BodyRenderState()
    assert m._rec_render_card_branch([at("card", "", "V")], st, 6)
    e = st.els[0]
    assert e.kind in ("text", "bullets") and "V" in (e.text or "") + "".join(e.items or ())
    assert all(p.label != "-" for e in st.els for p in e.pairs)


_b1b2_body=B
def _b1b2_atom(kind,lb="",v="",x=1,t=1,w=2,h=.5,o=0,n="",it=()):
    return at(kind,lb,v,items=it,left=x,top=t,width=w,height=h,order=o,note=n)
def _b1b2_dump(r):
    return str([e.to_dict() for e in r.elements])
def _b1b2_has(r,*xs):
    return all(x in _b1b2_dump(r) for x in xs)
def _b1b2_shape(mp,atoms,units):
    mp.setattr(cs,"_rec_shape_atoms", lambda _e,_p:list(atoms))
    return _b1b2_body(units)
def _b1b2_reject(mp,kinds):
    old=cs._new_slide_element
    def reject_impl(**kw):
        if kw.get("kind") in kinds:
            raise cs.DesignValidationError("x")
        return old(**kw)
    mp.setattr(cs,"_new_slide_element",reject_impl)
def _b1b2_layout(r,kind,labels,n):
    e=r.elements[0]
    assert len(r.elements)==1 and e.kind==kind
    if labels is not None:
        assert [p.label for p in e.pairs]==labels
    assert len(e.pairs)==n and (r.role_hint,r.block_counts.get(kind))==(kind,n)
def test_fallback(monkeypatch):
    _b1b2_reject(monkeypatch,{"stat"})
    r=_b1b2_body([_u("s1","x",11),_u("s1","4%",32),_u("s2","y",11),_u("s2","3%",32)])
    assert r.elements[0].kind=="bullets" and r.role_hint=="key-points" and _b1b2_has(r,"4%","3%")
    _b1b2_reject(monkeypatch,{"text","bullets"})
    r=_b1b2_body([_u("b","tT",20)])
    assert not r.elements and r.needs_archive and any("tT" in x for x in r.archive_lines)
def test_layout(monkeypatch):
    r=_b1b2_body([_u(f"d{i}",f"Q{i+1}:x",14,1+i*4,1,3,.6) for i in range(3)])
    _b1b2_layout(r,"timeline",["Q1","Q2","Q3"],3)
    r=_b1b2_body([_u(f"g{i}",f"K{i}:{i}",14,1+i%3*4,1+i//3*2,3,.7) for i in range(6)])
    _b1b2_layout(r,"cards",None,6)
    assert (r.role_hint,r.block_counts.get("cards"),len(r.elements[0].pairs))==("cards",6,6)
    st=cs._BodyRenderState()
    cs._rec_render_timeline_branch(
        [_b1b2_atom("card",f"Q{i+1}","v",o=i) for i in range(3)],st,2)
    assert len(st.els)==1 and len(st.els[0].pairs)==2
    assert any("Q3" in x for x in st.ex) and st.ovu>=1 and st.overflow_chunks>=1
    st=cs._BodyRenderState()
    role=cs._rec_render_timeline_branch([_b1b2_atom("card","Q1"),_b1b2_atom("card","Q2")],st,6)
    assert role=="key-points" and st.els and st.els[0].kind in ("text","bullets")
    assert not st.els[0].pairs
    r=_b1b2_shape(monkeypatch,[_b1b2_atom("card","Q1"),_b1b2_atom("card","Q2"),_b1b2_atom("card","Q3")],
            [_u("x","",12,1,1,2,.4)])
    assert not r.elements and all(x in "".join(r.archive_lines) for x in ("Q1","Q2","Q3"))
    st=cs._BodyRenderState()
    role=cs._rec_render_timeline_branch(
        [_b1b2_atom("card","Q1"),_b1b2_atom("card","Q2","v"),_b1b2_atom("card","Q3","w")],st,6)
    assert role=="timeline" and [p.value for p in st.els[0].pairs]==["v","w"]
    assert "Q1" in str(st.els[0].to_dict())
    r=_b1b2_shape(monkeypatch,[_b1b2_atom("card","Q1"),_b1b2_atom("card","Q2","v"),
                              _b1b2_atom("card","Q3","w")],[_u("x","",12,1,1,2,.4)])
    assert r.elements[0].kind=="timeline" and [p.value for p in r.elements[0].pairs]==["v","w"]
    assert "Q1" in str(r.elements[0].to_dict())

_b1b2_eu=_u("e","",12,1,1,2,.4)
def _b1b2_branch(atoms,mc=6):
    st=cs._BodyRenderState()
    cs._rec_render_card_branch(atoms,st,mc)
    return st
def _b1b2_att(atoms):
    m=[]
    return cs._rec_attach_below(atoms,merged_flag=m),m

def test_stat_card(monkeypatch):
    r=_b1b2_shape(monkeypatch,[_b1b2_atom("stat","","42%"),_b1b2_atom("stat","","58%",o=1)],[_u("s","42%",24)])
    out=_b1b2_dump(r)+"".join(r.archive_lines)
    assert out.count("42%")==1 and out.count("58%")==1
    r=_b1b2_shape(monkeypatch,[_b1b2_atom("stat","指标","",n="说明"),_b1b2_atom("stat","B","2",o=1)],
               [_u("s","1",24)])
    assert r.elements and r.elements[0].kind=="stat" and _b1b2_has(r,"指标","说明")
    layout=cs._rec_is_stat_layout
    a,b=_b1b2_atom("stat","A","1"),_b1b2_atom("stat","B","2")
    assert layout([a,b],[a,b],0,6) and not layout([a,b],[a,b],1,6)
    stats=[_b1b2_atom("stat",f"S{i}","1%",o=i) for i in range(3)]
    cards=[_b1b2_atom("card",f"C{i}","v",o=i) for i in range(2)]
    assert not layout(stats,stats+cards,0,6)
    big=[_b1b2_atom("stat",f"T{i}","1%",o=i) for i in range(4)]
    huge=[_b1b2_atom("stat",f"U{i}","1%",o=i) for i in range(7)]
    assert layout(big,big,0,6) and not layout(huge,huge,0,6) and layout(huge,huge,0,7)
    monkeypatch.setattr(cs,"MAX_PAGE_BLOCKS",2)
    r=_b1b2_shape(monkeypatch,[_b1b2_atom("stat","A","1"),_b1b2_atom("stat","B","2"),
                              _b1b2_atom("stat","C","3")],[_u("x","1",24)])
    assert r.elements and r.elements[0].kind!="stat"
    monkeypatch.setattr(cs,"MAX_PAGE_BLOCKS",6)
    r=_b1b2_shape(monkeypatch,[_b1b2_atom("stat","A","1"),_b1b2_atom("stat","B","2"),
                              _b1b2_atom("stat","C","3")],[_u("x","1",24)])
    assert r.elements[0].kind=="stat"
    r=_b1b2_shape(monkeypatch,[_b1b2_atom("stat","A","1"),_b1b2_atom("stat","B","2"),
                              _b1b2_atom("card","C","3")],[_u("x","1",24)])
    assert r.elements[0].kind!="stat" and r.elements[0].items==("A：1","B：2","C：3")
    seen=[]
    orig=cs._trim_pair_budget
    def spy(ps,**kw):
        seen.append([p.label for p in ps])
        return orig(ps,**kw)
    monkeypatch.setattr(cs,"_trim_pair_budget",spy)
    st=cs._BodyRenderState()
    cs._rec_render_stat_branch([_b1b2_atom("stat","A","1"),_b1b2_atom("stat","B","2")],[],[],st,1)
    assert st.ovu>=1 and st.overflow_chunks>=1 and st.ex and seen==[["A"]]
    code=at("code","L","x=1;",note="N",order=1)
    st=_b1b2_branch([at("card","","v"),code])
    out=str([e.to_dict() for e in st.els])+"".join(st.ex)
    assert all(x in out for x in ("L","N"))
    r=_b1b2_shape(monkeypatch,[at("card","",""),
                              _b1b2_atom("code","","x=1;\ny=2;\n"+"z"*80)],[_u("x","1",12)])
    assert (r.stats["overflow_units"]>=1 and r.stats["overflow_lines"]>=1
            and r.stats["overflow_chunks"]>=1
            and any("overflow_to_notes" in w for w in r.warnings) and r.archive_lines)
    monkeypatch.setattr(cs,"_ccv", lambda value,limit:("",[]))
    st=_b1b2_branch([at("card","",""),code])
    assert "L；x=1;；N" in st.ex and st.ovu>=1 and st.overflow_chunks>=1
    monkeypatch.setattr(cs,"_ccv", lambda value,limit:("",["DROP"]))
    st=_b1b2_branch([at("card","",""),code])
    assert (st.ex==["L；x=1;；N"] and st.ovu==1 and st.overflow_lines==0
            and st.overflow_chunks==1)
    monkeypatch.setattr(cs,"_ccv", lambda value,limit:("SUM",["D1","D2"]))
    st=_b1b2_branch([at("card","",""),code])
    assert (st.ex==["D1","D2"] and st.ovu==1 and st.overflow_chunks==1
            and st.overflow_lines==2)
    monkeypatch.setattr(cs,"_ccv", lambda value,limit:("",[]))
    st=cs._BodyRenderState()
    st.ex=["L；x=1;；N"]
    cs._rec_render_card_branch([at("card","",""),code],st,6)
    assert (st.ex==["L；x=1;；N"] and st.ovu==0 and st.overflow_chunks==0
            and st.overflow_lines==0)
    class PlainEl:
        text="Vis"
        _private="Hid"
        extra="Noi"
        def items(self):
            return ["Cal"]
    ws,_=cs._rec_emitted_streams([PlainEl()])
    assert "vis" in ws and all(x not in ws for x in ("hid","noi","cal"))
    ws,_=cs._rec_emitted_streams([{"text":"DT","items":["DI"]}])
    assert "dt" in ws and "di" in ws
    for atoms,want in (([_b1b2_atom("card","","",1,1),_b1b2_atom("card","","",4,1)],[]),
                       ([_b1b2_atom("card","A","v",1,1),_b1b2_atom("card","B","w",4,1)],[1])):
        mf=[]
        st=cs._BodyRenderState()
        cs._rec_render_mixed_branch(atoms,[],st,0,mf)
        assert mf==want and sum(mf)==sum(want)
    st=cs._BodyRenderState()
    items,merged=cs._rec_compress_blocks_to_bullets(
        [_b1b2_atom("card","A","v"),_b1b2_atom("card","","",4),
         _b1b2_atom("plain","","",7,it=("p",))],st)
    assert items==["A：v；p"] and merged==2
    st=cs._BodyRenderState()
    one_items,one_merged=cs._rec_compress_blocks_to_bullets(
        [_b1b2_atom("card","A","v",1,1),_b1b2_atom("card","","",4,1)],st)
    assert one_items==["A：v"] and one_merged==1
    st=cs._BodyRenderState()
    empty_items,empty_merged=cs._rec_compress_blocks_to_bullets(
        [_b1b2_atom("card","","",1,1),_b1b2_atom("card","","",4,1)],st)
    assert empty_items==[] and empty_merged==0
    st=cs._BodyRenderState()
    note_items,note_merged=cs._rec_compress_blocks_to_bullets(
        [_b1b2_atom("note","L","V",1,1),_b1b2_atom("card","A","v",4,1)],st)
    assert any("L" in x and "V" in x for x in note_items)
    # fallback under capacity is rendered, not overflow
    atom=_b1b2_atom("card","L","V",1,1)
    monkeypatch.setattr(cs,"_rec_atom_any_text",lambda a:"")
    st=cs._BodyRenderState()
    role=cs._rec_render_mixed_branch([atom],[],st,6,[])
    assert not st.ex and st.ovu==0 and role
    rendered=str([e.to_dict() for e in st.els])
    assert "L" in rendered and "V" in rendered
    st=cs._BodyRenderState()
    cs._rec_render_mixed_branch([atom],[],st,0,[])
    assert st.ex and st.ovu>=1 and st.overflow_chunks>=1
    # callout expansion result flows through mixed without duplicate text
    cards=[at("card","A","1",element_id="card0"),at("card","B","2",element_id="card1"),
           at("card","C","3",element_id="card2")]
    cl0=cs.SlideTextLine("first",0,4,10.5,.4,0,"c0",11)
    cl1=cs.SlideTextLine("Op: Extra one",0,5,10.5,.4,1,"c1",11)
    ex,rem=cs._rec_expand_callout_cards(cards,[],[cl0,cl1],6)
    st=cs._BodyRenderState()
    cs._rec_render_mixed_branch(ex,[],st,6,[])
    assert rem==[cl0] and str([e.to_dict() for e in st.els]).count("Extra one")==1
    empty=_b1b2_branch([at("card","","")])
    assert not empty.els and empty.bk=={}


def test_overflow():
    r=_b1b2_body([x for i in range(6) for x in (_u(f"c{i}",f"k{i}",14),
                                               _u(f"c{i}","甲"*27+f"xA{i}",10))])
    e=r.elements[0]
    assert (e.kind=="cards" and len(e.pairs)<=6 and r.stats["trimmed_units"]>=1
            and any("xA" in x for x in r.archive_lines))
    r=_b1b2_body([_u("p",t,16,1,1,6,4) for t in "a。 b。 c。 d。 v f。 g。 h。".split()],
                 raw_lines=tuple(f"r{i:03d}" for i in range(125)))
    arc,s=r.archive_lines,r.stats
    assert (r.needs_archive and len(arc)<=cs.MAX_ARCHIVE_LINES and any("v" in x for x in arc)
            and s["overflow_units"]>=1 and (s["dropped_units"],s["archived_lines"])>=(1,1))
    r=_b1b2_body([_u(f"h{i}",f"K{i}: v{i}",14,1+i%3*4,1+i//3*2,3,.7)
                  for i in range(7)])
    e=r.elements[0]
    assert e.kind=="cards" and len(e.pairs)<=6
    assert r.stats["overflow_units"]>=1 and r.archive_lines
    st=cs._BodyRenderState()
    cs._rec_render_card_branch(
        [_b1b2_atom("card",f"T{i}","甲"*40,1+i,1,2,.5,i) for i in range(7)],st,6)
    assert st.ovu>=1 and st.tru>=1 and st.ex
    cl0=cs.SlideTextLine("first",0,4,10.5,.4,0,"c0",11)
    cl1=cs.SlideTextLine("Op: Extra one",0,5,10.5,.4,1,"c1",11)
    one=[at("card","A","1",element_id="card0")]
    ex,rem=cs._rec_expand_callout_cards(one,[],[cl0,cl1],6)
    assert ex==one and rem==[cl0,cl1]
def test_shape(monkeypatch):
    r=_b1b2_shape(monkeypatch,[_b1b2_atom("card","","")],[_b1b2_eu])
    assert ( not r.elements and not r.needs_archive and not r.archive_lines
            and r.stats["overflow_units"]==r.overflow_count==0)
def test_heading(monkeypatch):
    r=_b1b2_shape(monkeypatch,[at("heading","H","hm",items=("hm",))],[_u("h","hm",12)])
    s=r.stats
    assert ((r.headings,s["headings"])==(("hm",),["hm"]) and not r.elements and r.needs_archive
            and any("hm" in x for x in r.archive_lines) and s["kept_units"]==0
            and s["dropped_units"]>=1 and s["archived_units"]>=1 and s["overflow_units"]>=1)
    r=_b1b2_shape(monkeypatch,[at("heading","","",note="保留")],[_b1b2_eu])
    assert r.headings==("保留",) and any("保留" in x for x in r.archive_lines)
    from dataclasses import asdict
    snap=asdict(r)
    assert snap["headings"]==("保留",) and snap["stats"]["headings"]==["保留"]
    r=_b1b2_shape(monkeypatch,[at("heading","","")],[_b1b2_eu])
    assert ( not r.archive_lines and r.stats["overflow_units"]==0 and not r.needs_archive
            and not any("overflow_to_notes" in w for w in r.warnings))
def test_attach(monkeypatch):
    dc,lo=_b1b2_atom("card","2026","d",h=.3),_b1b2_atom("card","K","V",1,1.4,o=1,n="U")
    attached,got=_b1b2_att([dc,lo])
    assert len(attached)==1 and all(x in attached[0].value for x in ("K","V","U"))
    assert got==[1]
    with monkeypatch.context() as mp:
        r=_b1b2_shape(mp,[_b1b2_atom("card","2026","d",h=.3),
                          _b1b2_atom("card","K","V",1,1.4,2,.4,1,"U")],[_u("x","1",12)])
        assert r.elements and _b1b2_has(r,"K：V","U")
    block=_b1b2_atom("card","K","V")
    below=_b1b2_atom("plain","","补充",1,1.5,o=1)
    attached,pm=_b1b2_att([block,below])
    assert (len(attached)==1 and attached[0] is block and "补充" in block.value
            and pm==[1] and below.consumed)
    above,guard=_b1b2_atom("plain","","上方",1,.4),_b1b2_atom("card","K","V",o=1)
    untouched,_=_b1b2_att([above,guard])
    assert len(untouched)==2 and untouched[0] is above and guard.value=="V"
    date2,stat2=_b1b2_atom("card","2027","x",o=1),_b1b2_atom("stat","K","V",o=2)
    kept,no_date_merge=_b1b2_att([_b1b2_atom("card","2026","d",h=.3),date2,stat2])
    assert len(kept)==3 and not no_date_merge
    code=_b1b2_atom("code","L","x=1;")
    caption=_b1b2_atom("plain","","caption",1,1.5,o=1)
    attached,cm=_b1b2_att([code,caption])
    assert (len(attached)==1 and code.value=="x=1;" and "caption" in code.note
            and cm==[1])
    date,code2=_b1b2_atom("card","2026","d",h=.3),_b1b2_atom("code","L","x=1;",1,1.4,2,.5,o=1)
    kept,nm=_b1b2_att([date,code2])
    assert len(kept)==2 and nm==[] and not code2.consumed and code2.value=="x=1;"
    r=_b1b2_body([_u("b","K: V",14,1,1,4,.5),_u("p","caption below",12,1,1.5,4,.4)])
    assert (r.stats["kept_units"]==2 and r.stats["dropped_units"]==0
            and r.stats["trimmed_units"]==0 and not r.needs_archive
            and r.stats["merged_units"]>=1)
    tall_block=_b1b2_atom("card","K","V")
    tall_plain=_b1b2_atom("plain","","tall",1,1.5,2,2)
    kept,tm=_b1b2_att([tall_block,tall_plain])
    assert len(kept)==2 and tm==[] and not tall_plain.consumed and tall_block.value=="V"
    upper=_b1b2_atom("card","U","u",1,1,2,.4,o=0)
    lower=_b1b2_atom("card","L","l",1,1.5,2,.4,o=1)
    cap=_b1b2_atom("plain","","cap",1,2.0,2,.4,o=2)
    kept,st_m=_b1b2_att([upper,lower,cap])
    assert len(kept)==2 and st_m==[1] and "cap" in lower.value
    assert "cap" not in upper.value and cap.consumed
    dc_data=_b1b2_atom("card","2026","d",1,1,2,.3,o=0)
    mid_stat=_b1b2_atom("stat","M","m",1,1.4,2,.4,o=1)
    far_card=_b1b2_atom("card","X","x",1,2.1,2,.4,o=2)
    kept,dm=_b1b2_att([dc_data,mid_stat,far_card])
    assert len(kept)==3 and dm==[] and not far_card.consumed
    first=_b1b2_body([_u("b","K: V",14,1,1,4,.5), _u("p","caption below",12,1,1.5,4,.4)])
    second=_b1b2_body([_u("b2","K: V",14,1,1,4,.5), _u("p2","caption below",12,1,1.5,4,.4)])
    assert first.stats["merged_units"]==second.stats["merged_units"]==1
    zero_card=_b1b2_atom("card","K","V",1,1,2,0)
    zero_plain=_b1b2_atom("plain","","cap",1,1.2,2,0)
    kept,zm=_b1b2_att([zero_card,zero_plain])
    assert len(kept)==2 and zm==[] and not zero_plain.consumed
    zero_date=_b1b2_atom("card","2026","d",1,1,2,0)
    detail=_b1b2_atom("card","K","V",1,1.4,2,.4)
    kept,dm=_b1b2_att([zero_date,detail])
    assert len(kept)==2 and dm==[] and not detail.consumed
