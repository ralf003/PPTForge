import itertools

import pytest

from pptforge.design import content_semantics as cs
from pptforge.design.content_semantics import SemanticUnit as U
from pptforge.design.content_semantics import SlideAtom as A
from pptforge.design.errors import DesignValidationError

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


def _slide_body(us, **kw):
    return cs.reconstruct_slide_body(
        us, slide_index=1, slide_width=13.333, slide_height=7.5,
        title="T", kicker="", **kw)


def test_reconstruct_slide_body_core(monkeypatch):
    m = cs
    r = _slide_body([_u("p1", "第一条要点说明。", 12), _u("p2", "第二条要点说明。", 12)])
    e = r.elements[0]
    assert e.kind == "bullets" and e.items == ("第一条要点说明。", "第二条要点说明。")
    assert (r.role_hint, r.block_counts.get("bullets"), r.stats["kept_units"]) == (
        "key-points", 2, 2)
    assert not r.needs_archive and r.archive_lines == ()
    r = _slide_body([_u("c1", "名称一: 值一", 14), _u("c2", "名称二: 值二", 14)])
    e = r.elements[0]
    assert e.kind == "cards" and [(x.label, x.value) for x in e.pairs] == [
        ("名称一", "值一"), ("名称二", "值二")]
    assert r.role_hint == "cards" and r.block_counts.get("cards") == 2
    assert r.stats["kept_units"] == 2 and not r.needs_archive
    r = _slide_body([_u("c1", "A: 1", 14), _u("p1", "补充说明文本。", 12)])
    e = r.elements[0]
    assert e.kind == "bullets" and any("补充说明文本" in x for x in e.items)
    assert any("A" in x and "1" in x for x in e.items)
    r = _slide_body([_u("code", "// note", 12), _u("code", "a=1;", 12), _u("code", "bb=2;", 12)])
    assert r.elements
    texts = " ".join(
        [e.text or "" for e in r.elements] + [x.value for e in r.elements for x in e.pairs]
        + [x for e in r.elements for x in (e.items or ())]
        + list(r.archive_lines))
    assert "a=1;" in texts and "bb=2;" in texts
    line = "一段完整结论带文本示例。"
    r = _slide_body([_u("b", line, 11, 1, 4, 10.5, .4)])
    assert r.elements[0].kind == "callout" and line in r.elements[0].text
    r = _slide_body([_u("w", " " * 40, 12)])
    assert not r.elements and r.stats["kept_units"] == 0 and r.stats["dropped_units"] == 0
    assert not r.needs_archive and r.archive_lines == ()
    r = _slide_body([_u("b", "甲" * 76 + "tA", 20)])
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


@pytest.fixture
def unit():
    counter = itertools.count()

    def make(element_id, text, size=12, x=1, y=1, w=4, h=.4, *,
             order=None, paragraph_index=0):
        index = next(counter) if order is None else order
        return U(element_id, "text", index, paragraph_index, text, size, x, y, w, h)

    return make


def _atom(kind, label, value, items=(), x=1, top=1, width=2, height=.5, order=0, note=""):
    return at(kind, label, value, items=items, left=x, top=top, width=width,
              height=height, order=order, note=note)


def _card(label, value, x=1, top=1, width=2, height=.5, order=0, note="", items=()):
    return _atom("card", label, value, items, x, top, width, height, order, note)


def _stat(label, value, x=1, top=1, width=2, height=.5, order=0, note="", items=()):
    return _atom("stat", label, value, items, x, top, width, height, order, note)


def _plain(items=(), x=1, top=1, width=2, height=.4, order=0, label="", value="", note=""):
    return _atom("plain", label, value, items, x, top, width, height, order, note)


def _result_json(result):
    return str([element.to_dict() for element in result.elements])


def _contains(result, *texts):
    rendered = _result_json(result)
    return all(text in rendered for text in texts)


def _reject_kinds(monkeypatch, kinds):
    original = cs._new_slide_element

    def reject(**kwargs):
        if kwargs.get("kind") in kinds:
            raise DesignValidationError("rejected element kind")
        return original(**kwargs)

    monkeypatch.setattr(cs, "_new_slide_element", reject)


def _shape_result(monkeypatch, atoms, units):
    def shape_atoms(_element_id, _paragraphs):
        return list(atoms)

    monkeypatch.setattr(cs, "_rec_shape_atoms", shape_atoms)
    return _slide_body(units)


def test_reconstruct_slide_body_fallback_outputs(monkeypatch, unit):
    _reject_kinds(monkeypatch, {"stat", "timeline"})
    stat_units = [unit("s1", "x", 11), unit("s1", "4%", 32),
                  unit("s2", "y", 11), unit("s2", "3%", 32)]
    timeline_units = [item for index, (label, value) in
                      enumerate((("Q1", "A"), ("Q2", "B"), ("Q3", "C")))
                      for item in (unit(f"t{index}", label, 16),
                                   unit(f"t{index}", value, 18))]
    for units, expected in ((stat_units, ("4%", "3%")),
                            (timeline_units, ("Q1", "Q3", "A"))):
        r = _slide_body(units)
        assert (r.elements and r.elements[0].kind == "bullets" and r.role_hint == "key-points"
                and _contains(r, *expected)), "fallback bullets expected"
    r = _slide_body([unit("s", "x", 11), unit("s", "4%", 32), unit("s", "N", 10),
                     unit("c", "A", 14), unit("c", "B", 10)])
    assert r.elements[0].kind == "bullets" and _contains(r, "N"), "mixed fallback"
    _reject_kinds(monkeypatch, {"text", "bullets"})
    r = _slide_body([unit("b", "tT", 20)])
    assert not r.elements and r.needs_archive and any(
        "tT" in x for x in r.archive_lines), "rejected element archived"


def test_reconstruct_slide_body_archives_overflow_and_budget(unit):
    cards = [item for index in range(6)
             for item in (unit(f"c{index}", f"k{index}", 14),
                          unit(f"c{index}", "甲" * 27 + f"xA{index}", 10))]
    r = _slide_body(cards)
    assert r.elements[0].kind == "cards" and len(r.elements[0].pairs) <= 6
    assert r.stats["trimmed_units"] >= 1 and any(
        "xA" in x for x in r.archive_lines), "trimmed card value archived"
    for units, tag in (([unit("b", "甲" * 76 + "tA", 20)], "tA"),
                       ([unit("c", "c", 14), unit("o", "结论：" + "丙" * 40 + "tC", 11)], "tC"),
                       ([unit("s1", "x", 11), unit("s1", "4%", 32), unit("s2", "y", 11),
                         unit("s2", "3%", 32), unit("ctx", "EX", 14),
                         unit("ctx", "甲" * 41 + "tD", 10)], "tD")):
        r = _slide_body(units)
        assert (tag not in _result_json(r) and any(tag in x for x in r.archive_lines)
                and (r.stats["trimmed_units"], r.stats["archived_lines"]) >= (1, 1)
                and r.stats["kept_units"] < r.stats["source_units"]), f"{tag} overflow archived"
    texts = ["a。", "b。", "c。", "d。", "v", "f。", "g。", "h。"]
    r = _slide_body(
        [unit("p", text, 16, 1, 1, 6, 4, order=index, paragraph_index=index)
         for index, text in enumerate(texts)],
        raw_lines=tuple(f"r{index:03d}" for index in range(125)))
    assert r.needs_archive and len(r.archive_lines) <= cs.MAX_ARCHIVE_LINES, "archive capped"
    assert any("v" in x for x in r.archive_lines) and r.stats["overflow_units"] >= 1
    assert (r.stats["dropped_units"], r.stats["archived_lines"]) >= (1, 1)
    assert r.stats["kept_units"] < r.stats["source_units"]
    assert isinstance(r.archive_lines, tuple) and r.stats["archived_lines"] == len(r.archive_lines)
    r = _slide_body([unit("x", "o", 12)], raw_lines=("r",))
    assert r.needs_archive and "r" in r.archive_lines


def test_reconstruct_slide_body_card_limits_and_layouts(monkeypatch, unit):
    monkeypatch.setattr(cs, "MAX_CARDS", 4)
    r = _slide_body([
        *[unit(f"c{index}", f"k{index}:v{index}", 14) for index in range(3)],
        *[unit(f"o{index}", f"c{index} note tl{index}。", 11, .8, 4 + index * .5, 10.5, .35)
          for index in range(3)]])
    assert all(f"tl{index}" in _result_json(r) + "".join(r.archive_lines)
               for index in range(3)), "limited cards archived"
    monkeypatch.setattr(cs, "MAX_CARDS", 1)
    r = _slide_body([unit("q0", "k0", 11), unit("q0", "1%", 24), unit("q1", "k1", 11),
                     unit("q1", "2%", 24), unit("q1", "nN1", 10)])
    assert any("nN1" in x for x in r.archive_lines)
    monkeypatch.setattr(cs, "MAX_CARDS", 6)
    r = _slide_body([unit("o", " " * 70, 11, .8, 4, 10.5, .35)])
    assert not r.elements and not r.needs_archive
    assert r.stats["kept_units"] == r.stats["dropped_units"] == 0
    r = _slide_body([unit("p", text, 16, 1, 1, 6, 4, order=index, paragraph_index=index)
                     for index, text in enumerate(["d。"] * 5)])
    assert (r.stats["kept_units"], r.stats["dropped_units"], r.stats["archived_units"]) == (4, 1, 1)
    r = _slide_body([unit(f"d{index}", f"Q{index + 1}: x", 14, .6 + index * 4.1, 1, 3.8, .6)
                     for index in range(3)])
    assert len(r.elements) == 1 and r.elements[0].kind == "timeline", "timeline element"
    assert [pair.label for pair in r.elements[0].pairs] == ["Q1", "Q2", "Q3"]
    assert (r.role_hint, r.block_counts.get("timeline")) == ("timeline", 3)
    r = _slide_body([unit(f"g{index}", f"K{index}: {index}", 14,
                          .6 + (index % 3) * 4.1, 1 + (index // 3) * 1.2, 3.8, .8)
                     for index in range(6)])
    assert len(r.elements) == 1 and r.elements[0].kind == "cards"
    assert len(r.elements[0].pairs) == 6 and r.block_counts.get("cards") == 6
    assert r.role_hint == "cards"
    r = _slide_body([unit("one", "k: v", 14, 1, 1, 2, .6)])
    assert r.elements and r.elements[0].kind != "cards"
    assert r.block_counts.get("cards", 0) == 0 and r.role_hint in ("content", "key-points")
    r = _slide_body([unit("code", "a=1;", 12), unit("code", "b=2;", 12),
                     unit("code", "c=3;", 12)])
    rendered = _result_json(r) + "".join(r.archive_lines)
    assert r.elements and all(x in rendered for x in ("a=1;", "b=2;", "c=3;"))
    assert r.stats["archived_lines"] >= 1 and r.needs_archive
    r = _slide_body([unit("s1", "x", 11), unit("s1", "4%", 32),
                     unit("s2", "y", 11), unit("s2", "3%", 32)])
    assert r.elements[0].kind == "stat" and r.role_hint == "stat"
    assert isinstance(r.archive_lines, tuple)
    captured = []
    original = cs._rec_merge_fragment_atoms

    def capture_ids(atoms, *, merged_flag):
        captured.extend(atom.element_id for atom in atoms)
        return original(atoms, merged_flag=merged_flag)

    monkeypatch.setattr(cs, "_rec_merge_fragment_atoms", capture_ids)
    _slide_body([U("", "text", 0, 0, "甲", 12, 1, 1, 2, .4),
                 U("", "text", 1, 1, "乙", 12, 4, 1, 2, .4)])
    assert len({element_id for element_id in captured if element_id}) >= 2


def test_reconstruct_slide_body_shape_fallback_paths(monkeypatch, unit):
    r = _shape_result(monkeypatch, [_plain((), 1, 1, 2, .4, 0, "", "P", "N")],
                      [unit("x", "P", 12)])
    assert _contains(r, "P", "N") and r.stats["kept_units"] == 1
    r = _shape_result(monkeypatch, [_card("", "V", 1, 1, 2, .6)], [unit("x", "V", 12)])
    assert "要点" not in _result_json(r)
    assert "-" not in [pair.label for element in r.elements for pair in element.pairs]
    r = _shape_result(monkeypatch, [at("u", "H", "lt", items=("lt",))], [unit("x", "lt", 12)])
    assert any("lt" in x for x in r.archive_lines)
    assert r.stats["overflow_units"] >= 1 and r.stats["kept_units"] == 0
    assert r.stats["dropped_units"] >= 1 and r.needs_archive

    def subtype_shape(element_id, _paragraphs):
        if element_id == "e":
            return [_card("K", "V", 0, 0, 2, .6, 0, "N", ("I",))]
        return [at("u", "", "")]

    monkeypatch.setattr(cs, "_rec_shape_atoms", subtype_shape)
    r = _slide_body([unit("e", "K: V", 12, 1, 1, 2, .6), unit("l", "cards", 12, 1, 2, 2, .5)])
    assert (r.stats["kept_units"], r.stats["dropped_units"]) == (1, 1) and _contains(r, "I", "N")
    r = _shape_result(monkeypatch, [_stat("A", "1", 1, 1, 2, .5, 0, "n", ("i",)),
                                    _stat("B", "2", 4, 1, 2, .5, 1),
                                    _card("C", "v", 7, 1, 2, .5, 2, "o", ("p",))],
                      [unit("x", "A: 1", 12)])
    assert r.elements[0].kind == "stat" and _contains(r, "i", "n", "o", "p"), "stat details"
    r = _shape_result(monkeypatch, [_card("K", "V", 1, 1, 2, .5, 0, "o", ("p",)),
                                    _plain(("pp",), 4, 1, 2, .5)], [unit("x", "K: V", 12)])
    assert _contains(r, "p", "o", "pp")
    r = _shape_result(monkeypatch, [_card("", "", 1, 1, 2, .5), _plain(("p",), 4, 1, 2, .5)],
                      [unit("e", "", 12, 1, 1, 2, .4)])
    assert r.stats["overflow_units"] == 0 and not r.archive_lines and not r.needs_archive
    r = _shape_result(monkeypatch, [_card("", "")], [unit("e", "", 12, 1, 1, 2, .4)])
    assert (not r.elements and not r.needs_archive and not r.archive_lines
            and r.stats["overflow_units"] == r.overflow_count == 0), "empty card clean"
    r = _shape_result(monkeypatch,
                      [_card("A", "v", 1, 1, 2, .5, 0, "n", ("i",)),
                       _card("", "", 4, 1, 2, .5, 1),
                       *[_plain((f"p{index}",), 1 + index * 2, 3, 1.5, .4, 2 + index)
                         for index in range(5)]], [unit("x", "A: v", 12)])
    assert _contains(r, "i", "n") and r.stats["overflow_units"] == 0
    assert r.stats["merged_units"] == 4 and not r.needs_archive


def test_reconstruct_slide_body_archives_heading_atoms(monkeypatch, unit):
    r = _shape_result(monkeypatch, [at("heading", "H", "hm", items=("hm",))],
                      [unit("h", "hm", 12)])
    assert (r.headings, r.stats["headings"]) == (("hm",), ["hm"])
    assert not r.elements and r.needs_archive and any("hm" in x for x in r.archive_lines)
    assert r.stats["kept_units"] == 0 and r.stats["dropped_units"] >= 1
    assert r.stats["archived_units"] >= 1 and r.stats["overflow_units"] >= 1
    r = _shape_result(monkeypatch, [at("heading", "", "")], [unit("e", "", 12, 1, 1, 2, .4)])
    assert (not r.archive_lines and r.stats["overflow_units"] == 0 and not r.needs_archive
            and not any("overflow_to_notes" in warning for warning in r.warnings))


def test_reconstruct_slide_body_stat_and_card_edge_cases(monkeypatch, unit):
    r = _shape_result(monkeypatch, [_stat("", "42%", top=1), _stat("", "58%", top=1.6, order=1)],
                      [unit("s", "42%", 24)])
    rendered = _result_json(r) + "".join(r.archive_lines)
    assert rendered.count("42%") == 1 and rendered.count("58%") == 1, "value appears once"
    r = _shape_result(monkeypatch, [_stat("A", "1", top=1), _stat("", "42%", top=1.6, order=1)],
                      [unit("s", "42%", 24)])
    assert r.elements and r.elements[0].kind == "stat"
    assert [(p.label, p.value) for p in r.elements[0].pairs] == [("A", "1")]
    rendered = str(r.elements[0].to_dict()) + "".join(r.archive_lines)
    assert rendered.count("42%") == 1
    state = cs._BodyRenderState()
    cs._rec_render_card_branch([at("card", "", "x=1;\n" * 80)], state, 6)
    assert state.els[0].kind == "bullets" and len(state.els[0].items) >= 2
    state = cs._BodyRenderState()
    cs._rec_render_card_branch([at("card", "", "v"), at("code", "L", "x=1;", note="N", order=1)],
                               state, 6)
    rendered = str([element.to_dict() for element in state.els]) + "".join(state.ex)
    assert all(key in rendered for key in ("L", "N"))
    empty = cs._BodyRenderState()
    cs._rec_render_card_branch([at("card", "", "")], empty, 6)
    assert not empty.els and empty.bk == {}, "empty card emits no element"


def test_rec_attach_below_and_stat_layout_helpers():
    date_card, lower_card = _card("2026", "d", 1, 1, 2, .3), _card("K", "V", 1, 1.4, 2, .4, 1, "U")
    merged = []
    attached = cs._rec_attach_below([date_card, lower_card], merged_flag=merged)
    assert len(attached) == 1 and "U" in attached[0].value and merged == [1]
    first, second = _stat("A", "1"), _stat("B", "2")
    assert cs._rec_is_stat_layout([first, second], [first, second], 1, 6)
