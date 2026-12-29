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


def bu(e, tx, z=12, x=1, y=1, w=4, h=.4):
    return U(e, "text", next(_bc), 0, tx, z, x, y, w, h)


def br(us, **kw):
    return cs.reconstruct_slide_body(us, slide_index=1, slide_width=13.333,
                                     slide_height=7.5, title="T", kicker="", **kw)


def bs(r):
    return str([e.to_dict() for e in r.elements])


def test_reconstruct_body_core(monkeypatch):
    ms, m = monkeypatch.setattr, cs
    def sh(fn):
        ms(m, "_rec_shape_atoms", fn)
    st = [bu("s1", "x", 11), bu("s1", "424 MB", 32), bu("s2", "y", 11),
          bu("s2", "3.5 MB", 32)]
    tl = [z for k, (a, b) in enumerate((("Q1", "底座"), ("Q2", "接口"), ("Q3", "生态")))
          for z in (bu(f"t{k}", a, 16), bu(f"t{k}", b, 18))]
    orig, ks = m._new_slide_element, {"stat", "timeline"}
    def bad(*a, **kw):
        if kw.get("kind") in ks:
            raise DV("x")
        return orig(**kw)
    ms(m, "_new_slide_element", bad)
    for us, xs in ((st, ("424 MB", "3.5 MB")), (tl, ("Q1", "Q3", "底座"))):
        r = br(us)
        assert r.elements[0].kind == "bullets" and r.role_hint == "key-points"
        assert all(x in bs(r) for x in xs)
    r = br([bu("s", "x", 11), bu("s", "424 MB", 32), bu("s", "注A", 10),
              bu("c", "A", 14), bu("c", "B", 10)])
    assert r.elements[0].kind == "bullets" and "注A" in bs(r)
    r = br([z for i in range(6)
              for z in (bu(f"c{i}", f"k{i}", 14), bu(f"c{i}", "甲" * 27 + f"xA{i}", 10))])
    assert r.elements[0].kind == "cards" and len(r.elements[0].pairs) <= 6
    assert r.stats["trimmed_units"] >= 1 and any("xA" in x for x in r.archive_lines)
    for us, tag in (([bu("b", "甲" * 76 + "tA", 20)], "tA"),
        ([bu("c", "c", 14), bu("o", "结论：" + "丙" * 40 + "tC", 11)], "tC"),
        ([bu("s1", "x", 11), bu("s1", "424 MB", 32), bu("s2", "y", 11),
          bu("s2", "3.5 MB", 32), bu("ctx", "解释", 14),
          bu("ctx", "甲" * 41 + "tD", 10)], "tD")):
        r = br(us)
        assert tag not in bs(r) and any(tag in x for x in r.archive_lines)
        assert (r.stats["trimmed_units"], r.stats["archived_lines"]) >= (1, 1)
        assert r.stats["kept_units"] < r.stats["source_units"]
    ms(m, "MAX_CARDS", 4)
    cc = [bu(f"c{i}", f"k{i}:v{i}", 14) for i in range(3)]
    cc += [bu(f"o{i}", f"c{i} note tl{i}。", 11, .8, 4 + i * .5, 10.5, .35)
           for i in range(3)]
    r = br(cc)
    out = bs(r) + "".join(r.archive_lines)
    assert all(f"tl{i}" in out for i in range(3))
    ms(m, "MAX_CARDS", 1)
    r = br([bu("q0", "k0", 11), bu("q0", "1%", 24), bu("q1", "k1", 11),
              bu("q1", "2%", 24), bu("q1", "nN1", 10)])
    assert any("nN1" in x for x in r.archive_lines)
    pr, bl = ["k"], {}
    ks.update(("text", "bullets"))
    assert not m._add(pr, bl, "text", text="x") and pr == ["k"] and bl == {}
    r = br([bu("b", "tT", 20)])
    assert not r.elements and any("tT" in x for x in r.archive_lines)
    ks.clear()
    ms(m, "MAX_CARDS", 6)
    ws = br([bu("o", " " * 70, 11, .8, 4, 10.5, .35)])
    s = ws.stats
    assert not ws.elements and s["kept_units"] == 0
    assert s["dropped_units"] == 0 and not ws.needs_archive
    dup = br([U("p", "text", i, i, t, 16, 1, 1, 6, 4) for i, t in enumerate(["d。"] * 5)])
    s = dup.stats
    assert (s["kept_units"], s["dropped_units"], s["archived_units"]) == (4, 1, 1)
    assert dup.needs_archive
    dt = br([bu(f"d{i}", f"Q{i + 1}: x", 14, .6 + i * 4.1, 1, 3.8, .6) for i in range(3)])
    assert len(dt.elements) == 1 and dt.elements[0].kind == "timeline"
    assert [p.label for p in dt.elements[0].pairs] == ["Q1", "Q2", "Q3"]
    assert dt.role_hint == "timeline" and dt.block_counts.get("timeline") == 3
    gr = br([bu(f"g{i}", f"K{i}: {i}", 14, .6 + (i % 3) * 4.1,
                1 + (i // 3) * 1.2, 3.8, .8) for i in range(6)])
    assert len(gr.elements) == 1 and gr.elements[0].kind == "cards"
    assert len(gr.elements[0].pairs) == 6 and gr.role_hint == "cards"
    assert gr.block_counts.get("cards") == 6
    one = br([bu("one", "k: v", 14, 1, 1, 2, .6)])
    assert one.elements and one.elements[0].kind != "cards"
    assert one.block_counts.get("cards", 0) == 0 and one.role_hint in ("content", "key-points")
    r = br([bu("code", "fn a() {", 12), bu("code", "let x = 1;", 12),
              bu("code", "let y = 2;", 12)])
    out = bs(r) + "".join(r.archive_lines)
    assert r.elements and all(x in out for x in ("fn a() {", "let x = 1;", "let y = 2;"))
    assert r.stats["archived_lines"] >= 1 and r.needs_archive
    its, _ = m._compress_blocks_to_bullets([
        at("card", "A", "1", top=1, left=1, width=2, height=.4),
        at("card", "B", "2", top=1.3, left=1, width=2, height=.4)])
    assert len(its) == 2
    its, _ = m._compress_blocks_to_bullets(
        [at("code", "", "tC", top=9), at("card", "a", "1", top=1)])
    assert "tC" in its[-1]
    sm, dr = m._ccv("fn a() {\nlet x = 1;\nlet y = 2;\n}", 20)
    assert sm and m._display_width(sm) <= 20 and any("let y" in x for x in dr)
    sm3, dr3 = m._ccv("abcdefghij;\nxyz;\n", 8)
    assert sm3 and sm3 not in dr3 and "abcdefghij;" not in dr3
    assert any("ij" in x for x in dr3) and "xyz;" in dr3
    ms(m, "_new_slide_element", orig)
    ok_stat = br(st)
    assert ok_stat.elements[0].kind == "stat" and ok_stat.role_hint == "stat"
    assert isinstance(ok_stat.archive_lines, tuple)
    sm2, dr2 = m._ccv("a=1;\n" * 3, 12)
    assert sm2.count("a=1;") + sum(x.count("a=1;") for x in dr2) == 3
    e2, b2 = [], {}
    assert m._add(e2, b2, "callout", text="a") and m._add(e2, b2, "callout", text="b")
    assert b2["callout"] == 2
    dc = at("card", "2026", "d", top=1, left=1, width=2, height=.3)
    lo = at("card", "K", "V", note="NU", top=1.4, left=1, width=2, height=.4, order=1)
    mg3 = []
    att = m._rec_attach_below([dc, lo], merged_flag=mg3)
    assert len(att) == 1 and "NU" in att[0].value and mg3 == [1]
    slots = ["xa", "b"]
    assert not m._rec_consume_slot_identity("ab", slots) and slots == ["xa", "b"]
    assert not m._rec_consume_slot_identity("abc", ["ab"])
    tsl = ["xabz"]
    assert m._rec_consume_slot_identity("ab", tsl) and tsl == ["xz"]
    p1 = at("plain", items=("a",), top=1.5, left=1, width=3, height=.4)
    p2 = at("plain", items=("b",), top=1, left=2, width=3, height=.4, order=1)
    mgp = []
    pm = m._rec_merge_plain_lines([p1, p2], merged_flag=mgp)
    assert len(pm) == 1 and pm[0].items == ("b；a",) and mgp == [1]
    seen: list[str] = []
    omf = m._rec_merge_fragment_atoms
    ms(m, "_rec_merge_fragment_atoms",
       lambda atoms, *, merged_flag: (seen.extend(a.element_id for a in atoms),
                                      omf(atoms, merged_flag=merged_flag))[1])
    br([U("", "text", 0, 0, "甲", 12, 1, 1, 2, .4),
        U("", "text", 1, 1, "乙", 12, 4, 1, 2, .4)])
    assert len({x for x in seen if x}) >= 2
    sh(lambda s, p: [at("unknown", "H", "lt", items=("lt",))])
    lost = br([bu("x", "lt", 12)])
    s = lost.stats
    assert any("lt" in line for line in lost.archive_lines)
    assert s["overflow_units"] >= 1 and s["kept_units"] == 0
    assert s["dropped_units"] >= 1 and lost.needs_archive
    sh(lambda s, p: [at("heading", "H", "hm", items=("hm",))])
    hd = br([bu("h", "hm", 12)])
    assert (hd.stats["kept_units"], hd.stats["dropped_units"]) == (1, 0)
    assert hd.headings == ("hm",) and hd.stats["headings"] == ["hm"]
    assert hd.stats["overflow_units"] == 0 and not hd.archive_lines and not hd.needs_archive
    sh(lambda s, p: [at("heading", "", "")])
    emp = br([U("e", "text", 0, 0, "", 12, 1, 1, 2, .4)])
    assert not emp.archive_lines and emp.stats["overflow_units"] == 0
    assert not emp.needs_archive and not any("overflow_to_notes" in w for w in emp.warnings)
    sh(lambda s, p: [at("card", "K", "V", note="NT", items=("IT",), left=0, top=0,
                             width=2, height=.6)] if s == "e" else [at("unknown", "", "")])
    sub = br([bu("e", "K: V", 12, 1, 1, 2, .6), bu("l", "cards", 12, 1, 2, 2, .5)])
    assert (sub.stats["kept_units"], sub.stats["dropped_units"]) == (1, 1)
    assert all(x in bs(sub) for x in ("IT", "NT"))
    w = br([bu("x", "o", 12)], raw_lines=("r",))
    assert w.needs_archive and "r" in w.archive_lines
    a, b = at("stat", "A", "1"), at("stat", "B", "2")
    assert m._rec_is_stat_layout([a, b], [a, b], 1, 6)
    sh(lambda s, p: [
        at("stat", "A", "1", note="SN", items=("SI",), left=1, top=1, width=2, height=.5),
        at("stat", "B", "2", left=4, top=1, width=2, height=.5, order=1),
        at("card", "C", "v", note="ON", items=("OI",), left=7, top=1, width=2, height=.5,
           order=2)])
    si = br([bu("x", "A: 1", 12)])
    assert si.elements[0].kind == "stat" and all(x in bs(si) for x in ("SI", "SN", "ON", "OI"))
    sh(lambda s, p: [
        at("card", "K", "V", note="ON", items=("OI",), left=1, top=1, width=2, height=.5),
        at("plain", items=("pp",), left=4, top=1, width=2, height=.5)])
    mx = br([bu("x", "K: V", 12)])
    assert all(x in bs(mx) for x in ("OI", "ON", "pp"))
    sh(lambda s, p: [at("card", "", "", left=1, top=1, width=2, height=.5),
                          at("plain", items=("p",), left=4, top=1, width=2, height=.5)])
    ez = br([U("e", "text", 0, 0, "", 12, 1, 1, 2, .4)])
    assert ez.stats["overflow_units"] == 1 and ez.needs_archive
    sh(lambda s, p: [
        at("card", "A", "v", note="NN", items=("II",), left=1, top=1, width=2, height=.5),
        at("card", "", "", left=4, top=1, width=2, height=.5, order=1),
        *[at("plain", items=(f"p{i}",), left=1 + i * 2, top=3, width=1.5, height=.4,
             order=2 + i) for i in range(5)]])
    cp = br([bu("x", "A: v", 12)])
    assert all(x in bs(cp) for x in ("II", "NN")) and cp.stats["overflow_units"] >= 1
    assert cp.stats["merged_units"] == 4


def test_reconstruct_body_archive_extra():
    ts = ["p1。", "p2。", "p3。", "p4。", "ovp", "p6。", "p7。", "p8。"]
    r = br([U("p", "text", i, i, t, 16, 1, 1, 6, 4) for i, t in enumerate(ts)],
             raw_lines=tuple(f"r{i:03d}" for i in range(125)))
    assert r.needs_archive and len(r.archive_lines) <= cs.MAX_ARCHIVE_LINES
    assert any("ovp" in x for x in r.archive_lines) and r.stats["overflow_units"] >= 1
    assert (r.stats["dropped_units"], r.stats["archived_lines"]) >= (1, 1)
    assert r.stats["kept_units"] < r.stats["source_units"]
    assert isinstance(r.archive_lines, tuple)
    assert r.stats["archived_lines"] == len(r.archive_lines)
