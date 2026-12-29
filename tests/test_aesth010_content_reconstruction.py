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

_bo = 0


def bu(e, tx, z=12, x=1, y=1, w=4, h=.4):
    global _bo
    _bo += 1
    return U(e, "autoshape", _bo, 0, tx, z, x, y, w, h)


def br(us, **kw):
    return cs.reconstruct_slide_body(
        us, slide_index=1, slide_width=13.333, slide_height=7.5,
        title="T", kicker="", **kw)


def bs(res):
    return str([e.to_dict() for e in res.elements])


def bh(res, *xs):
    v = bs(res)
    assert all(x in v for x in xs)


def test_reconstruct_body_core(monkeypatch):
    st = [bu("s1", "x", 11), bu("s1", "424 MB", 32),
          bu("s2", "y", 11), bu("s2", "3.5 MB", 32)]
    tl = []
    for k, (a, b) in enumerate((("Q1", "底座"), ("Q2", "接口"), ("Q3", "生态"))):
        tl += [bu(f"t{k}", a, 16), bu(f"t{k}", b, 18)]
    orig = cs._new_slide_element
    ks = {"stat", "timeline"}

    def bad(*a, **kw):
        if kw.get("kind") in ks:
            raise DV("x")
        return orig(**kw)

    monkeypatch.setattr(cs, "_new_slide_element", bad)
    for us, xs in ((st, ("424 MB", "3.5 MB")), (tl, ("Q1", "Q3", "底座"))):
        res = br(us)
        assert res.elements[0].kind == "bullets" and res.role_hint == "key-points"
        bh(res, *xs)
    res = br([bu("s", "x", 11), bu("s", "424 MB", 32), bu("s", "注A", 10),
              bu("c", "A", 14), bu("c", "B", 10)])
    assert res.elements[0].kind == "bullets" and "注A" in bs(res)
    cd = [z for i in range(6)
          for z in (bu(f"c{i}", f"k{i}", 14), bu(f"c{i}", "甲" * 27 + f"xA{i}", 10))]
    res = br(cd)
    assert res.elements[0].kind == "cards" and len(res.elements[0].pairs) <= 6
    assert res.stats["trimmed_units"] >= 1 and any("xA" in x for x in res.archive_lines)
    for us, tag in (([bu("b", "甲" * 76 + "tA", 20)], "tA"),
        ([bu("c", "c", 14), bu("o", "结论：" + "丙" * 40 + "tC", 11)], "tC"),
        ([bu("s1", "x", 11), bu("s1", "424 MB", 32), bu("s2", "y", 11),
          bu("s2", "3.5 MB", 32), bu("ctx", "解释", 14),
          bu("ctx", "甲" * 41 + "tD", 10)], "tD")):
        res = br(us)
        assert tag not in bs(res) and any(tag in x for x in res.archive_lines)
        assert res.stats["trimmed_units"] >= 1 and res.stats["archived_lines"] >= 1
        assert res.stats["kept_units"] <= res.stats["source_units"]
    monkeypatch.setattr(cs, "MAX_CARDS", 4)
    cc = [bu(f"c{i}", f"k{i}:v{i}", 14) for i in range(3)]
    cc += [bu(f"o{i}", f"c{i} note tail{i}。", 11, .8, 4 + i * .5, 10.5, .35)
           for i in range(3)]
    res = br(cc)
    out = bs(res) + "".join(res.archive_lines)
    assert all(f"tail{i}" in out for i in range(3))
    monkeypatch.setattr(cs, "MAX_CARDS", 1)
    res = br([bu("q0", "k0", 11), bu("q0", "1%", 24), bu("q1", "k1", 11),
              bu("q1", "2%", 24), bu("q1", "nN1", 10)])
    assert any("nN1" in x for x in res.archive_lines)
    pr, bl = ["k"], {}
    ks.update(("text", "bullets"))
    assert not cs._add(pr, bl, "text", text="x") and pr == ["k"] and bl == {}
    res = br([bu("b", "tT", 20)])
    assert not res.elements and any("tT" in x for x in res.archive_lines)
    ks.clear()
    monkeypatch.setattr(cs, "MAX_CARDS", 6)
    ws = br([bu("o", " " * 70, 11, .8, 4, 10.5, .35)])
    assert not ws.elements and ws.stats["kept_units"] == 0
    assert ws.stats["dropped_units"] == 0 and not ws.needs_archive
    dup = br([U("p", "text", i, i, t, 16, 1, 1, 6, 4) for i, t in enumerate(["dup。"] * 5)])
    assert dup.stats["kept_units"] == 4 and dup.stats["dropped_units"] == 1
    assert dup.stats["archived_units"] == 1 and dup.needs_archive
    dates = [bu(f"d{i}", f"2027 Q{i + 1}: 阶段{i}", 14, .6 + i * 4.1, 1, 3.8, .6)
             for i in range(3)]
    dt = br(dates)
    assert len(dt.elements) == 1 and dt.elements[0].kind == "timeline"
    assert [p.label for p in dt.elements[0].pairs] == ["2027 Q1", "2027 Q2", "2027 Q3"]
    assert dt.role_hint == "timeline" and dt.block_counts.get("timeline") == 3
    grid = [bu(f"g{i}", f"指标{i}: 值{i}", 14, .6 + (i % 3) * 4.1,
               1 + (i // 3) * 1.2, 3.8, .8) for i in range(6)]
    gr = br(grid)
    assert len(gr.elements) == 1 and gr.elements[0].kind == "cards"
    assert len(gr.elements[0].pairs) == 6 and gr.role_hint == "cards"
    assert gr.block_counts.get("cards") == 6
    one = br([bu("one", "k: v", 14, 1, 1, 2, .6)])
    assert one.elements and one.elements[0].kind != "cards"
    assert one.block_counts.get("cards", 0) == 0 and one.role_hint in ("content", "key-points")
    res = br([bu("code", "fn a() {", 12), bu("code", "let x = 1;", 12),
              bu("code", "let y = 2;", 12)])
    out = bs(res) + "".join(res.archive_lines)
    assert res.elements and all(x in out for x in ("fn a() {", "let x = 1;", "let y = 2;"))
    assert res.stats["archived_lines"] >= 1 and res.needs_archive
    its, _ = cs._compress_blocks_to_bullets([
        at("card", "A", "1", top=1, left=1, width=2, height=.4),
        at("card", "B", "2", top=1.3, left=1, width=2, height=.4)])
    assert len(its) == 2
    its, _ = cs._compress_blocks_to_bullets(
        [at("code", "", "tC", top=9), at("card", "a", "1", top=1)])
    assert "tC" in its[-1]
    sm, dr = cs._ccv("fn a() {\nlet x = 1;\nlet y = 2;\n}", 20)
    assert sm and cs._display_width(sm) <= 20 and any("let y" in x for x in dr)
    monkeypatch.setattr(cs, "_new_slide_element", orig)
    ok_stat = br(st)
    assert ok_stat.elements[0].kind == "stat" and ok_stat.role_hint == "stat"
    assert isinstance(ok_stat.archive_lines, tuple)
    sm2, dr2 = cs._ccv("a = 1;\na = 1;\na = 1;\n", 12)
    assert sm2.count("a = 1;") + sum(x.count("a = 1;") for x in dr2) == 3
    seen: list[str] = []
    orig_mfa = cs._rec_merge_fragment_atoms

    def capture(atoms, *, merged_flag):
        seen.extend(a.element_id for a in atoms)
        return orig_mfa(atoms, merged_flag=merged_flag)

    monkeypatch.setattr(cs, "_rec_merge_fragment_atoms", capture)
    br([U("", "text", 0, 0, "甲", 12, 1, 1, 2, .4),
        U("", "text", 1, 1, "乙", 12, 4, 1, 2, .4)])
    assert len({x for x in seen if x}) >= 2
    monkeypatch.setattr(cs, "_rec_merge_fragment_atoms", orig_mfa)
    orig_shape = cs._rec_shape_atoms

    def heading_atoms(sid, pars):
        return [at("heading", "H", "lostHeadingText", items=("lostHeadingText",),
                   element_id=sid)]

    monkeypatch.setattr(cs, "_rec_shape_atoms", heading_atoms)
    lost = br([bu("x", "lostHeadingText", 12)])
    assert any("lostHeadingText" in line for line in lost.archive_lines)
    assert lost.stats["overflow_units"] >= 1 and lost.stats["kept_units"] == 0
    assert lost.stats["dropped_units"] >= 1 and lost.needs_archive
    monkeypatch.setattr(cs, "_rec_shape_atoms",
                      lambda sid, pars: [at("heading", "", "", element_id=sid)])
    emp = br([U("e", "text", 0, 0, "", 12, 1, 1, 2, .4)])
    assert not emp.archive_lines and emp.stats["overflow_units"] == 0
    assert not emp.needs_archive and not any("overflow_to_notes" in w for w in emp.warnings)
    def mixed_atoms(sid, pars):
        if sid == "emit":
            return [at("card", "cards", "value", left=0, top=0, width=2, height=.6,
                       element_id=sid)]
        return [at("heading", "", "", element_id=sid)]
    monkeypatch.setattr(cs, "_rec_shape_atoms", mixed_atoms)
    sub = br([bu("emit", "cards: value", 12, 1, 1, 2, .6),
              bu("lost", "cards", 12, 1, 2, 2, .5)])
    assert sub.stats["kept_units"] == 1 and sub.stats["dropped_units"] == 1
    monkeypatch.setattr(cs, "_rec_shape_atoms", orig_shape)


def test_reconstruct_body_archive_extra():
    ts = ["p1。", "p2。", "p3。", "p4。", "ovfP", "p6。", "p7。", "p8。"]
    res = br([U("p", "text", i, i, t, 16, 1, 1, 6, 4) for i, t in enumerate(ts)],
             raw_lines=tuple(f"r{i:03d}" for i in range(125)))
    assert res.needs_archive and len(res.archive_lines) <= cs.MAX_ARCHIVE_LINES
    assert any("ovfP" in x for x in res.archive_lines) and res.stats["overflow_units"] >= 1
    assert res.stats["dropped_units"] >= 1 and res.stats["archived_lines"] >= 1
    assert res.stats["kept_units"] < res.stats["source_units"]
    assert isinstance(res.archive_lines, tuple) and res.stats["archived_lines"] == len(
        res.archive_lines)
