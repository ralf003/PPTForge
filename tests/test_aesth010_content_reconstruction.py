import json

from pptforge.design import content_semantics as cs
from pptforge.design.content_semantics import SemanticUnit as U
from pptforge.design.errors import DesignValidationError

_O = 0


def u(e, t, size=12, x=1, y=1, w=4, h=.4):
    global _O
    _O += 1
    return U(e, "autoshape", _O, 0, t, size, x, y, w, h)


def r(us, **k):
    return cs.reconstruct_slide_body(
        us, slide_index=1, slide_width=13.333, slide_height=7.5, title="T", kicker="", **k
    )


def s(res):
    return json.dumps([e.to_dict() for e in res.elements], ensure_ascii=False)


def has(res, *xs):
    v = s(res)
    assert all(x in v for x in xs), (xs, v)


def test_heading_stack_containment():
    plain = r([u("h", "标题1", y=1, w=3, h=.3), u("b", "正文甲。", y=1.75),
               u("b", "正文乙。", y=2.25)])
    has(plain, "标题1", "正文甲", "正文乙")
    assert not plain.needs_archive and not plain.archive_lines
    res = r([u("h", "标题2", y=1, w=3, h=.3), u("s1", "现在", 11, .5, 1.4, 4, .5),
             u("s1", "424 MB", 32, .5, 2, 3, .6),
             u("s1", "关掉 18 个插件后仍有 400MB", 10, .5, 2.7),
             u("s2", "拆开", 11, 5, 1.4, 4, .5), u("s2", "3.5 MB", 32, 5, 2, 3, .6),
             u("s2", "8.6MB", 10, 5, 2.7)])
    p = next(e for e in res.elements if e.kind == "stat").pairs[0]
    assert p.label == "标题2" and "现在" in p.note
    assert cs._display_width(p.note) <= cs.STAT_NOTE_UNITS
    assert any("400MB" in x for x in res.archive_lines)
    has(r([u("a", "容器A", 12, 0, 0, 6, 4), u("b", "容器B", 12, 4, 1, 3, 2),
           u("c", "内容C", 12, 6, 1.5, 2, 1)]), "容器A", "容器B", "内容C")
    v = s(r([u("h1", "主标", y=1, h=.3), u("h2", "副标", y=1.45, h=.3),
             u("bd", "正文一。", y=1.95, h=.6), u("bd", "正文二。", y=2.35, h=.6)]))
    assert all(v.count(x) == 1 for x in ("主标", "副标", "正文一", "正文二"))


def test_fallback_cards_tails(monkeypatch):
    stat = [u("s1", "现在", 11, .5, 1.4, 4, .7), u("s1", "424 MB", 32, .5, 2.2, 4, .7),
            u("s2", "拆开", 11, 5, 1.4, 4, .7), u("s2", "3.5 MB", 32, 5, 2.2, 4, .7)]
    tl = []
    dates = (("Q1", "底座"), ("Q2", "接口"), ("Q3", "生态"))
    for k, (x, y) in enumerate(dates):
        tl += [u(f"t{k}", x, 16, .5 + k * 2.6, 1.5, 4, .7),
               u(f"t{k}", y, 18, .5 + k * 2.6, 1.5, 4, .7)]
    orig = cs._new_slide_element
    kinds = {"stat", "timeline"}
    def bad(*a, **k):
        if k.get("kind") in kinds:
            raise DesignValidationError("x")
        return orig(**k)
    monkeypatch.setattr(cs, "_new_slide_element", bad)
    for us, subs in ((stat, ("424 MB", "3.5 MB")), (tl, ("Q1", "Q3", "底座"))):
        res = r(us)
        assert res.elements[0].kind == "bullets" and res.role_hint == "key-points"
        has(res, *subs)
    mx = [u("stat", "现在", 11, .5, 1.4), u("stat", "424 MB", 32, .5, 2, 3, .6),
          u("stat", "注A", 10, .5, 2.7), u("card", "方案", 14, 5, 1.4),
          u("card", "只改配置", 10, 5, 1.9)]
    res = r(mx)
    assert res.elements[0].kind == "bullets" and "注A" in s(res)
    cards = []
    for i in range(6):
        row, col = divmod(i, 3)
        x, y = .5 + col * 4.2, 1.5 + row * 2
        cards += [u(f"c{i}", f"k{i}", 14, x, y, 3.8, 1.5),
                  u(f"c{i}", "甲" * 35 + f"溢A{i}", 10, x, y, 3.8, 1.5)]
    res = r(cards)
    assert res.elements[0].kind == "cards" and len(res.elements[0].pairs) <= 6
    assert res.stats["overflow_units"] >= 1 and any("溢A" in x for x in res.archive_lines)
    for us, tag in (
        ([u("body", "甲" * 76 + "尾A", 20, 1, 1.5, 8, 1)], "尾A"),
        ([u("card", "要点", 14, 1, 1.5),
          u("callout", "结论：" + "丙" * 60 + "尾C", 11, 1, 5, 10.2, .4)], "尾C"),
        ([u("s1", "现在", 11, 1, 1.4, 4, .5), u("s1", "424 MB", 32, 1, 2, 3, .6),
          u("s2", "拆开", 11, 6, 1.4, 4, .5), u("s2", "3.5 MB", 32, 6, 2, 3, .6),
          u("ctx", "解释", 14, 1, 4.2, 5, .5),
          u("ctx", "甲" * 42 + "尾D", 10, 1, 4.7, 6, .5)], "尾D"),
    ):
        res = r(us)
        assert tag not in s(res) and any(tag in x for x in res.archive_lines)
        assert res.stats["trimmed_units"] >= 1 and res.stats["overflow_units"] >= 1
    kinds.clear()
    monkeypatch.setattr(cs, "MAX_CARDS", 4)
    cc = [u(f"c{i}", f"k{i}:v{i}", 14, .5 + i * 2, 1, 1.8, .5) for i in range(3)]
    cc += [u(f"o{i}", f"c{i} note tail{i}。", 11, .8, 4 + i * .5, 10.5, .35)
           for i in range(3)]
    res = r(cc)
    out = s(res) + "".join(res.archive_lines)
    assert all(f"tail{i}" in out for i in range(3))
    monkeypatch.setattr(cs, "MAX_CARDS", 1)
    sts = [u("q0", "k0", 11, .2, 1, 2.8, .4), u("q0", "1%", 24, .2, 1.5, 2.8, .5),
           u("q1", "k1", 11, 3.3, 1, 2.8, .4), u("q1", "2%", 24, 3.3, 1.5, 2.8, .5),
           u("q1", "nN1", 10, 3.3, 2, 2.8, .4)]
    res = r(sts)
    assert any("nN1" in x for x in res.archive_lines)
    pr, bl = ["k"], {}
    kinds.update(("text", "bullets"))
    assert not cs._add(pr, bl, "text", text="x") and pr == ["k"] and bl == {}
    res = r([u("b", "tT", 20, 1, 1.5, 8, 1)])
    assert not res.elements and any("tT" in x for x in res.archive_lines)
    its, _ = cs._compress_blocks_to_bullets(
        [cs._Atom(kind="code", label="", value="tailC", top=9),
         cs._Atom(kind="card", label="a", value="1", top=1)])
    assert "tailC" in its[-1]


def test_archive_extra():
    ts = ["p1。", "p2。", "p3。", "p4。", "ovfP", "p6。", "p7。", "p8。"]
    res = r([U("p", "text", i, i, t, 16, 1, 1, 6, 4) for i, t in enumerate(ts)],
            raw_lines=tuple(f"raw{i:03d}" for i in range(125)))
    assert res.needs_archive and len(res.archive_lines) <= cs.MAX_ARCHIVE_LINES
    assert any("ovfP" in x for x in res.archive_lines) and res.stats["overflow_units"] >= 1
