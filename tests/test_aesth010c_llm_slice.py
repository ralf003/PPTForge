import json

from pptforge.design import content_outline as co
from pptforge.design import content_semantics as cs

rec = cs.reconstruct_slide_body
merge = cs.merge_notes_bounded
resolve = cs.resolve_llm_backend
warn = cs.semantic_warning_lines
SRC = "examples/product/ugly_decks/product_launch_ugly.pptx"
A, B, T = "发布周期压缩 25%", "上线成功率目标 99.5%", "发布目标与节奏"
AT, CT = "25%", "99.5%"
REPLY = ('{"title":"25%","elements":[{"kind":"bullets","items":["25%"]},'
         '{"kind":"callout","text":"99.5%"}],"notes":"备注"}')


class Fake:
    def __init__(self, response="", exc=None):
        self.response, self.exc, self.calls = response, exc, 0

    def complete(self, prompt):
        self.calls += 1
        if self.exc:
            raise self.exc
        return self.response


def u(t, o=0):
    return cs.SemanticUnit("s", "text", o, 0, t, 20.0, 1.0, 1.0, 6.0, 0.5)


def run(us, rp, ls=()):
    return rec(us, slide_index=2, slide_width=13.333, slide_height=7.5, title=T,
               kicker="", raw_lines=list(ls), llm_enabled=True,
               llm_backend=Fake(json.dumps(rp, ensure_ascii=False)))


def test_llm_ok_archive_groups_trim():
    f = Fake(REPLY)
    g = co.outline_from_pptx(SRC, semantic_refine=True, llm_backend=f)
    sl = g.outline.slides[1]
    assert f.calls == 4 and g.outline.slides[0].role == "cover"
    assert sl.title == AT and [e.kind for e in sl.elements] == ["bullets", "callout"]
    assert all(x in sl.notes for x in ("原文：", A, "备注"))
    assert g.semantic_stats["llm"]["applied"] == 1
    us = [u(A), u(B, 1)]
    r = run(us, json.loads(REPLY), [A, B])
    assert r.element_units == ((0,), (1,))
    m = merge("原文：A", r.llm_notes)
    assert "备注" in m and merge(m, "备注") == m
    assert len(merge("", "x" * 900)) <= 610
    lv = "字" * 26 + " 25%"
    tr = run([u(lv), u(B, 1)], {"title": AT, "elements": [
        {"kind": "cards", "pairs": [{"label": AT, "value": lv} for _ in range(5)]},
        {"kind": "callout", "text": B}]}, [lv, B])
    assert tr.stats["llm_status"] == "applied" and tr.block_counts == {"cards": 5, "callout": 1}
    assert tr.stats["trimmed_units"] >= 1 and lv in "\n".join(tr.archive_lines)


def test_llm_fallbacks():
    for kw, needle in (({"response": "not-json"}, "json_invalid"),
                       ({"exc": TimeoutError()}, "llm_fallback(timeout)"),
                       ({"exc": RuntimeError()}, "request_error_RuntimeError")):
        g = co.outline_from_pptx(SRC, semantic_refine=True, llm_backend=Fake(**kw))
        assert g.outline.slides[1].title == T and any(needle in w for w in g.semantic_warnings)
    off = Fake("x")
    d = co.outline_from_pptx(SRC, llm_backend=off)
    llm = d.semantic_stats["llm"]
    assert off.calls == 0 and llm["enabled"] is False and llm["error_code"] == ""
    un = co.outline_from_pptx(SRC, semantic_refine=True)
    llm = un.semantic_stats["llm"]
    assert llm["error_code"] == "llm_unavailable" and llm["fallback"] == 1
    assert un.warnings.count("llm_unavailable") == 1


def test_llm_grounding_guard_capacity():
    us = [u(A), u(B, 1)]
    for reply in ({"title": "57%", "elements": [{"kind": "bullets", "items": ["57%"]}]},
                  {"title": AT, "elements": [{"kind": "bullets", "items": ["NewRAG " + AT]}]}):
        r = run(us, reply, [A, B])
        assert r.stats["llm_reason"] == "ungrounded_output"
    b = Fake("{}")
    e = rec([], slide_index=1, slide_width=13.333, slide_height=7.5, title="C", kicker="",
            llm_enabled=True, llm_backend=b)
    assert b.calls == 0 and not e.elements
    assert e.title == "C" and e.stats["llm_reason"] == "no_source"
    ps = [{"label": AT, "value": CT} for _ in range(6)]
    c = run(us, {"title": AT, "elements": [
        {"kind": "cards", "pairs": ps}, {"kind": "callout", "text": CT}]}, [A, B])
    assert c.stats["llm_reason"] == "capacity_exceeded"


def test_llm_codes_warnings():
    assert resolve(None, enabled=False) == (None, "")
    m = object()
    assert resolve(m, enabled=True) == (m, "")
    assert resolve(None, enabled=True) == (None, "llm_unavailable")
    line = warn(3, {"llm_status": "\n" * 100, "llm_reason": " " * 250})[0]
    assert len(line) < 260 and " " not in line.split(": ", 1)[1] and "\n" not in line


def test_llm_legacy_placeholder_and_refine_precedence():
    off = Fake("x")
    d = co.outline_from_pptx(SRC, semantic_llm=True, llm_backend=off)
    llm = d.semantic_stats["llm"]
    assert off.calls == 0 and llm["enabled"] is False and llm["available"] is False
    assert llm["applied"] == 0 and any("AESTH-010b" in w for w in d.warnings)
    f = Fake(REPLY)
    both = co.outline_from_pptx(
        SRC, semantic_llm=True, semantic_refine=True, llm_backend=f)
    assert both.semantic_stats["llm"]["applied"] == 1 and f.calls == 4
    assert not any("AESTH-010b" in w for w in both.warnings)
