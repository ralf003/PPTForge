"""AESTH-010a Part C：content_outline 集成与旧重建回归（适配当前 API）。"""

import json

import pytest
from pptx import Presentation
from pptx.util import Inches, Pt

from pptforge.design import content_semantics as cs
from pptforge.design.content_outline import outline_from_pptx
from pptforge.design.content_semantics import SemanticUnit as U
from pptforge.design.errors import DesignValidationError
from pptforge.design.html_template import LabelValue as LV

_O = 0


def u(e, t, size=12, x=1, y=1, w=4, h=.4):
    global _O
    _O += 1
    return U(e, "autoshape", _O, 0, t, size, x, y, w, h)


def r(us, **k):
    return cs.reconstruct_slide_body(
        us, slide_index=1, slide_width=13.333, slide_height=7.5, title="T", kicker="", **k
    )


def _txt(s, lines, x, y, w, h, size=12):
    b = s.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    f = b.text_frame
    f.word_wrap = True
    for i, v in enumerate([lines] if isinstance(lines, str) else lines):
        ln, sz = v if isinstance(v, tuple) else (v, size)
        run = (f.paragraphs[0] if i == 0 else f.add_paragraph()).add_run()
        run.text, run.font.size, run.font.name = ln, Pt(sz), "Microsoft YaHei"


def test_edge_band_missing_geometry():
    slides = [
        [
            U(f"p{i}:s0", "text", 0, 0, "重复小字正文", 10, 1, 3, 3, .3),
            U(f"p{i}:s1", "text", 1, 0, "缺失几何重复正文", 10, 1e9, 1e9, 3, 0),
            U(f"p{i}:s2", "text", 2, 0, "页脚固定文案", 9, 1, 7.2, 3, .26),
            U(f"p{i}:s3", "text", 3, 0, "重复正文段落", 12, 1, .8, 3, 5),
        ]
        for i in (1, 2, 3)
    ]
    p = cs.build_noise_profile(slides, slide_width=13.333, slide_height=7.5)
    c = cs.clean_slide_units(
        slides[0], slide_index=1, profile=p, slide_width=13.333, slide_height=7.5
    )
    assert p.repeated_texts == frozenset({"页脚固定文案"})
    kept = {x.text for x in c.kept}
    assert {"重复小字正文", "缺失几何重复正文", "重复正文段落"} <= kept
    assert "页脚固定文案" not in kept and "页脚固定文案" in c.raw_lines


def test_heading_empty_atom_guard():
    assert cs._rec_apply_heading(cs.SlideAtom(kind="plain", items=()), "H") is False


def test_stat_timeline_fallback_context():
    def st(e, o, i, t, sz, top, left):
        return U(e, "autoshape", o, i, t, sz, left, top, 4, .7)

    stat = [
        st("s1", 0, 0, "现在（常驻 Node 进程）", 11, 1.4, .5),
        st("s1", 1, 1, "424 MB", 32, 2.2, .5),
        st("s1", 2, 2, "关掉 18 个插件后仍有 400MB", 10, 3, .5),
        st("s2", 3, 0, "拆开之后（Rust 内核）", 11, 1.4, 5),
        st("s2", 4, 1, "3.5 MB", 32, 2.2, 5),
        st("s2", 5, 2, "带 HTTP 服务 8.6MB", 10, 3, 5),
        st("ctx", 6, 0, "为什么调不动", 11, 5, .5),
        st("ctx", 7, 1, "启动即加载太多", 10, 5.5, .5),
    ]
    tl = []
    for i, (d, ph) in enumerate(
        (("2027 Q1", "建底座"), ("2027 Q2", "通接口"), ("2027 Q3", "扩生态"))
    ):
        tl += [st(f"t{i}", i * 2, 0, d, 13, 1.5, .5 + i * 2.6),
               st(f"t{i}", i * 2 + 1, 1, ph, 15, 1.5, .5 + i * 2.6)]
    orig = cs._new_slide_element

    def bad(*a, **k):
        if k.get("kind") in ("stat", "timeline"):
            raise DesignValidationError("x", field="elements")
        return orig(**k)

    with pytest.MonkeyPatch.context() as m:
        m.setattr(cs, "_new_slide_element", bad)
        sr, tr = r(stat), r(tl)
    sv = json.dumps([e.to_dict() for e in sr.elements], ensure_ascii=False)
    tv = json.dumps([e.to_dict() for e in tr.elements], ensure_ascii=False)
    assert sr.elements[0].kind == "bullets" and sr.role_hint == "key-points"
    assert all(x in sv for x in ("424 MB", "3.5 MB", "为什么调不动", "启动即加载太多"))
    assert tr.elements[0].kind == "bullets" and tr.role_hint == "key-points"
    assert all(x in tv for x in ("2027 Q1", "2027 Q3", "建底座"))


def test_mixed_fallback_archive_and_notes():
    units = [
        u("stat", "现在", 11, .5, 1.4, 4, .5), u("stat", "424 MB", 32, .5, 2, 4, .5),
        u("stat", "关掉 18 个插件", 10, .5, 2.7, 4, .5),
        u("card", "方案", 14, 5, 1.4, 4, .5), u("card", "只改配置", 10, 5, 1.9, 4, .5),
    ]
    res = r(units, raw_lines=("现在", "424 MB", "关掉 18 个插件", "方案", "只改配置"))
    v = json.dumps([e.to_dict() for e in res.elements], ensure_ascii=False)
    assert res.elements[0].kind == "bullets" and "关掉 18 个插件" in v
    assert res.needs_archive and "关掉 18 个插件" in res.archive_lines
    items, ov, tm = cs.fallback_bullet_items(
        [LV(label="指标", value="12%", note="备注保留")], overflow_notes=[]
    )
    assert ov == 0 and tm == 0 and any("备注保留" in x for x in items)


def test_cards_long_overflow_archive():
    us = []
    for i in range(6):
        row, col = divmod(i, 3)
        x, y = .5 + col * 4.2, 1.5 + row * 2.0
        us += [u(f"card{i}", f"卡片{i}", 14, x, y, 3.8, 1.5),
               u(f"card{i}", "甲" * 305 + f"溢出标记{i}", 10, x, y, 3.8, 1.5)]
    res = r(us)
    assert res.elements and res.elements[0].kind == "cards" and len(res.elements[0].pairs) <= 6
    assert res.stats["overflow_units"] >= 1 and any("溢出标记" in x for x in res.archive_lines)


def test_bullet_callout_helpers_tails():
    tails = []
    items, tm = cs.trim_items_budget(["甲" * 76 + "要点尾部标记"], trimmed_notes=tails)
    assert tm == 1 and tails and "要点尾部标记" in tails[0]
    assert items and cs._display_width(items[0]) <= cs.bullet_limit(1)
    notes = []
    fi, ov, ft = cs.fallback_bullet_items(
        [LV(label="长项", value="乙" * 120 + "兜底尾部标记")], overflow_notes=notes
    )
    assert fi and ft >= 1 and ov == 0 and any("兜底尾部标记" in n for n in notes)


def test_atom_containment_and_row_notes():
    atoms = [cs.SlideAtom(kind="stat", label="指标", value="12%", note="统计备注标记",
                          left=0, top=0, width=2, height=1, order=0)]
    items, _ = cs._compress_blocks_to_bullets(atoms)
    assert items and "统计备注标记" in items[0]
    outer = cs.SlideAtom(kind="card", label="外容器", value="外部值", left=0, top=0,
                         width=6, height=4, order=0, element_id="outer")
    child = cs.SlideAtom(kind="stat", label="子项", value="10%", note="子项备注标记",
                         left=1, top=1, width=2, height=1, order=1, element_id="child")
    got = cs._rec_absorb_containers([outer, child], merged_flag=[])
    assert got and "子项备注标记" in got[0].value
    a1 = cs.SlideAtom(kind="card", label="行标题", value="行值", note="行备注一",
                      left=0, top=0, width=2, height=1, order=0, element_id="r1", group_id="g")
    a2 = cs.SlideAtom(kind="card", label="子卡", value="子值", note="行备注二",
                      left=2.2, top=0, width=4, height=1, order=1, element_id="r2", group_id="g")
    gr = cs._rec_apply_row_grouping([a1, a2], slide_width=13.333, merged_flag=[])
    assert gr and "行备注一" in gr[0].note and "行备注二" in gr[0].note


def test_archive_budget_char_and_extra():
    raw = [f"原始行{i:03d}" for i in range(130)]
    a = cs._extract_archive_lines(raw, extra=["尾部归档标记"])
    assert len(a) <= 120 and "尾部归档标记" in a and "原始行000" in a
    lr = ["甲" * 250 + f"{i:02d}" for i in range(40)]
    ac = cs._extract_archive_lines(lr, extra=["字符预算尾部标记"])
    assert "字符预算尾部标记" in ac and sum(len(x) + 1 for x in ac) <= 6000


def test_summary_archive_includes_full_raw_lines(tmp_path):
    prs = Presentation()
    prs.slide_width, prs.slide_height = Inches(13.333), Inches(7.5)
    prs.core_properties.title, prs.core_properties.author = "摘要归档", "测试"
    b = prs.slide_layouts[6]
    c = prs.slides.add_slide(b)
    _txt(c, "摘要归档", .8, 1.4, 9, .9, 36)
    su = prs.slides.add_slide(b)
    _txt(su, "下一步行动", .8, .6, 8.5, .8, 30)
    _txt(su, ["扩展至 20 个业务域", "引用来源：[1] 年度审计报告"], .8, 1.8, 8.5, 1.6, 18)
    _txt(su, "→", .2, .2, .4, .4, 9)
    su.notes_slide.notes_text_frame.text = "原始备注：保留"
    p = tmp_path / "summary_archive.pptx"
    prs.save(str(p))
    sm = outline_from_pptx(p).outline.slides[-1]
    assert sm.notes.startswith("原始备注：保留") and "原文：" in sm.notes
    assert "扩展至 20 个业务域" in sm.notes
