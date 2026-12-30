from __future__ import annotations

import pptforge.design.html_template as ht
from pptforge.design.html_template import DeckOutline, LabelValue, SlideElement, SlideSpec
from pptforge.design.html_templates import load_html_template


def _style(style_id: str):
    ctx = ht._build_context(
        style_id,
        load_html_template(style_id),
        density="standard",
        cover_density="standard",
    )
    return ht._STYLE_RENDERERS[style_id](
        ctx, DeckOutline(title="T", slides=(SlideSpec(role="cover", title="C"),))
    )


def _canvas() -> ht._SlideCanvas:
    return ht._SlideCanvas("content", "content", "")


def test_timeline_five_or_more_uses_two_lanes_and_stays_inside_box() -> None:
    style = _style("swiss")
    canvas = _canvas()
    pairs = tuple(
        LabelValue(label=f"2027 Q{i + 1}", value="阶段说明内容用于验证跨列排布与高度边界")
        for i in range(6)
    )
    style.el_timeline(
        canvas, SlideElement(kind="timeline", pairs=pairs), 100.0, 100.0, 1680.0, 588.0
    )
    bodies = [t for t in canvas.texts if t.role == "timeline-body"]
    assert len(bodies) == 6
    left = [t for t in bodies if t.x < 100.0 + 840.0]
    right = [t for t in bodies if t.x >= 100.0 + 840.0]
    assert len(left) == 3 and len(right) == 3
    for item in canvas.texts:
        assert 100.0 <= item.x and item.x + item.w <= 100.0 + 1680.0 + 0.5
        assert 100.0 <= item.y and item.y + item.h <= 100.0 + 588.0 + 0.5
        assert style.est(item.text, item.w, item.size_px, item.line_height) <= item.h + 0.01


def test_long_page_title_breaks_explicitly_within_width_and_box() -> None:
    for style_id in ("editorial", "swiss", "technical"):
        style = _style(style_id)
        canvas = _canvas()
        slide = SlideSpec(
            role="content",
            title="超长标题用于验证显式换行不会越界也不会产生孤字换行的问题",
            elements=(SlideElement(kind="text", text="正文"),),
        )
        max_h = style.type["page_title"] * 1.05 * 2.3
        end = style._add_title_block(
            canvas, slide, 100.0, 100.0, 420.0,
            max_size=style.type["page_title"], line_height=1.05,
        )
        title = next(t for t in canvas.texts if t.role == "title")
        assert "\n" in title.text
        assert all(
            ht._line_width_px(line, float(title.size_px)) <= title.w * 0.96 + 0.01
            for line in title.text.split("\n")
        )
        assert style.est(title.text, title.w, title.size_px, title.line_height) <= title.h + 0.01
        assert title.y + title.h <= 100.0 + max_h + 0.5
        assert end == round(100.0 + title.h)


def test_timeline_few_steps_stay_single_lane() -> None:
    style = _style("swiss")
    for n in (2, 3, 4):
        cv, pairs = _canvas(), tuple(LabelValue(f"P{i}", "阶段说明") for i in range(n))
        style.el_timeline(cv, SlideElement(kind="timeline", pairs=pairs), 100, 100, 1680, 588)
        assert sum(s.role == "timeline-band" for s in cv.shapes) == 1
        assert sum(s.role == "timeline-step-marker" for s in cv.shapes) == n
        assert any(s.role == "timeline-rule" for s in (*cv.shapes, *cv.lines))
        assert all(100 <= o.x and o.x + o.w <= 1780.5 and 100 <= o.y and o.y + o.h <= 688.5
                   for o in (*cv.texts, *cv.shapes))


def test_title_and_panel_shrink_respect_floor_and_original_text() -> None:
    style, calls = _style("editorial"), []

    def fake(text, w, h, mx, mn, lh=1.3, **kw):
        calls.append(text)
        return mn + 0.4

    style.fit = fake
    cv, title = _canvas(), "超长标题" * 30
    slide = SlideSpec(
        role="content", title=title, elements=(SlideElement(kind="text", text="正文"),)
    )
    style._add_title_block(cv, slide, 100, 100, 180, max_lines=1.0)
    t = next(x for x in cv.texts if x.role == "title")
    assert t.size_px == style.type["body"] and calls[1] == title
    calls.clear()
    pc, body = _canvas(), "很长的正文内容" * 30
    ht._draw_panel(
        style, pc, SlideElement(kind="text", text=body), 100, 100, 360, 180,
        fill="surface", stroke=None, text_color="ink", label_color="accent",
        line_color="rule", default_label="L",
    )
    b = next(x for x in pc.texts if x.role == "panel-body")
    assert b.size_px == style.type["footnote"] and calls[1] == body


def test_editorial_four_bullets_adapt_columns_to_content_width() -> None:
    style = _style("editorial")
    short = _canvas()
    style.el_bullets(
        short,
        SlideElement(
            kind="bullets",
            items=("现在：424 MB；关掉 18 个插件", "拆开之后：3.5 MB", "为什么调不动", "只改配置"),
        ),
        100.0,
        100.0,
        1680.0,
        584.0,
    )
    nums = [t for t in short.texts if t.role == "bullet-number"]
    assert len({round(t.x, 1) for t in nums}) == 2
    assert len({round(t.y, 1) for t in nums}) == 2
    assert all(t.valign == "middle" for t in short.texts if t.role.startswith("bullet"))
    long = _canvas()
    style.el_bullets(
        long,
        SlideElement(kind="bullets", items=("甲" * 60, "乙" * 60, "丙" * 60, "丁" * 60)),
        100.0,
        100.0,
        1680.0,
        584.0,
    )
    long_nums = [t for t in long.texts if t.role == "bullet-number"]
    assert len({round(t.x, 1) for t in long_nums}) == 1
    assert all(
        100.0 <= t.x and t.x + t.w <= 100.0 + 1680.0 + 0.5
        and 100.0 <= t.y and t.y + t.h <= 100.0 + 584.0 + 0.5
        for t in long.texts
    )


def test_cover_panel_body_wraps_inside_panel() -> None:
    for style_id in ("editorial", "swiss", "technical"):
        style = _style(style_id)
        canvas = _canvas()
        slide = SlideSpec(
            role="cover",
            title="封面标题",
            subtitle="架构组评审 · 示例人员 · 2026-01-01 · 约 30 分钟 · 会议说明",
        )
        style.layout_cover(canvas, slide, 0, 4)
        panel = next(s for s in canvas.shapes if s.role == "panel")
        body = next(t for t in canvas.texts if t.role == "panel-body")
        assert "\n" in body.text
        assert panel.x <= body.x and body.x + body.w <= panel.x + panel.w
        assert body.y >= panel.y and body.y + body.h <= panel.y + panel.h
        assert style.est(body.text, body.w, body.size_px, body.line_height) <= body.h + 0.01
