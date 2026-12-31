"""AESTH-011 第三片非卡片版式回归。"""

from __future__ import annotations

import json
from pathlib import Path

import pptforge.design.html_template as ht
from pptforge.design.html_native import convert_html_to_native
from pptforge.design.html_template import (
    DeckOutline,
    LabelValue,
    SlideElement,
    SlideSpec,
    outline_to_snapshot,
    render_html_deck,
)
from pptforge.design.html_templates import load_html_template
from pptforge.design.stylepacks import STYLEPACKS_DIR, get_stylepack

_FIXTURE = Path(__file__).parent / "fixtures" / "aesth011_demo_outline.json"


def _cols(layouts, key):
    return {s["slot"]: s["color_token"] for s in layouts[key]["slots"]}


def _ctx_style():
    ctx = ht._build_context(
        "swiss", load_html_template("swiss"), density="standard", cover_density="standard"
    )
    return ht._STYLE_RENDERERS["swiss"](ctx, DeckOutline(
        title="T", slides=(SlideSpec(role="cover", title="C"),)))


def _cv():
    return ht._SlideCanvas("content", "content", "")


def test_layouts3_metadata_and_tokens() -> None:
    kv = {"editorial": "accent", "swiss": "muted", "technical": "accent_alt"}
    new = ("diagram", "timeline", "statement-split", "kv", "metric-band", "matrix", "pull-quote")
    def nodup(pairs):
        keys = [k for k, _ in pairs]
        assert len(keys) == len(set(keys))
        return dict(pairs)
    for style in ("editorial", "swiss", "technical"):
        json.loads((STYLEPACKS_DIR / f"{style}.json").read_text(encoding="utf-8"),
                   object_pairs_hook=nodup)
        ly = get_stylepack(style).layouts
        for key in new:
            assert len(ly[key]["purpose"]) >= 4 and ly[key]["rules"] != ["x"]
        assert _cols(ly, "diagram") == {"group": "on_accent", "node": "ink"}
        assert _cols(ly, "timeline") == {"time": "ink", "step": "ink"}
        assert _cols(ly, "statement-split") == {"label": "ink", "note": "ink"}
        assert _cols(ly, "kv") == {"label": kv[style], "value": "ink"}


def test_layouts3_render_native_and_guards(tmp_path) -> None:
    outline = DeckOutline.from_dict(json.loads(_FIXTURE.read_text(encoding="utf-8")))
    for style in ("editorial", "swiss", "technical"):
        html = render_html_deck(outline, style).html
        assert 'data-pptf-role="diagram-node"' in html and "timeline-step" in html
        assert "<svg" not in html.lower() and "<img" not in html.lower()
        snap = outline_to_snapshot(outline, style)
        gates = convert_html_to_native(snap, tmp_path / style, canvas="wide").report["gates"]
        assert gates["static_ok"] and gates["ooxml_ok"] and gates["semantic_ok"]
        assert gates["editability_ok"] and gates["editability_native_object_ratio"] == 1.0
    style = _ctx_style()
    canvas = _cv()
    style.el_pull_quote(canvas, SlideElement(
        kind="pull-quote", title="很长的窄栏标题需要拟合",
        text="引语正文必须保留", caption="— 设计系统团队与协作方联合评审记录及备注"),
        100.0, 100.0, 220.0, 400.0)
    label = next(t for t in canvas.texts if t.role == "pull-quote-label")
    quote = next(t for t in canvas.texts if t.role == "pull-quote-text")
    attr = next(t for t in canvas.texts if t.role == "pull-quote-attribution")
    assert label.y + label.h < quote.y and quote.y + quote.h < attr.y + 0.5
    assert label.x + label.w <= 320.5 and quote.x + quote.w <= 320.5
    assert attr.y + attr.h <= 500.5 and attr.x + attr.w <= 320.5
    rcv = _cv()
    style.el_pull_quote(rcv, SlideElement(
        kind="pull-quote", title="栏", text="引语", caption="— 出处"), 100.0, 100.0, 800.0, 400.0)
    rail = next(s for s in rcv.shapes if s.fill == "rule")
    rattr = next(t for t in rcv.texts if t.role == "pull-quote-attribution")
    assert rattr.x + rattr.w <= rail.x + rail.w - 5
    empty = _cv()
    style.el_metric_band(empty, SlideElement(
        kind="metric-band", text="说明", pairs=(LabelValue(label="A", value="1"),)),
        100.0, 100.0, 300.0, 40.0)
    assert not empty.texts and not empty.shapes
    tl = _cv()
    style.el_timeline(tl, SlideElement(kind="timeline", pairs=tuple(
        LabelValue(label=f"P{i}", value="说明") for i in range(3))),
        100.0, 100.0, 500.0, 80.0)
    assert any(s.role == "timeline-band" for s in tl.shapes)
    assert all(100 <= o.x and o.x + o.w <= 600.5 and 100 <= o.y and o.y + o.h <= 180.5
               for o in (*tl.texts, *tl.shapes))


def test_pull_quote_colon_split_refits_within_box() -> None:
    style = _ctx_style()
    canvas = _cv()
    text = "版式不是装饰：语义变成可编辑秩序。"
    style.el_pull_quote(canvas, SlideElement(
        kind="pull-quote", title="栏", text=text, caption="— 出处"),
        100.0, 100.0, 1500.0, 500.0)
    quote = next(t for t in canvas.texts if t.role == "pull-quote-text")
    assert quote.text == "版式不是装饰：\n语义变成可编辑秩序。"
    assert style.est(quote.text, quote.w, quote.size_px, quote.line_height) <= quote.h + 0.01
    assert quote.y >= 100.0 and quote.y + quote.h <= 600.0
    degraded = _cv()
    long_text = "先验证一个足够长的冒号前句子内容：然后冒号后面也有足够长的句子内容用于换行"
    style.el_pull_quote(degraded, SlideElement(
        kind="pull-quote", title="栏", text=long_text, caption="— 出处"),
        100.0, 100.0, 800.0, 400.0)
    dquote = next(t for t in degraded.texts if t.role == "pull-quote-text")
    assert dquote.text == long_text
    assert dquote.size_px == style.fit(
        long_text, dquote.w, dquote.h, style.type["section"], style.type["item_name"], 1.2
    )
    assert style.est(dquote.text, dquote.w, dquote.size_px, dquote.line_height) <= dquote.h + 0.01


def test_cover_title_fits_one_line_inside_title_column() -> None:
    for sid in ("editorial", "swiss"):
        ctx = ht._build_context(
            sid, load_html_template(sid), density="standard", cover_density="standard"
        )
        style = ht._STYLE_RENDERERS[sid](
            ctx, DeckOutline(title="T", slides=(SlideSpec(role="cover", title="C"),))
        )
        canvas = _cv()
        style.layout_cover(
            canvas, SlideSpec(role="cover", title="版式演示"), 0, 7
        )
        title = next(t for t in canvas.texts if t.role == "title")
        panel = next(s for s in canvas.shapes if s.role == "panel")
        assert ht._wrapped_line_count(
            title.text, title.w, float(title.size_px), 0.0
        ) == 1 == ht._wrapped_line_count(
            title.text, title.w, float(title.size_px)
        )
        assert title.x + title.w <= panel.x


def test_pull_quote_no_colon_long_uses_multiline_fit() -> None:
    style = _ctx_style()
    canvas = _cv()
    text = "这是一段没有冒号的长引语用于验证多行拟合不会溢出文本框"
    style.el_pull_quote(canvas, SlideElement(
        kind="pull-quote", title="栏", text=text, caption="— 出处"),
        100.0, 100.0, 800.0, 400.0)
    quote = next(t for t in canvas.texts if t.role == "pull-quote-text")
    assert quote.text == text
    assert quote.size_px > style.type["item_name"]
    assert style.est(quote.text, quote.w, quote.size_px, quote.line_height) <= quote.h + 0.01


def test_pull_quote_colon_edge_cases_and_fallback() -> None:
    style = _ctx_style()
    long_edge = "一段用于验证尾部冒号不会产生空行的长引语："
    for text in (long_edge, "：" + long_edge):
        canvas = _cv()
        style.el_pull_quote(canvas, SlideElement(
            kind="pull-quote", title="栏", text=text, caption="— 出处"),
            100.0, 100.0, 800.0, 400.0)
        quote = next(t for t in canvas.texts if t.role == "pull-quote-text")
        assert "\n" not in quote.text
        assert style.est(quote.text, quote.w, quote.size_px, quote.line_height) <= quote.h + 0.01
    ascii_canvas = _cv()
    style.el_pull_quote(ascii_canvas, SlideElement(
        kind="pull-quote", title="栏",
        text="Design is not decoration: meaning turns into editable order in every slide",
        caption="— 出处"), 100.0, 100.0, 800.0, 400.0)
    ascii_quote = next(t for t in ascii_canvas.texts if t.role == "pull-quote-text")
    assert ascii_quote.text.startswith("Design is not decoration:\n")
    assert style.est(
        ascii_quote.text, ascii_quote.w, ascii_quote.size_px, ascii_quote.line_height
    ) <= ascii_quote.h + 0.01
    for text in (
        "会议时间 10:30 开始，请大家准时参加并预留讨论时间",
        "比例 3:1 的对比关系需要保持稳定以便评审确认",
        "参见 https://example.com/docs/guide 获取完整说明与示例",
        "版本 v1.2:3 已经发布，请升级后验证兼容性与行为",
    ):
        canvas = _cv()
        style.el_pull_quote(canvas, SlideElement(
            kind="pull-quote", title="栏", text=text, caption="— 出处"),
            100.0, 100.0, 800.0, 400.0)
        q = next(t for t in canvas.texts if t.role == "pull-quote-text")
        assert q.text == text
        assert style.est(q.text, q.w, q.size_px, q.line_height) <= q.h + 0.01
    fallback = _cv()
    fallback_text = "一二三四五六七八九十：甲乙"
    style.el_pull_quote(fallback, SlideElement(
        kind="pull-quote", title="栏", text=fallback_text, caption="— 出处"),
        100.0, 100.0, 800.0, 160.0)
    fquote = next(t for t in fallback.texts if t.role == "pull-quote-text")
    assert fquote.text == fallback_text
    assert fquote.size_px > style.type["item_name"]
    assert style.est(fquote.text, fquote.w, fquote.size_px, fquote.line_height) <= fquote.h + 0.01


def test_cover_title_long_falls_back_within_reserved_area() -> None:
    for sid, max_h in (("editorial", 460.0), ("swiss", 430.0)):
        ctx = ht._build_context(
            sid, load_html_template(sid), density="standard", cover_density="standard"
        )
        style = ht._STYLE_RENDERERS[sid](
            ctx, DeckOutline(title="T", slides=(SlideSpec(role="cover", title="C"),))
        )
        canvas = _cv()
        title_text = "非" * 40
        style.layout_cover(canvas, SlideSpec(role="cover", title=title_text), 0, 7)
        title = next(t for t in canvas.texts if t.role == "title")
        top = int(style.layout["cover_title_top_px"])
        assert ht._wrapped_line_count(
            title.text, title.w, float(title.size_px), 0.0
        ) > 1
        assert style.est(title.text, title.w, title.size_px, title.line_height) <= title.h + 0.01
        assert title.y == top and title.y + title.h <= top + max_h + 0.01


def test_cover_title_mid_length_prefers_multiline() -> None:
    for sid, max_h in (("editorial", 460.0), ("swiss", 430.0)):
        ctx = ht._build_context(
            sid, load_html_template(sid), density="standard", cover_density="standard"
        )
        style = ht._STYLE_RENDERERS[sid](
            ctx, DeckOutline(title="T", slides=(SlideSpec(role="cover", title="C"),))
        )
        canvas = _cv()
        style.layout_cover(canvas, SlideSpec(role="cover", title="非卡片版式演示"), 0, 7)
        title = next(t for t in canvas.texts if t.role == "title")
        top = int(style.layout["cover_title_top_px"])
        assert "\n" in title.text
        assert title.size_px >= 0.8 * style.type["cover_title"]
        assert style.est(title.text, title.w, title.size_px, title.line_height) <= title.h + 0.01
        assert title.y == top and title.y + title.h <= top + max_h + 0.01
        assert all(
            ht._line_width_px(line, float(title.size_px)) <= title.w + 0.01
            for line in title.text.split("\n")
        )


def test_statement_split_narrow_clamps_text_within_rows() -> None:
    style = _ctx_style()
    canvas = _cv()
    style.statement_split(
        canvas,
        SlideElement(kind="text", text="主张内容"),
        SlideElement(kind="kv", pairs=(
            LabelValue(
                label="这是一个非常长的窄宽标签内容用于测试溢出边界情况",
                value="长值" * 10,
                note="这是一段非常长的注释文本需要被截断以适配窄宽布局并避免溢出",
            ),
            LabelValue(label="短标签", value="值", note="短注释"),
        )),
        100.0, 100.0, 420.0, 360.0,
    )
    labels = [t for t in canvas.texts if t.role == "statement-split-label"]
    values = [t for t in canvas.texts if t.role == "statement-split-value"]
    notes = [t for t in canvas.texts if t.role == "statement-split-note"]
    assert len(labels) == len(values) == len(notes) == 2
    for label, value, note in zip(labels, values, notes, strict=True):
        assert label.y + label.h <= value.y + 0.01
        assert value.y + value.h <= note.y + 0.01
        assert note.y + note.h <= 100.0 + 360.0 + 0.01
        for item in (label, value, note):
            assert style.est(item.text, item.w, item.size_px, item.line_height) <= item.h + 0.01
    assert "…" in labels[0].text and "…" in values[0].text and "…" in notes[0].text


def test_cover_title_word_wrap_preserves_tokens_and_fits() -> None:
    for sid, max_h in (("editorial", 460.0), ("swiss", 430.0)):
        ctx = ht._build_context(
            sid, load_html_template(sid), density="standard", cover_density="standard"
        )
        style = ht._STYLE_RENDERERS[sid](
            ctx, DeckOutline(title="T", slides=(SlideSpec(role="cover", title="C"),))
        )
        for title_text in (
            "Design systems turn semantic structure into editable native objects",
            "Design systems turn structure:\ninto editable native objects",
        ):
            canvas = _cv()
            style.layout_cover(canvas, SlideSpec(role="cover", title=title_text), 0, 7)
            title = next(t for t in canvas.texts if t.role == "title")
            top = int(style.layout["cover_title_top_px"])
            assert "\n" in title.text
            assert title.text.replace("\n", " ") == title_text.replace("\n", " ")
            assert all(
                ht._line_width_px(line, float(title.size_px)) <= title.w * 0.96 + 0.01
                for line in title.text.split("\n")
            )
            assert style.est(
                title.text, title.w, title.size_px, title.line_height
            ) <= title.h + 0.01
            assert title.y + title.h <= top + max_h + 0.01


def test_fit_text_box_tiny_height_keeps_bounded_text_and_statement_draws() -> None:
    style = _ctx_style()
    shown, _, shown_h = style._fit_text_box(
        "很长的文本", 40.0, 5.0, style.type["caption"], style.type["footnote"], 1.2
    )
    assert shown and shown_h > 0.0
    canvas = _cv()
    style.statement_split(
        canvas,
        SlideElement(kind="text", text="主张"),
        SlideElement(kind="kv", pairs=(
            LabelValue(
                label="长标签内容用于测试", value="长值内容用于测试", note="长注释内容用于测试"
            ),
            LabelValue(label="标签二", value="值", note="注释"),
            LabelValue(label="标签三", value="值", note="注释"),
            LabelValue(label="标签四", value="值", note="注释"),
        )),
        100.0, 100.0, 420.0, 360.0,
    )
    ledger = [
        t for t in canvas.texts
        if t.role in ("statement-split-label", "statement-split-value", "statement-split-note")
    ]
    assert len(ledger) == 12
    for item in ledger:
        assert item.text.strip() and item.h > 0.0
        assert item.y + item.h <= 100.0 + 360.0 + 0.01
        assert style.est(item.text, item.w, item.size_px, item.line_height) <= item.h + 0.01
