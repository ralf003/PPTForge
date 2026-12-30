from pptx import Presentation
from pptx.util import Inches, Pt

from pptforge.design.content_outline import outline_from_pptx


def _txt(s, lines, x, y, w, h, size=12):
    b = s.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    f = b.text_frame
    f.word_wrap = True
    for i, v in enumerate([lines] if isinstance(lines, str) else lines):
        ln, sz = v if isinstance(v, tuple) else (v, size)
        r = (f.paragraphs[0] if i == 0 else f.add_paragraph()).add_run()
        r.text, r.font.size, r.font.name = ln, Pt(sz), "Microsoft YaHei"
    return b


def _chrome(s, n):
    _txt(s, "星辰科技 · 内部资料", .62, .12, 5, .25, 9)
    _txt(s, "云原生网关年度复盘 · 架构评审", .62, 7.1, 8, .26, 9)
    _txt(s, str(n), 11.8, 7.1, 1, .26, 9)


def _build(tmp_path):
    prs = Presentation()
    prs.slide_width, prs.slide_height = Inches(13.333), Inches(7.5)
    prs.core_properties.title, prs.core_properties.author = "云原生网关年度复盘", "李四"
    b = prs.slide_layouts[6]
    c = prs.slides.add_slide(b)
    _txt(c, "云原生网关年度复盘", .8, 1.4, 9, 1, 36)
    _txt(c, "2026 年度架构评审", .8, 2.6, 9, .6, 20)
    _txt(c, ["汇报人：李四", "日期：2026-12"], .8, 4.8, 6, 1, 14)
    f = prs.slides.add_slide(b)
    _chrome(f, 2)
    _txt(f, "一图看懂", .62, .3, 4, .26, 10)
    _txt(f, "核心架构：三层两个契约", .62, .56, 11, .62, 28)
    _txt(f, "03", .25, 3.5, .8, .5, 14)
    _txt(f, "→", .25, 4.2, .6, .4, 14)
    _txt(f, [("入口层", 14), ("渠道 / UI / 账号", 10)], .62, 1.5, 3.9, 1.2)
    _txt(f, [("执行层", 14), ("AgentCore · Rust 内核", 10)], 4.7, 1.5, 3.9, 1.2)
    _txt(f, [("外置状态（可换）", 12), ("· Session 事件日志", 9), ("· Memory", 9),
             ("· 观测 / trace", 9)], 8.78, 1.5, 3.9, 1.5)
    _txt(f, "层与层之间只有两个契约：", .62, 2.95, 5.9, .4, 12)
    _txt(f, "HTTP/SSE（对外）和工具 ABI（对内）。", 6.6, 2.95, 5.9, .4, 12)
    _txt(f, "换任意一层，另外两层不动。", .62, 6.35, 12.09, .5, 11)
    o = prs.slides.add_slide(b)
    _chrome(o, 3)
    _txt(o, "超量要点页", .62, .56, 11, .62, 28)
    _txt(o, ["指标 A 提升 15%", "指标 B 覆盖 12 个区域", "指标 C 时延降至 78ms",
             "指标 D 可用性 99.95%", "指标 E 成本下降 20%", "指标 F 接入 4 个集群",
             "指标 G 引用来源 [1]", "指标 H 覆盖 14 个区域"], .62, 1.5, 8.5, 4.8, 16)
    tl = prs.slides.add_slide(b)
    _chrome(tl, 4)
    _txt(tl, "实施路线", .62, .56, 11, .62, 28)
    for i, (dt, ph, a1, a2) in enumerate((
        ("2027 Q1", "建底座", "内核 ABI 定稿", "Gateway 接入"),
        ("2027 Q2", "通接口", "统一适配层", "首个试点"),
        ("2027 Q3", "扩生态", "兼容第三方", "插件市场"),
        ("2027 Q4", "标杆复用", "端边云产品", "标准与精简"),
    )):
        x = .62 + i * 3.05
        _txt(tl, [(dt, 13), (ph, 15)], x, 1.55, 2.6, .7)
        _txt(tl, [a1, a2], x, 2.45, 2.55, .8, 10)
    _txt(tl, "Q1 判定标准：内核 RSS < 10MB，启动毫秒级。", .62, 5.3, 12.09, .6, 11)
    su = prs.slides.add_slide(b)
    _chrome(su, 5)
    _txt(su, "下一步行动", .62, .56, 11, .62, 28)
    _txt(su, ["扩展至 20 个业务域", "引用来源：[1] 年度审计报告"], .62, 1.8, 8.5, 1.6, 18)
    su.notes_slide.notes_text_frame.text = "原始备注：保留"
    out = tmp_path / "scattered.pptx"
    prs.save(str(out))
    return out


def _coll(v):
    if isinstance(v, str):
        return [v]
    if isinstance(v, dict):
        return [x for i in v.values() for x in _coll(i)]
    if isinstance(v, (list, tuple)):
        return [x for i in v for x in _coll(i)]
    return []


def test_small_numeric_units_archived(tmp_path):
    prs = Presentation()
    prs.slide_width, prs.slide_height = Inches(13.333), Inches(7.5)
    prs.core_properties.title, prs.core_properties.author = "小号指标", "测试"
    b = prs.slide_layouts[6]
    cover = prs.slides.add_slide(b)
    _txt(cover, "小号指标", .8, 1.4, 9, .9, 36)
    ct = prs.slides.add_slide(b)
    _txt(ct, "小号指标页", .8, .6, 9, .8, 30)
    _txt(ct, ["覆盖 12 个业务域", "可用性 99.95%"], .8, 1.9, 8.5, 1.4, 20)
    _txt(ct, "8", .8, 4.2, .5, .3, 12)
    _txt(ct, "12/14", 1.8, 4.2, 1, .3, 12)
    su = prs.slides.add_slide(b)
    _txt(su, "下一步行动", .8, .6, 8.5, .8, 30)
    _txt(su, "继续推进 20 个业务域", .8, 1.8, 8.5, .8, 20)
    src = tmp_path / "small_kpi.pptx"
    prs.save(str(src))
    res = outline_from_pptx(src)
    content = res.outline.to_dict()["slides"][1]
    assert content["role"] == "key-points"
    assert content["elements"] == [
        {"kind": "bullets", "items": ["覆盖 12 个业务域", "可用性 99.95%", "8", "12/14"]}
    ]


def test_provenance_fallback(tmp_path, monkeypatch):
    from pptforge.design import content_semantics as cs
    from pptforge.design.errors import DesignValidationError

    src = _build(tmp_path)

    def reject(*a, **k):
        raise DesignValidationError("forced", field="elements")

    monkeypatch.setattr(cs, "_new_slide_element", reject)
    res = outline_from_pptx(src)
    content = res.outline.to_dict()["slides"][1]
    items = [item for element in content["elements"] for item in element.get("items", [])]
    assert "层与层之间只有两个契约：" in items
    rec = next(x for x in res.provenance["slide_map"] if x["slide"] == 2)
    element_targets = [t for m in rec["mappings"] for t in m["targets"]
                       if t.startswith("elements[")]
    assert element_targets and all(t.startswith("elements[0:bullets]") for t in element_targets)
    assert any("回退正文映射" in w for w in res.warnings)


def _deck(tmp_path, name, title, bodies):
    prs = Presentation()
    prs.slide_width, prs.slide_height = Inches(13.333), Inches(7.5)
    b = prs.slide_layouts[6]
    for texts in (("封面",), (title, *bodies), ("总结",)):
        s = prs.slides.add_slide(b)
        for i, text in enumerate(texts):
            _txt(s, text, .8, .4 + i * 1.2, 9, .8, 28 if i == 0 else 14)
    p = tmp_path / name
    prs.save(str(p))
    return p


def test_numeric_titles_survive_metric_filter(tmp_path):
    for i, title in enumerate(("2026", "12/14")):
        res = outline_from_pptx(_deck(tmp_path, f"n{i}.pptx", title, ("正文内容",)))
        assert res.outline.to_dict()["slides"][1]["title"] == title


def test_semantic_provenance_elements(tmp_path, monkeypatch):
    from pptforge.design import content_outline as co
    from pptforge.design.content_semantics import SemanticSlide
    from pptforge.design.html_template import SlideElement

    src = _deck(tmp_path, "p.pptx", "正文标题", ("甲", "乙", "丙"))

    def targets(result):
        monkeypatch.setattr(co, "reconstruct_slide_body", lambda *a, **k: result)
        rec = next(x for x in outline_from_pptx(src).provenance["slide_map"]
                   if x["slide"] == 2)
        return [t for m in rec["mappings"] for t in m["targets"]]

    ts = targets(SemanticSlide(
        elements=(SlideElement(kind="callout", text="提示"),
                  SlideElement(kind="bullets", items=("A", "B"))),
        element_units=((0,), (1, 2))))
    assert ts.count("elements[0:callout]") == 1
    assert ts.count("elements[1:bullets]") == 2
    ts = targets(SemanticSlide())
    assert ts.count("elements[0:bullets]") == 3


def test_element_unit_groups_align_empty_and_multi_stream():
    from types import SimpleNamespace

    from pptforge.design import content_semantics as cs

    units = [SimpleNamespace(text=text) for text in ("甲", "乙", "丙")]
    els = [
        {"label": "甲", "value": "乙"},
        {"text": ""},
        {"kind": "image"},
        {"text": "丙"},
    ]
    bounds = []
    ws, streams = cs._rec_emitted_streams(els, bounds=bounds)
    groups = cs._rec_element_unit_groups(units, ws, streams, bounds)
    assert len(groups) == len(bounds) == len(els)
    assert groups == [[0, 1], [], [], [2]]


def test_semantic_roles_accepted_downstream(tmp_path, monkeypatch):
    from pptforge.design import content_outline as co
    from pptforge.design import content_semantics as cs
    from pptforge.design import html_template as ht

    src = _deck(tmp_path, "roles.pptx", "正文标题", ("甲", "乙"))
    for role, element in (
        ("cards", ht.SlideElement(kind="cards", pairs=(
            ht.LabelValue(label="甲", value="乙"),))),
        ("key-points", ht.SlideElement(kind="bullets", items=("甲", "乙"))),
        ("timeline", ht.SlideElement(kind="timeline", pairs=(
            ht.LabelValue(label="Q1", value="甲"),))),
    ):
        result = cs.SemanticSlide(elements=(element,), role_hint=role,
                                  element_units=((0, 1),))
        monkeypatch.setattr(co, "reconstruct_slide_body", lambda *a, _r=result, **k: _r)
        res = co.outline_from_pptx(src)
        assert res.outline.slides[1].role == role
        assert ht.render_html_deck(res.outline, "swiss").html
