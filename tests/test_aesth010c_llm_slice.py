import json

from pptx import Presentation
from pptx.util import Inches, Pt

from pptforge.design.content_outline import outline_from_pptx


def _src(tmp):
    prs = Presentation()
    prs.slide_width, prs.slide_height = Inches(13.333), Inches(7.5)
    for items in ([("城市韧性平台", 36)], [("核心发现", 30), ("故障响应时间下降 35%", 20),
                 ("覆盖 12 个业务域", 20), ("API 可用性达到 99.95%", 20)]):
        slide = prs.slides.add_slide(prs.slide_layouts[6])
        frame = slide.shapes.add_textbox(
            Inches(.8), Inches(.6), Inches(8.5), Inches(2.4)).text_frame
        for i, (text, size) in enumerate(items):
            run = (frame.paragraphs[0] if i == 0 else frame.add_paragraph()).add_run()
            run.text, run.font.size, run.font.name = text, Pt(size), "Microsoft YaHei"
    prs.save(str(tmp / "llm.pptx"))
    return tmp / "llm.pptx"

class _Fake:
    def __init__(self, response="", exc=None):
        self.response, self.exc, self.calls = response, exc, 0
    def complete(self, prompt):
        self.calls += 1
        if self.exc is not None:
            raise self.exc
        return self.response

def test_llm_opt_in_and_fallbacks(tmp_path):
    src = _src(tmp_path)
    payload = {"title": "改写标题", "elements": [
        {"kind": "bullets", "items": ["要点一", "要点二"]},
        {"kind": "callout", "text": "结论"}]}
    got = outline_from_pptx(src, semantic_llm=True,
                            llm_backend=_Fake(json.dumps(payload, ensure_ascii=False)))
    sl = got.outline.slides[1]
    assert sl.title == "改写标题"
    assert [e.kind for e in sl.elements] == ["bullets", "callout"]
    assert "原文：" in sl.notes and "故障响应时间下降 35%" in sl.notes
    assert got.semantic_stats["llm"]["applied"] == 1
    bad = outline_from_pptx(src, semantic_llm=True, llm_backend=_Fake("not-json"))
    assert bad.outline.slides[1].title == "核心发现"
    assert any("json_invalid" in w for w in bad.semantic_warnings)
    timed = outline_from_pptx(src, semantic_llm=True, llm_backend=_Fake(exc=TimeoutError()))
    assert timed.outline.slides[1].title == "核心发现"
    assert any("llm_fallback(timeout)" in w for w in timed.semantic_warnings)
    off = _Fake("unused")
    default = outline_from_pptx(src, llm_backend=off)
    assert off.calls == 0 and default.semantic_stats["llm"]["enabled"] is False
