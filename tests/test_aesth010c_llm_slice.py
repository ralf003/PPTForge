from pptx import Presentation
from pptx.util import Inches, Pt

from pptforge.design.content_outline import outline_from_pptx


def _src(tmp):
    prs = Presentation()
    prs.slide_width, prs.slide_height = Inches(13.333), Inches(7.5)
    for items in ([("封面", 36)], [("核心发现", 30), ("下降 35%", 20), ("API 99.95%", 20)]):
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
        if self.exc:
            raise self.exc
        return self.response


def test_llm_opt_in_and_archive(tmp_path):
    src = _src(tmp_path)
    reply = ('{"title":"改写标题","elements":[{"kind":"bullets","items":["要点"]},'
             '{"kind":"callout","text":"结论"}]}')
    got = outline_from_pptx(src, semantic_llm=True, llm_backend=_Fake(reply))
    slide = got.outline.slides[1]
    assert slide.title == "改写标题"
    assert [e.kind for e in slide.elements] == ["bullets", "callout"]
    assert "原文：" in slide.notes and "下降 35%" in slide.notes
    assert got.semantic_stats["llm"]["applied"] == 1


def test_llm_bad_json_and_timeout(tmp_path):
    src = _src(tmp_path)
    bad = outline_from_pptx(src, semantic_llm=True, llm_backend=_Fake("not-json"))
    timed = outline_from_pptx(src, semantic_llm=True, llm_backend=_Fake(exc=TimeoutError()))
    assert bad.outline.slides[1].title == timed.outline.slides[1].title == "核心发现"
    assert any("json_invalid" in w for w in bad.semantic_warnings)
    assert any("llm_fallback(timeout)" in w for w in timed.semantic_warnings)


def test_llm_exception_fallback(tmp_path):
    src = _src(tmp_path)
    broken = outline_from_pptx(
        src, semantic_llm=True, llm_backend=_Fake(exc=RuntimeError("down")))
    assert broken.outline.slides[1].title == "核心发现"
    assert broken.semantic_stats["llm"]["fallback"] >= 1
    assert any("request_error_RuntimeError" in w for w in broken.semantic_warnings)


def test_llm_offline_default(tmp_path):
    src = _src(tmp_path)
    off = _Fake("unused")
    default = outline_from_pptx(src, llm_backend=off)
    assert off.calls == 0 and default.semantic_stats["llm"]["enabled"] is False
    unavailable = outline_from_pptx(src, semantic_llm=True)
    assert unavailable.semantic_stats["llm"]["error_code"] == "llm_unavailable"
