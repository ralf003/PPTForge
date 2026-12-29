"""AESTH-010a Part A1：清洗 / 文本宽度 / 归档基础原语单元测试（无 skip）。"""

from __future__ import annotations

from pptforge.design.content_semantics import (
    MAX_ARCHIVE_LINES,
    NoiseProfile,
    SemanticUnit,
    _display_width,
    _extract_archive_lines,
    build_noise_profile,
    clean_slide_units,
)


def _unit(
    eid: str,
    order: int,
    text: str,
    *,
    size: float = 10.0,
    left: float = 1.0,
    top: float = 3.0,
    width: float = 3.0,
    height: float = 0.3,
    paragraph_index: int = 0,
) -> SemanticUnit:
    return SemanticUnit(
        eid,
        "text",
        order,
        paragraph_index,
        text,
        size,
        left,
        top,
        width,
        height,
    )


def test_edge_band_noise_profile_and_archive() -> None:
    slides = []
    for slide_index in (1, 2, 3):
        slides.append(
            [
                _unit(f"p{slide_index}:s0", 0, "重复小字正文", top=3.0),
                _unit(
                    f"p{slide_index}:s1",
                    1,
                    "重复正文段落",
                    top=0.8,
                    height=5.0,
                    size=12.0,
                    width=6.0,
                ),
                _unit(
                    f"p{slide_index}:s2",
                    2,
                    "页脚固定文案",
                    top=7.2,
                    height=0.26,
                    size=9.0,
                ),
                _unit(
                    f"p{slide_index}:s3",
                    3,
                    "现在",
                    top=1.4,
                    height=0.5,
                    size=11.0,
                    left=2.0,
                ),
                _unit(
                    f"p{slide_index}:s4",
                    4,
                    "页脚固定文案",
                    top=1.4,
                    height=0.5,
                    size=11.0,
                    left=6.0,
                ),
            ]
        )
    profile = build_noise_profile(slides, slide_width=13.333, slide_height=7.5)
    assert profile.repeated_texts == frozenset({"页脚固定文案"})
    assert "重复正文段落" not in profile.repeated_texts

    cleaned = clean_slide_units(
        slides[0],
        slide_index=1,
        profile=profile,
        slide_width=13.333,
        slide_height=7.5,
    )
    kept = [unit.text for unit in cleaned.kept]
    assert "重复小字正文" in kept
    assert "重复正文段落" in kept
    assert "现在" in kept
    assert "页脚固定文案" in kept  # non-edge duplicate kept
    assert cleaned.skipped_counts == {"repeated_header_footer": 1}
    assert cleaned.raw_lines == ["页脚固定文案"]
    assert "重复正文段落" not in cleaned.raw_lines
    assert "现在" not in cleaned.raw_lines


def test_shape_local_dedupe_and_numeric_kpi_rules() -> None:
    units = [
        _unit("s1", 0, "指标", size=14.0, top=1.0, height=0.5),
        _unit("s1", 1, "指标", size=14.0, top=1.0, height=0.5, paragraph_index=1),
        _unit("s2", 2, "指标", size=14.0, left=5.0, top=1.0, height=0.5),
        _unit("kpi8", 3, "8", size=12.0, left=6.0, top=4.2, width=0.5, height=0.3),
        _unit("ratio", 4, "12/14", size=12.0, left=7.0, top=4.2, width=1.0, height=0.3),
        _unit("pagekpi", 5, "2", size=12.0, left=8.0, top=4.0, width=0.5, height=0.5),
        _unit("edgekpi", 6, "36", size=12.0, left=9.0, top=6.3, width=0.8, height=1.0),
        _unit("pagenum", 7, "2", size=9.0, left=11.8, top=7.1, width=0.6, height=0.26),
        _unit("frac", 8, "2/14", size=9.0, left=11.8, top=7.1, width=0.6, height=0.26),
        _unit("chapter", 9, "03", size=14.0, left=0.3, top=4.2, width=0.5, height=0.4),
        _unit("pagenum45", 10, "45", size=9.0, left=11.8, top=7.1, width=0.6, height=0.26),
        _unit("mid45", 11, "45", size=12.0, left=4.0, top=4.2, width=0.6, height=0.3),
    ]
    cleaned = clean_slide_units(
        units,
        slide_index=2,
        profile=NoiseProfile(),
        slide_width=13.333,
        slide_height=7.5,
    )
    kept = [unit.text for unit in cleaned.kept]
    assert kept.count("指标") == 2
    assert {"8", "12/14", "2", "36"} <= set(kept)
    assert kept.count("2") == 1
    assert "2/14" not in kept
    assert "03" not in kept
    assert cleaned.duplicate_count == 1
    assert cleaned.skipped_counts == {"isolated_number": 1, "page_number": 3}
    assert "45" in kept
    for expected in ("2", "2/14", "03", "45"):
        assert expected in cleaned.raw_lines
    assert cleaned.raw_lines.count("45") == 1


def test_archive_extra_priority_line_and_char_budgets() -> None:
    raw_lines = [f"原始行{i:03d}" for i in range(130)]
    archived = _extract_archive_lines(raw_lines, extra=["尾部归档标记"])
    assert len(archived) <= MAX_ARCHIVE_LINES
    assert "尾部归档标记" in archived
    assert "原始行000" in archived

    long_raw = ["甲" * 250 + f"{i:02d}" for i in range(40)]
    archived_chars = _extract_archive_lines(long_raw, extra=["字符预算尾部标记"])
    assert "字符预算尾部标记" in archived_chars
    assert sum(len(line) + 1 for line in archived_chars) <= 6000


def test_split_long_text_keeps_grapheme_clusters() -> None:
    from pptforge.design.content_semantics import _split_long_text

    family = "👨‍👩‍👧‍👦"
    pieces = _split_long_text(family * 2, 8)
    assert len(pieces) == 2
    assert "".join(pieces) == family * 2
    assert all(piece == family for piece in pieces)

    combining = "e\u0301" * 5
    pieces2 = _split_long_text(combining, 3)
    assert "".join(pieces2) == combining
    assert all(piece.count("e") == piece.count("\u0301") for piece in pieces2)
    assert all(not piece.startswith("\u0301") for piece in pieces2)


def test_marker_norm_narrative_dash_noise_immutation_and_warning_safety() -> None:
    from pptforge.design.content_semantics import (
        _semantic_warning_lines,
        _strip_list_markers,
    )

    slides = []
    for index in range(3):
        slides.append(
            [
                _unit(
                    f"s{index}",
                    0,
                    "• Confidential" if index % 2 == 0 else "· CONFIDENTIAL",
                    size=9.0,
                    left=1.0,
                    top=7.2,
                    width=4.0,
                    height=0.26,
                )
            ]
        )
    profile = build_noise_profile(slides, slide_width=13.333, slide_height=7.5)
    assert profile.repeated_texts == frozenset({"confidential"})
    assert profile.repeated_counts["confidential"] == 3
    try:
        profile.repeated_counts["x"] = 1
        raise AssertionError("repeated_counts must be immutable")
    except TypeError:
        pass
    cleaned = clean_slide_units(
        slides[0],
        slide_index=1,
        profile=profile,
        slide_width=13.333,
        slide_height=7.5,
    )
    assert cleaned.kept == []
    assert cleaned.skipped_counts == {"repeated_header_footer": 1}
    assert cleaned.raw_lines == ["• Confidential"]

    assert _strip_list_markers("— 2024 年度目标") == ("— 2024 年度目标", False)
    assert _strip_list_markers("— 40% 增长") == ("— 40% 增长", False)
    assert _strip_list_markers("- 40% 增长") == ("- 40% 增长", False)
    assert _strip_list_markers("- 枚举项") == ("枚举项", True)
    dash_units = [
        _unit("d1", 0, "— 2024 年度目标", top=2.0, left=1.0),
        _unit("d2", 1, "— 40% 增长", top=2.5, left=1.0),
    ]
    dash_cleaned = clean_slide_units(
        dash_units,
        slide_index=1,
        profile=NoiseProfile(),
        slide_width=13.333,
        slide_height=7.5,
    )
    assert [unit.text for unit in dash_cleaned.kept] == ["— 2024 年度目标", "— 40% 增长"]
    assert all(not unit.bullet_marked for unit in dash_cleaned.kept)

    warnings = _semantic_warning_lines(
        7,
        {
            "skipped": {"bad\ncode]": "2", "x]": "oops", "page_number": "1"},
            "duplicate_units": "oops",
        },
    )
    assert len(warnings) == 1
    assert "\n" not in warnings[0]
    assert "bad_code_=2" in warnings[0]
    assert "page_number=1" in warnings[0]
    assert "P7" in warnings[0]
    assert _semantic_warning_lines("oops", {"duplicate_units": "2"}) == [
        "P0: duplicate_units=2"
    ]


def test_keycap_grapheme_newline_width_and_prefix_conservation() -> None:
    from pptforge.design.content_semantics import (
        _bounded_grapheme_prefix,
        _split_long_text,
        _trim_to_width,
    )

    keycap = "1\ufe0f\u20e3"
    chunks = _split_long_text(keycap * 3, 2)
    assert len(chunks) == 3
    assert all(chunk == keycap for chunk in chunks)
    assert all(not chunk.startswith("\u20e3") for chunk in chunks)
    bounded, tail = _bounded_grapheme_prefix(keycap + "x", 2, char_mode=True)
    assert bounded == keycap
    assert tail == "x"

    full = _trim_to_width("a\nb\nc\nd", 24)
    assert full == ("a\nb\nc\nd", "")
    visible, remainder = _trim_to_width("a\nb\nc\nd", 5)
    assert visible + remainder == "a\nb\nc\nd"
    assert "\n" in remainder

    long_visible, long_remainder = _trim_to_width("甲乙\n丙丁\n戊己", 8)
    assert long_visible + long_remainder == "甲乙\n丙丁\n戊己"
    assert _display_width("a\nb") == _display_width("a") + 2 + _display_width("b")


from pptforge.design import content_semantics as cs  # noqa: E402
from pptforge.design.html_template import LabelValue as LV  # noqa: E402

fc,cp=cs._fit_card_value,cs._complete_prefix
dw,ec=_display_width,cs._expand_complete_units
ea,st=_extract_archive_lines,cs._split_top_level
fbi,ti=cs.fallback_bullet_items,cs.trim_items_budget
sb,sp,jb=cs._split_brackets,cs._spans_balanced,cs._can_join_boundary
J,Y,A,P,Q,N,D,E="甲","乙","A","12%","；;","\n","…",""
Z,B,X,K,W="  ","丙","x","正常","   "
V="“甲。乙”丙丁戊己庚辛"
C,T,mc,lt="超","丁",cs.MAX_ARCHIVE_CHARS,cs._split_long_text
def fp(p,a=18,v=60,m=2,n=None):
 return cs.fit_card_pairs(p,label_limit=a,value_limit=v,max_value_lines=m,trimmed_notes=n)
def tp(p,a=18,v=60,n=None):
 return cs.trim_pair_budget(p,label_limit=a,value_limit=v,trimmed_notes=n)
def ck(*a):
 assert all(a)
def test_w():
 v,t=cp(C*80,26)
 v2,t2=cp(A*80,18,char_mode=True)
 p,q=cp("；；；甲乙",4)
 ln,rs=fc("不要。不发布。",10,1)
 fv,fr=fc("甲乙丙；"+T*20,10,2)
 s=J*11+"/；"+Y*13
 sv,sr=fc(s,26,2)
 sl=sv.split(N)
 ck(v and t and dw(v)<=26 and D not in v and len(v)+len(t)==80,
 len(v2)<=18 and v2 and t2==A*62,
 dw(p)<=4 and p and q and p+q=="；；；甲乙",
 ln[:2]=="不要"and"不发布"not in ln and"不发布"in rs and D not in ln,
 fv=="甲乙丙；丁"and N not in fv and fr==T*19,
 len(sl)==2 and sl[1]==Y*13 and all(dw(x)<=26 for x in sl),
 sv.replace(N,E)+sr==s)
def test_n():
 ns,bn,ni,fn=[],[],[],[]
 p0,p1,p2="尾A","尾B","备注"
 p=LV("标题",J*12+"；"+Y*12+"；尾注","现在；关掉 18 个插件后仍有 400MB")
 f,tr=fp([p],18,26,2,ns)
 bp,bt=tp([LV("统计",P,"现在；"+"说明"*20)],70,60,bn)
 items,it=ti([J*76+p0],None,ni)
 fi,ov,ft=fbi([LV("长项",Y*120+p1,p2)],overflow_notes=fn)
 ck(tr and f[0].note and"现在"in f[0].note and dw(f[0].note)<=24,
 all(any(k in x for x in ns)for k in("400MB","尾注")),
 bt and bn and bp[0].note[:2]=="现在",
 it==1 and ni and p0 in ni[0]and dw(items[0])<=150,
 fi and ov==0 and ft and any(p1 in x for x in fn),
 any(p2 in x for x in[*fi,*fn]))
def test_o():
 v,r=fc("长项："+Y*120,26,1)
 v2,r2=fc(J*80+"。短句。",26,2)
 ck(v[:3]=="长项："and v[-1:]==Y and dw(v)<=26 and D not in v,
 v.count(Y)>0 and v.count(Y)+r.count(Y)==120 and set(r)<={Y},
 "短句"not in v2 and"短句"in r2 and dw(v2)<=26 and D not in v2)
def test_s():
 import ast
 import inspect
 from types import SimpleNamespace as SN

 from pptforge.design.errors import DesignValidationError as DE
 U="U00xxxxxxxxx https://x.co"
 tv,tr=cs._trim_to_width("甲乙；丙",6)
 o=SN(label=E,value=P,note=E)
 bad2=LV(A,P,"注"*30)
 bad2.label=Z
 n=[]
 for p in(o,bad2):
  try:
   fp([p],n=n)
  except DE:
   continue
  ck(False)
 ft=fp([LV(A,J)],1,1,1)
 fv=fp([LV(A,"B")])
 qv,qr=fc(V,10,1)
 sv,sr=fc(J*13+" 乙",26,1)
 dro,dt=fp([LV(J,Y,"注"*30)],1,1,1,n)
 b0=ast.parse(inspect.getsource(cs)).body
 m=[q for q in b0 if isinstance(q,(ast.Import,ast.ImportFrom))]
 ck(tv=="甲乙",tr=="；丙",tv+tr=="甲乙；丙",
 st("Don't；甲；乙",Q)==["Don't；","甲；","乙"],
 st("'甲；乙'；丙",Q)==["'甲；乙'；",B],
 lt(" "*400,300)==[],cs._safe_int(float("inf"))==0,len(lt(J*700,300))==3,
 ec(U,100)==[U],not ft[0]and ft[1],isinstance(fv[0][0],LV)and fv[1]==0,
 qv=="“甲。乙”丙",qr=="丁戊己庚辛",
 sv+sr==J*13+" 乙",sr==" 乙",
 not dro and dt and J in n and Y in n,
 not[q for q in m if"html_template"in ast.unparse(q)])
def test_q():
 fm="👨‍👩‍👧‍👦"
 S=dict(slide_width=13.333,slide_height=7.5)
 u=[
  _unit("page",0,"• 12",size=9.0,left=11.8,top=7.1,width=0.8,height=0.26),
  _unit("chapter",1,"· 03",size=12.0,left=0.5,top=4.2,width=0.8,height=0.3),
  _unit("ws",2,W),
 ]
 cl=clean_slide_units(u,slide_index=3,profile=NoiseProfile(),**S)
 ss=[[_unit(f"s{i}",0,"CONFIDENTIAL"if i%2==0 else"Confidential",
 size=9.0,left=1.0,top=7.2,width=4.0,height=0.26)]for i in range(3)]
 pf=build_noise_profile(ss,**S)
 cn=clean_slide_units(ss[1],slide_index=2,profile=pf,**S)
 n1,n2=[],[]
 a,b=fp([LV(J,Y)],1,1,1,n1)
 c,d=tp([LV(B,T)],1,1,n2)
 ck(dw("e\u0301")==1,dw(fm)==2,dw(fm*2)==4,
 st('15"；甲；乙',Q)==['15"；',"甲；","乙"],
 st("“未闭合；甲",Q)==["“未闭合；","甲"],
 st('"甲；乙"；丙',Q)==['"甲；乙"；',B],
 not cl.kept and cl.skipped_counts=={"isolated_number":1,"page_number":1},
 cl.raw_lines==["• 12","· 03"],
 pf.repeated_texts=={"confidential"},
 not cn.kept and cn.skipped_counts=={"repeated_header_footer":1},
 cn.raw_lines==["Confidential"],
 cp("abc",0)==(E,"abc"),fc(J,1,1)==(E,J),
 not a,b,n1,not c,d,n2)
def test_f():
 a=ea([],extra=[C*7000])
 ap=ea([J*100 for _ in range(80)],extra=[Y*7000])
 n1,n2=[],[]
 f,tr=fp([LV(A,J)],1,1,1,n1)
 b,bt=tp([LV(A,Y)],1,1,n2)
 ck(dw("🇨🇳")==2,dw("1️⃣")==2,dw("❤️")==2,dw("👍🏽")==2,
 len(a)==1,a[0][:1]==C,len(a[0])+1<=mc,
 ap,ap[0][:1]==Y,sum(len(x)+1 for x in ap)<=mc,
 not f,tr,A in n1,J in n1,not b,bt,A in n2,Y in n2)
def test_a():
 ex=ea(["raw-line"],extra=[X*5998,"y"*600,"z"])
 cap=ea(["raw"],extra=[X*5999,"y"])
 ps,tr=tp([LV(A,"B","N"*30)])
 ck(isinstance(ex,tuple),ex==(X*5998,),
 isinstance(cs.archive_lines_from_raw(["raw"]),tuple),
 isinstance(cap,tuple),cap==(X*5999,),
 ea(["raw"],extra=[X*6000])==(X*5999,),
 N in fc(J+N+Y,26,2)[0],
 fc(J,10,0)==(E,J),cs.CARD_LABEL_UNITS==18,cs.STAT_NOTE_UNITS==24,
 tr,ps,dw(ps[0].note)<=24,A in cs.pair_bullet_text(LV(A,"B","N")),
)
 for s,lim,ml in((J+N+Y,26,2),(J+Z+Y,26,2),(J*14+(Z+Y)*6,10,2),
 (J*13+N+Y,26,1),(J*12+"。"+Z+Y+B,26,2)):
  v,r=fc(s,lim,ml)
  assert v+r==s or v.replace(N,E)+r==s
def test_c():
 cases=[
  (J+N+Y+N+B,26,2,(J+N+Y,N+B)),
  (J+N+Y+N+B,26,1,(J,N+Y+N+B)),
  (J+N+N+Y,26,2,(J,N+N+Y)),
  (J+N+Z+N+Y,26,2,None),
  ("“"+J*6+"”",6,1,(E,"“"+J*6+"”")),
  ("（"+J*6+"）",6,1,(E,"（"+J*6+"）")),
  (V,10,1,None),("前“甲甲甲甲”后",6,1,None),
  ("“甲 乙” 后",6,2,None),("前缀 “甲 乙” 后",8,2,None),
  (J*12+"/"+Z+Y,25,2,None),(J*12+"/"+N+Z+Y,25,2,None),
  (J*14+(Z+Y)*6,10,2,None),(J*11+"/；"+Y*13,26,2,None),
  ("（甲"+N+"乙）",6,1,None),("甲"+N+"（乙"+N+"丙）",6,1,None),
 ]
 for s,lim,ml,e in cases:
  v,r=fc(s,lim,ml)
  ln=v.split(N)if v else[]
  ck(len(ln)<=ml and all(dw(x)<=lim for x in ln),
 D not in v and sp(v)and sp(r),
 v+r==s or v.replace(N,E)+r==s,e is None or(v,r)==e)
 sv,sr=fc(J*12+"/"+Z+Y,25,2)
 hv,hr=fc(J*12+"/"+N+Z+Y,25,2)
 many=" ".join(f"https://e.co/{i}"for i in range(101))
 n,f=[],[]
 items,tr=ti([W,E,K],None,n)
 fb,ov,ft=fbi([],overflow_notes=f,extra_items=[W,E,K])
 ck("".join(fc(" 甲 ",26,1))==" 甲 ",sv==J*12+N+"/"+Z+Y,sr==E,
 sv.replace(N,E)+sr==J*12+"/"+Z+Y,hv==J*12+"/"+N+Z+Y,hr==E,
 sb("  （乙）")==[Z,"（乙）"],sb("（甲]乙")==["（甲]乙"],
 sb("【甲）乙")==["【甲）乙"],jb("🇨","🇳"),jb("👩","\u200d"),
 cp("🇨🇳🇺🇸",2)==("🇨🇳","🇺🇸"),ec(many,dw(many))==[many],
 items==[K],tr==2,n==[],fb==[K],ov==0,ft==2,
 f==[])
 for s,lim,ml in(('15"屏幕显示效果非常出色',10,1),('15"屏\n17"屏',3,2),
 ("说明（含税条款非常长",10,1)):
  v,r=fc(s,lim,ml)
  assert v and dw(v)<=lim and v+r==s
 for s,ml,r0 in((J+N,2,N),(J+N+N,3,N+N)):
  ev,er=fc(s,26,ml)
  ck(ev==J and er==r0 and ev+er==s and len(ev.split(N))==1)
