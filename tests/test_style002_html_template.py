"""STYLE-002：通用 HTML 风格模板引擎回归（无 skip，离线确定性）。"""

from __future__ import annotations

import copy
import json
import os
import re
import shutil
import subprocess
from pathlib import Path
from typing import Any

import pytest
from pptx import Presentation

from pptforge.design.errors import (
    DesignValidationError,
    StylePackNotFoundError,
    StylePackValidationError,
)
from pptforge.design.html_native import convert_html_to_native, snapshot_to_blueprint
from pptforge.design.html_template import (
    DENSITIES,
    ELEMENT_KINDS,
    HTML_DECK_HEIGHT_PX,
    HTML_DECK_WIDTH_PX,
    HTML_TEMPLATE_ENGINE_VERSION,
    SLIDE_ROLES,
    SNAPSHOT_PAGE_ROLES,
    ChartSeries,
    DeckOutline,
    HtmlDeck,
    LabelValue,
    SlideElement,
    SlideSpec,
    outline_to_snapshot,
    render_html_deck,
    validate_outline_data,
)
from pptforge.design.html_templates import (
    HTML_TEMPLATES_DIR,
    HtmlTemplate,
    list_html_templates,
    load_html_template,
    validate_html_template_data,
)
from pptforge.design.stylepacks import get_stylepack

STYLES: tuple[str, ...] = ("editorial", "swiss", "technical")
SNAPSHOT_PAGE_KEYS = {
    "role",
    "background",
    "notes",
    "shapes",
    "lines",
    "text_blocks",
    "images",
}


def _outline_dict() -> dict[str, Any]:
    return {
        "schema_version": 1,
        "title": "模板引擎样例 <Test> & 定稿",
        "subtitle": "STYLE-002 synthetic verification deck",
        "author": "PPTForge QA",
        "slides": [
            {
                "role": "cover",
                "title": "通用 HTML 风格模板引擎",
                "subtitle": "三套视觉方向 · 确定性输出",
                "action_title": "让语义大纲直接驱动可编辑 HTML Deck",
                "kicker": "STYLE-002",
                "elements": [
                    {
                        "kind": "cards",
                        "title": "核心命题",
                        "pairs": [
                            {
                                "label": "语义驱动",
                                "value": "outline 只写内容与角色，坐标由模板推导",
                            },
                            {
                                "label": "原生可编辑",
                                "value": "正文全部原生文本，复杂装饰仅局部图层",
                            },
                            {
                                "label": "离线确定",
                                "value": "无网络、无脚本、无时间戳与随机量",
                            },
                        ],
                    }
                ],
            },
            {
                "role": "agenda",
                "title": "目录",
                "action_title": "从封面到结论的七个段落",
                "elements": [
                    {
                        "kind": "cards",
                        "pairs": [
                            {"label": "定位", "value": "三套风格共享同一份结构化大纲"},
                            {"label": "版式", "value": "封面 / 目录 / 章节 / 正文 / 数据 / 结论"},
                            {"label": "桥接", "value": "DOM 语义与 html_native 提取契约一致"},
                        ],
                    },
                    {
                        "kind": "kv",
                        "title": "阅读方式",
                        "pairs": [
                            {"label": "画布", "value": "1920×1080"},
                            {"label": "字体", "value": "OFL 名称 + 系统回退"},
                        ],
                    },
                ],
            },
            {
                "role": "section",
                "title": "从语义到版式",
                "subtitle": "Section divider with subtitle and kicker",
                "kicker": "PART 02",
                "elements": [],
            },
            {
                "role": "content",
                "title": "正文页：要点与双栏",
                "action_title": "要点清单与侧栏事实形成双栏结构",
                "elements": [
                    {
                        "kind": "bullets",
                        "title": "核心要点",
                        "text": "这里是一段简短的导语，说明本页要回答的问题。",
                        "items": [
                            "语义大纲只描述角色与数据，不写绝对坐标",
                            "模板从 stylepack tokens 推导色板、字阶与栅格",
                            "所有正文保持原生文本，可被桥接逐块编辑",
                            "图表与表格使用确定性的形状与文本块",
                        ],
                    },
                    {
                        "kind": "kv",
                        "title": "关键参数",
                        "pairs": [
                            {"label": "画布", "value": "1920 × 1080", "note": "16:9"},
                            {"label": "字号下限", "value": "≥ 13 pt", "note": "投影级"},
                            {"label": "依赖", "value": "零新增依赖", "note": "stdlib"},
                        ],
                    },
                ],
            },
            {
                "role": "key-points",
                "title": "要点页：编号网格",
                "elements": [
                    {
                        "kind": "bullets",
                        "items": ["只描述语义", "确定性版式", "原生文本可编辑", "桥接零脚本"],
                    }
                ],
            },
            {
                "role": "cards",
                "title": "三套视觉方向",
                "action_title": "Editorial / Swiss / Technical 的同一份内容",
                "elements": [
                    {
                        "kind": "cards",
                        "pairs": [
                            {
                                "label": "Editorial",
                                "value": "纸本评论：暖纸底、衬线大标题与铁锈锚点色",
                                "note": "A",
                            },
                            {
                                "label": "Swiss",
                                "value": "瑞士网格：严格左对齐、蓝黑对比与方格栏",
                                "note": "B",
                            },
                            {
                                "label": "Technical",
                                "value": "技术蓝图：石墨底、琥珀结论带与工程图框",
                                "note": "C",
                            },
                        ],
                    }
                ],
            },
            {
                "role": "data",
                "title": "数据页：双大数字",
                "action_title": "关键量化并排展示",
                "elements": [
                    {
                        "kind": "stat",
                        "pairs": [
                            {"label": "原生文本块占比", "value": "100%", "note": "全部正文可编辑"},
                            {"label": "整页截图", "value": "0", "note": "禁止整页栅格化"},
                        ],
                    },
                    {
                        "kind": "callout",
                        "title": "结论",
                        "text": "原生文本与局部装饰层共同保证可编辑性与视觉完成度",
                    },
                ],
            },
            {
                "role": "chart",
                "title": "图表页：柱状图",
                "elements": [
                    {
                        "kind": "chart",
                        "title": "三套风格模板覆盖",
                        "caption": "synthetic series",
                        "categories": ["封面", "目录", "正文", "结论"],
                        "series": [
                            {"name": "版式数", "values": [3, 7, 9, 4]},
                            {"name": "可编辑块", "values": [8, 14, 20, 10]},
                        ],
                    },
                    {
                        "kind": "callout",
                        "title": "结论",
                        "text": "图表由原生矩形与文本块组成，不依赖脚本或外链",
                    },
                ],
            },
            {
                "role": "chart",
                "title": "图表占位页",
                "elements": [
                    {
                        "kind": "chart",
                        "title": "待接入图表",
                        "text": "后续接入真实数据后自动替换为柱状图",
                    }
                ],
            },
            {
                "role": "table",
                "title": "表格页：账本",
                "elements": [
                    {
                        "kind": "table",
                        "title": "三套风格版式覆盖",
                        "caption": "synthetic table",
                        "headers": ["风格", "封面", "正文", "数据", "结论"],
                        "rows": [
                            [
                                "Editorial",
                                "实心命题面板",
                                "衬线要点清单",
                                "巨型衬线数字",
                                "铁锈结论带",
                            ],
                            ["Swiss", "蓝黑网格", "编号方格", "海报级数字", "蓝色结论带"],
                            ["Technical", "工程图框", "步骤流程", "数据面板", "琥珀全幅带"],
                        ],
                    }
                ],
            },
            {
                "role": "timeline",
                "title": "时间线：三阶段推进",
                "elements": [
                    {
                        "kind": "timeline",
                        "title": "里程碑",
                        "pairs": [
                            {"label": "Q1", "value": "语义大纲与严格校验", "note": "outline"},
                            {"label": "Q2", "value": "三套模板版式与 tokens", "note": "templates"},
                            {"label": "Q3", "value": "html_native 桥接与回归", "note": "bridge"},
                        ],
                    },
                    {"kind": "callout", "title": "结论", "text": "分阶段推进并保持契约稳定"},
                ],
            },
            {
                "role": "roadmap",
                "title": "路线图：卡片转时间线",
                "elements": [
                    {
                        "kind": "cards",
                        "pairs": [
                            {"label": "阶段一", "value": "完成 outline 模型与校验"},
                            {"label": "阶段二", "value": "完成三套视觉模板"},
                            {"label": "阶段三", "value": "完成桥接验收与文档"},
                        ],
                    }
                ],
            },
            {
                "role": "comparison",
                "title": "对比页：三套方向差异",
                "elements": [
                    {
                        "kind": "comparison",
                        "title": "视觉差异对照",
                        "text": "对比不是堆叠圆角卡片，而是网格、字体与规则的差异。",
                        "headers": ["维度", "Editorial", "Swiss", "Technical"],
                        "rows": [
                            ["基调", "纸本评论", "瑞士网格", "技术蓝图"],
                            ["字体", "Newsreader / 宋体", "Archivo / 思源黑体", "IBM Plex Mono"],
                            ["强调色", "铁锈红", "群青蓝", "琥珀黄"],
                        ],
                    }
                ],
            },
            {
                "role": "quote",
                "title": "引语页",
                "elements": [
                    {
                        "kind": "quote",
                        "text": "模板只负责把语义稳定地翻译成版式，不替作者决定内容。",
                        "title": "DESIGN PRINCIPLE",
                        "caption": "PPTForge STYLE-002",
                    }
                ],
            },
            {
                "role": "content",
                "title": "图片占位与文本",
                "elements": [
                    {
                        "kind": "image",
                        "image_path": "assets/diagram.png",
                        "alt": "系统结构示意图占位",
                        "title": "FIG. 01",
                    },
                    {
                        "kind": "text",
                        "title": "说明",
                        "text": "图片元素渲染为带路径标注的占位框；正文保持原生文本。",
                    },
                ],
            },
            {
                "role": "summary",
                "title": "结论与行动",
                "action_title": "三个行动项",
                "notes": '显式备注："结论"带 & <tag> 与换行\n第二行证据',
                "elements": [
                    {
                        "kind": "bullets",
                        "items": [
                            "按大纲接入生成流程，保持内容与版式分离",
                            "使用 html_native 桥接转换为原生可编辑 PPTX",
                            "渲染回看并校验对比度、字号与留白",
                        ],
                    },
                    {
                        "kind": "callout",
                        "title": "结论",
                        "text": "STYLE-002 模板引擎完成三套风格与桥接契约闭环",
                    },
                ],
            },
        ],
    }


@pytest.fixture(scope="module")
def outline() -> DeckOutline:
    return DeckOutline.from_dict(_outline_dict())


def test_outline_strict_roundtrip_and_notes_summary(outline: DeckOutline) -> None:
    payload = outline.to_dict()
    again = DeckOutline.from_dict(payload)
    assert again.to_dict() == payload
    assert again.title == outline.title
    assert len(again.slides) == len(outline.slides)
    assert set(SLIDE_ROLES) <= {slide.role for slide in outline.slides}
    # 自动摘要（无显式 notes 的页面）与显式 notes 保留
    auto = outline.slides[0]
    assert auto.notes == ""
    snapshot = outline_to_snapshot(outline, "swiss")
    for page, slide in zip(snapshot["pages"], outline.slides, strict=True):
        assert page["notes"].strip()
        if slide.notes:
            assert page["notes"] == slide.notes.strip()
        else:
            assert slide.role in page["notes"] or slide.title in page["notes"]
    # 校验模型 API 与 direct constructor 一致
    outline2 = validate_outline_data(_outline_dict())
    assert outline2.to_dict() == payload
    assert JsonRoundTrip.ok(payload)


class JsonRoundTrip:
    @staticmethod
    def ok(payload: dict[str, Any]) -> bool:
        return json.loads(json.dumps(payload, ensure_ascii=False)) == payload


def test_outline_unknown_role_and_invalid_fields_raise() -> None:
    base = _outline_dict()
    bad = json.loads(json.dumps(base))
    bad["slides"][1]["role"] = "unknown-role"
    with pytest.raises(DesignValidationError, match="role"):
        DeckOutline.from_dict(bad)

    bad = json.loads(json.dumps(base))
    bad["slides"][0]["elements"][0]["kind"] = "unknown-kind"
    with pytest.raises(DesignValidationError, match="kind"):
        DeckOutline.from_dict(bad)

    bad = json.loads(json.dumps(base))
    bad["unknown_field"] = 1
    with pytest.raises(DesignValidationError):
        DeckOutline.from_dict(bad)

    bad = json.loads(json.dumps(base))
    bad["slides"][3]["elements"][0]["unknown"] = "x"
    with pytest.raises(DesignValidationError):
        DeckOutline.from_dict(bad)

    bad = json.loads(json.dumps(base))
    bad["slides"][3]["elements"] = []
    with pytest.raises(DesignValidationError, match="不得为空"):
        DeckOutline.from_dict(bad)

    bad = json.loads(json.dumps(base))
    bad["slides"][0]["title"] = "   "
    with pytest.raises(DesignValidationError):
        DeckOutline.from_dict(bad)

    bad = json.loads(json.dumps(base))
    bad["slides"][0]["elements"][0]["pairs"] = []
    with pytest.raises(DesignValidationError):
        DeckOutline.from_dict(bad)

    bad = json.loads(json.dumps(base))
    bad["slides"][9]["elements"][0]["rows"][0] = ["only-one-cell"]
    with pytest.raises(DesignValidationError, match="列数"):
        DeckOutline.from_dict(bad)

    bad = json.loads(json.dumps(base))
    bad["slides"][7]["elements"][0]["series"][0]["values"] = [1, 2]
    with pytest.raises(DesignValidationError, match="长度"):
        DeckOutline.from_dict(bad)

    bad = json.loads(json.dumps(base))
    bad["slides"][14]["elements"][0]["image_path"] = "/etc/passwd"
    with pytest.raises(DesignValidationError, match="相对路径"):
        DeckOutline.from_dict(bad)

    bad = json.loads(json.dumps(base))
    bad["slides"][14]["elements"][0]["image_path"] = "../secret.png"
    with pytest.raises(DesignValidationError, match=".."):
        DeckOutline.from_dict(bad)

    bad = json.loads(json.dumps(base))
    bad["slides"][7]["elements"][0]["series"][0]["values"] = [-1, 2, 3, 4]
    with pytest.raises(DesignValidationError):
        DeckOutline.from_dict(bad)

    bad = json.loads(json.dumps(base))
    bad["slides"][0]["elements"][0]["items"] = ["cards 不支持 items"]
    with pytest.raises(DesignValidationError, match="不支持字段"):
        DeckOutline.from_dict(bad)

    with pytest.raises(DesignValidationError):
        DeckOutline.from_dict({**base, "slides": []})
    with pytest.raises(DesignValidationError):
        DeckOutline.from_dict({**base, "schema_version": 2})
    with pytest.raises(DesignValidationError):
        SlideElement(kind="text", text="")
    with pytest.raises(DesignValidationError):
        SlideElement(kind="bullets", items=())
    with pytest.raises(DesignValidationError):
        SlideSpec(role="content", title="x", elements=())
    with pytest.raises(DesignValidationError):
        ChartSeries(name="x", values=())
    with pytest.raises(DesignValidationError):
        LabelValue(label="", value="x")


def test_unknown_style_and_invalid_density_raise(outline: DeckOutline) -> None:
    with pytest.raises(StylePackNotFoundError):
        render_html_deck(outline, "nonexistent-style")
    with pytest.raises(StylePackNotFoundError):
        outline_to_snapshot(outline, "nonexistent-style")
    for bad in ("tight", "", "STANDARD", None):
        with pytest.raises(DesignValidationError):
            render_html_deck(outline, "swiss", density=bad)  # type: ignore[arg-type]
    with pytest.raises(DesignValidationError):
        render_html_deck(outline, "swiss", cover_density="bad")
    with pytest.raises(DesignValidationError):
        render_html_deck("not-an-outline", "swiss")  # type: ignore[arg-type]


def test_render_html_structure_escaping_and_no_external_resources(
    outline: DeckOutline,
) -> None:
    deck = render_html_deck(outline, "swiss")
    html = deck.html
    assert isinstance(deck, HtmlDeck)
    assert deck.style_id == "swiss"
    assert deck.slide_count == len(outline.slides)
    assert deck.width_px == HTML_DECK_WIDTH_PX == 1920
    assert deck.height_px == HTML_DECK_HEIGHT_PX == 1080
    assert deck.engine_version == HTML_TEMPLATE_ENGINE_VERSION
    assert deck.template_version == load_html_template("swiss").version
    assert deck.to_dict()["html_sha256"] == deck.to_dict()["html_sha256"]
    assert "path" not in deck.to_dict()

    assert html.startswith('<!doctype html>\n<html lang="zh-CN"')
    assert 'data-pptf-style="swiss"' in html
    assert f'data-pptf-engine-version="{HTML_TEMPLATE_ENGINE_VERSION}"' in html
    assert 'data-pptf-template-version="1.0.0"' in html
    assert 'data-pptf-schema="1"' in html
    assert "@page { size: 1920px 1080px; margin: 0; }" in html
    assert "@media print {" in html
    assert "width: 1920px; height: 1080px" in html
    assert html.count('class="slide pptf-slide') == len(outline.slides)

    # 转义：标题/备注包含 HTML 特殊字符，输出必须转义，快照保留原文
    escaped_title = "模板引擎样例 &lt;Test&gt; &amp; 定稿"
    assert escaped_title in html
    assert "<Test>" not in html
    assert "<script" not in html.lower()
    assert "<link" not in html.lower()
    assert "<img" not in html.lower()
    assert "@import" not in html
    assert "url(" not in html
    assert "http://" not in html and "https://" not in html
    assert "\\\\" not in html

    # 每页 .slide 语义节点、桥接 role、语义 role 与 data-notes
    sections = re.findall(r"<section\b[^>]*>", html)
    assert len(sections) == len(outline.slides)
    for idx, (section, slide) in enumerate(zip(sections, outline.slides, strict=True)):
        assert 'class="slide pptf-slide' in section
        role_match = re.search(r'data-role="([^"]+)"', section)
        assert role_match is not None
        assert role_match.group(1) in SNAPSHOT_PAGE_ROLES
        expected_role = slide.role if slide.role in ("cover", "section", "summary") else "content"
        assert role_match.group(1) == expected_role
        assert f'data-pptf-role="{slide.role}"' in section
        assert f'data-slide-index="{idx + 1}"' in section
        assert "data-notes=" in section
    assert "&#10;" in html  # 显式备注换行保留在属性中
    assert 'class="notes"' not in html
    assert "aside" not in html
    assert 'data-pptf-node="text"' in html
    assert 'data-pptf-node="shape"' in html
    assert 'data-pptf-node="line"' in html

    snap = outline_to_snapshot(outline, "swiss")
    assert snap["title"] == outline.title
    assert snap["author"] == "PPTForge QA"
    assert all(snap["pages"][i]["notes"] == p["notes"] for i, p in enumerate(snap["pages"]))
    assert snap["pages"][-1]["notes"] == outline.slides[-1].notes.strip()
    assert outline.slides[-1].title in html


@pytest.mark.parametrize("style_id", STYLES)
def test_css_tokens_fonts_and_style_markers(style_id: str, outline: DeckOutline) -> None:
    html = render_html_deck(outline, style_id).html
    stylepack = get_stylepack(style_id)
    tokens = stylepack.tokens
    template = load_html_template(style_id)

    for key, value in tokens.palette.items():
        assert f"--color-{key.replace('_', '-')}: #{value.upper()};" in html
    # 字号来自 stylepack type_scale × 模板倍率（1920 画布 1in=144px → 1pt≈2px）
    px_per_pt = HTML_DECK_WIDTH_PX / (tokens.canvas_width_in * 72.0)
    for key in ("cover_title", "section", "page_title", "body", "caption", "footnote", "stat"):
        expected = int(round(tokens.type_scale[key] * px_per_pt * template.type_multipliers[key]))
        assert f"--type-{key.replace('_', '-')}: {expected}px;" in html
    assert "--type-body: 36px;" in html
    assert f"--grid-columns: {tokens.grid['columns']};" in html
    px_per_in = HTML_DECK_WIDTH_PX / tokens.canvas_width_in
    expected_mx = int(round(tokens.grid["margin_x_in"] * px_per_in))
    expected_my = int(round(tokens.grid["margin_y_in"] * px_per_in))
    assert f"--grid-margin-x: {expected_mx}px;" in html
    assert f"--grid-margin-y: {expected_my}px;" in html
    assert f"--hairline: {int(round(tokens.hairline_pt * 2))}px;" in html
    assert "--radius-md: 0px;" in html
    expected_families = {
        "editorial": ("Newsreader", "Source Han Sans CN", "IBM Plex Mono"),
        "swiss": ("Archivo", "Source Han Sans CN", "IBM Plex Mono"),
        "technical": ("IBM Plex Sans Condensed", "Source Han Sans CN", "IBM Plex Mono"),
    }[style_id]
    for role, family in zip(("display", "body", "mono"), expected_families, strict=True):
        line = next(
            line for line in html.splitlines() if line.strip().startswith(f"--font-{role}:")
        )
        assert f'"{family}"' in line
        assert "Microsoft YaHei" in line
    assert "font-weight:800" in html or "font-weight:700" in html
    # 风格视觉标记
    if style_id == "editorial":
        assert 'data-pptf-role="masthead-rule"' in html
        assert '--font-display: "Newsreader"' in html
    elif style_id == "swiss":
        assert 'data-pptf-role="grid-rule"' in html
        assert '--font-display: "Archivo"' in html
    else:
        assert 'data-pptf-role="frame"' in html
        assert 'data-pptf-role="frame-tick"' in html
        assert 'data-pptf-role="sheet-id"' in html
        assert '--font-display: "IBM Plex Sans Condensed"' in html
        assert ".pptf-grid" in html and "linear-gradient" in html
    # 禁止 AI-slop：无阴影、无圆角卡片
    assert "box-shadow" in html  # 仅用于重置 box-shadow: none
    assert "box-shadow: " not in html.replace("box-shadow: none", "")
    assert "border-radius" not in html or "border-radius: 0" in html


def test_all_roles_and_elements_rendered_in_all_styles(outline: DeckOutline) -> None:
    htmls: dict[str, str] = {}
    for style_id in STYLES:
        html = render_html_deck(outline, style_id).html
        htmls[style_id] = html
        for slide in outline.slides:
            assert f'data-pptf-role="{slide.role}"' in html
        for role in (
            "title",
            "subtitle",
            "action-title",
            "callout-band",
            "callout",
            "page-number",
            "footer",
            "table-head",
            "table-cell",
            "chart-legend",
            "chart-category",
            "chart-bar",
            "image-frame",
            "image-alt",
            "image-path",
            "stat-value",
            "timeline-time",
            "quote-text",
        ):
            assert f'data-pptf-role="{role}"' in html, (style_id, role)
        if style_id == "technical":
            assert 'data-pptf-role="sheet-id"' in html
        else:
            assert 'data-pptf-role="masthead"' in html
        assert 'data-pptf-kind="image"' in html
        assert 'data-image-path="assets/diagram.png"' in html
        # 图片占位不产生外链 <img>
        assert "<img" not in html.lower()
        assert "javascript:" not in html.lower()
        # 表格所有单元格文本存在
        for cell in ("Editorial", "实心命题面板", "琥珀全幅带"):
            assert cell in html
        # 图表 series 名称存在
        for name in ("版式数", "可编辑块"):
            assert name in html
        # 所有角色均有文本块且全部原生
        assert html.count('data-pptf-node="text"') >= 80
    assert len(set(htmls.values())) == 3
    # 三套风格版式坐标/标记不同
    for left, right in (("editorial", "swiss"), ("swiss", "technical"), ("editorial", "technical")):
        assert htmls[left] != htmls[right]


def test_deterministic_render_snapshot_and_file_output(
    outline: DeckOutline, tmp_path: Path
) -> None:
    for style_id in STYLES:
        first = render_html_deck(outline, style_id)
        second = render_html_deck(outline, style_id)
        assert first.html == second.html
        assert first.to_dict() == second.to_dict()
        assert first.path is None and second.path is None
        out_a = tmp_path / f"{style_id}-a.html"
        out_b = tmp_path / f"{style_id}-b" / "deck.html"
        deck_a = render_html_deck(outline, style_id, out_path=out_a)
        deck_b = render_html_deck(outline, style_id, out_path=out_b)
        assert deck_a.path == out_a and deck_b.path == out_b
        assert out_a.read_bytes() == out_b.read_bytes()
        assert out_a.read_text(encoding="utf-8") == first.html
        assert deck_a.to_dict()["written"] is True
        assert "path" not in deck_a.to_dict()
        snap1 = outline_to_snapshot(outline, style_id)
        snap2 = outline_to_snapshot(outline, style_id)
        assert json.dumps(snap1, ensure_ascii=False, sort_keys=True) == json.dumps(
            snap2, ensure_ascii=False, sort_keys=True
        )
        assert "timestamp" not in first.html.lower()
        assert "generated at" not in first.html.lower()
        # 输出中不出现工作目录绝对路径
        assert str(tmp_path) not in first.html
        assert "/home/" not in first.html


def test_density_controls_whitespace_not_tokens(outline: DeckOutline) -> None:
    standard = render_html_deck(outline, "swiss", density="standard")
    compact = render_html_deck(outline, "swiss", density="compact")
    airy = render_html_deck(outline, "swiss", density="airy")
    assert compact.html != standard.html != airy.html
    for html in (compact.html, standard.html, airy.html):
        assert "--type-body: 36px;" in html
        assert "--color-accent: #1E2BFF;" in html
    cover_override = render_html_deck(outline, "swiss", density="compact", cover_density="airy")
    assert cover_override.html != compact.html
    assert cover_override.density == "compact"
    assert cover_override.cover_density == "airy"
    assert set(DENSITIES) == {"compact", "standard", "airy"}


def test_snapshot_contract_all_styles(outline: DeckOutline) -> None:
    for style_id in STYLES:
        snap = outline_to_snapshot(outline, style_id)
        assert snap["schema_version"] == 1
        assert snap["kind"] == "dom_snapshot"
        assert snap["title"] == outline.title
        assert snap["width_px"] == 1920 and snap["height_px"] == 1080
        assert len(snap["pages"]) == len(outline.slides)
        palette = get_stylepack(style_id).tokens.palette
        expected_bg = "#" + palette["background"].upper()
        for page in snap["pages"]:
            assert set(page.keys()) == SNAPSHOT_PAGE_KEYS
            assert page["role"] in SNAPSHOT_PAGE_ROLES
            assert page["background"] == expected_bg
            assert page["notes"].strip()
            assert page["images"] == []
            assert page["shapes"] or page["text_blocks"]
            for shape in page["shapes"]:
                assert set(shape.keys()) == {
                    "rect",
                    "fill",
                    "line_color",
                    "line_width_px",
                    "dashed",
                    "radius_px",
                    "kind",
                    "shadow",
                }
                rect = shape["rect"]
                assert rect["w"] > 0 and rect["h"] > 0
                assert 0 <= rect["x"] <= 1920 and 0 <= rect["y"] <= 1080
                assert rect["x"] + rect["w"] <= 1920.01
                assert rect["y"] + rect["h"] <= 1080.01
                assert shape["radius_px"] == 0
                assert shape["shadow"] is False
                assert shape["kind"] == "rect"
                for key in ("fill", "line_color"):
                    if shape[key] is not None:
                        assert re.match(r"^#[0-9A-F]{6}$", shape[key])
            for line in page["lines"]:
                assert set(line.keys()) == {
                    "x1",
                    "y1",
                    "x2",
                    "y2",
                    "color",
                    "width_px",
                    "dashed",
                }
                assert re.match(r"^#[0-9A-F]{6}$", line["color"])
                assert line["width_px"] > 0
                for key in ("x1", "x2"):
                    assert 0 <= line[key] <= 1920
                for key in ("y1", "y2"):
                    assert 0 <= line[key] <= 1080
            for block in page["text_blocks"]:
                assert set(block.keys()) == {
                    "text",
                    "rect",
                    "font_size_px",
                    "color",
                    "bold",
                    "font_weight",
                    "font_family",
                    "align",
                    "valign",
                    "line_height",
                    "pre",
                    "italic",
                    "letter_spacing_px",
                }
                assert block["text"].strip()
                rect = block["rect"]
                assert rect["w"] > 0 and rect["h"] > 0
                assert 0 <= rect["x"] <= 1920 and 0 <= rect["y"] <= 1080
                assert rect["x"] + rect["w"] <= 1920.01
                assert rect["y"] + rect["h"] <= 1080.01
                assert block["font_size_px"] >= 26
                assert re.match(r"^#[0-9A-F]{6}$", block["color"])
                assert block["font_family"]
                assert block["align"] in ("left", "center", "right")
                assert block["valign"] in ("top", "middle", "bottom")
                assert isinstance(block["bold"], bool)
            all_text = "\n".join(b["text"] for b in page["text_blocks"])
            if page is snap["pages"][-1]:
                assert "按大纲接入生成流程" in all_text
                assert "STYLE-002" in all_text
            if page is snap["pages"][9]:
                assert "Editorial" in all_text
                assert "琥珀全幅带" in all_text
            if page is snap["pages"][7]:
                assert "版式数" in all_text
                assert "可编辑块" in all_text
            if page is snap["pages"][14]:
                assert "assets/diagram.png" in all_text
                assert "系统结构示意图占位" in all_text
        # snapshot 输出不含绝对路径
        serialized = json.dumps(snap, ensure_ascii=False)
        assert "/home/" not in serialized
        assert "file://" not in serialized


def test_snapshot_maps_to_blueprint_and_convertible_native_pptx(
    outline: DeckOutline, tmp_path: Path
) -> None:
    for style_id in STYLES:
        snap = outline_to_snapshot(outline, style_id)
        bp = snapshot_to_blueprint(snap, canvas="standard")
        assert len(bp.pages) == len(outline.slides)
        assert bp.title == outline.title
        out_dir = tmp_path / f"{style_id}-native"
        result = convert_html_to_native(snap, out_dir, canvas="standard")
        assert result.pptx_path.is_file()
        report = result.report
        gates = report["gates"]
        assert gates["adapter_policy_ok"] is True
        assert gates["static_ok"] is True
        assert gates["ooxml_ok"] is True
        assert gates["semantic_ok"] is True
        assert gates["editability_ok"] is True
        assert report["text_editable"] is True
        assert report["native_ratio"] >= 0.9
        assert report["editable_text_ratio"] > 0
        assert gates["editability_min_font_pt"] >= 13.0
        assert report["image_layers"] == []  # 图片为可编辑占位，不整页截图
        prs = Presentation(str(result.pptx_path))
        assert len(prs.slides) == len(outline.slides)
        texts: list[str] = []
        notes: list[str] = []
        for slide in prs.slides:
            for shape in slide.shapes:
                if shape.has_text_frame:
                    texts.append(shape.text_frame.text)
            notes.append(slide.notes_slide.notes_text_frame.text if slide.has_notes_slide else "")
        joined = "\n".join(texts)
        assert outline.title in joined
        assert "按大纲接入生成流程" in joined
        assert "Editorial" in joined and "琥珀全幅带" in joined
        assert "版式数" in joined and "可编辑块" in joined
        assert "assets/diagram.png" in joined
        assert "系统结构示意图占位" in joined
        assert all(n.strip() for n in notes)
        assert outline.slides[-1].notes.strip() in notes[-1]
        conv = json.loads((out_dir / "conversion_report.json").read_text(encoding="utf-8"))
        assert conv["gates"]["static_ok"] is True
        assert conv["gates"]["editability_ok"] is True
        assert str(tmp_path) not in json.dumps(report, ensure_ascii=False)


def test_template_tokens_and_loader_validation() -> None:
    assert list_html_templates() == ("editorial", "swiss", "technical")
    for style_id in STYLES:
        template = load_html_template(style_id)
        assert isinstance(template, HtmlTemplate)
        assert template.style_id == style_id
        assert template.schema_version == 1
        assert template.version == "1.0.0"
        assert set(template.fonts) == {"display", "body", "mono"}
        for stack in template.fonts.values():
            assert len(stack) >= 2
            assert stack[-1] in ("serif", "sans-serif", "monospace")
            assert any(
                marker in family
                for family in stack
                for marker in ("Microsoft YaHei", "Noto", "Source Han")
            )
            assert all("http" not in name and "url" not in name for name in stack)
        assert template.to_dict()["style_id"] == style_id
        assert load_html_template(style_id).to_dict() == template.to_dict()
        raw = json.loads((HTML_TEMPLATES_DIR / f"{style_id}.json").read_text(encoding="utf-8"))
        assert validate_html_template_data(raw).to_dict() == template.to_dict()
    with pytest.raises(StylePackNotFoundError):
        load_html_template("unknown")
    with pytest.raises(StylePackNotFoundError):
        load_html_template("")
    raw = json.loads((HTML_TEMPLATES_DIR / "swiss.json").read_text(encoding="utf-8"))
    bad = json.loads(json.dumps(raw))
    bad["fonts"]["display"] = ["Archivo"]
    with pytest.raises(StylePackValidationError):
        validate_html_template_data(bad)
    bad = json.loads(json.dumps(raw))
    bad["fonts"]["body"] = ["Archivo", "https://evil.example/font.woff2", "sans-serif"]
    with pytest.raises(StylePackValidationError):
        validate_html_template_data(bad)
    bad = json.loads(json.dumps(raw))
    bad["layout"]["unknown_key"] = 1
    with pytest.raises(StylePackValidationError):
        validate_html_template_data(bad)
    bad = json.loads(json.dumps(raw))
    bad["extra"] = True
    with pytest.raises(StylePackValidationError):
        validate_html_template_data(bad)


def test_direct_constructors_minimal_cover_section_render() -> None:
    outline = DeckOutline(
        title="Minimal <deck>",
        slides=(
            SlideSpec(role="cover", title="Cover only"),
            SlideSpec(role="section", title="Section only", subtitle="No elements"),
            SlideSpec(
                role="summary",
                title="Summary",
                elements=(
                    SlideElement(kind="text", text="一句结论 & 行动"),
                    SlideElement(kind="callout", text="立即执行"),
                ),
            ),
        ),
    )
    for style_id in STYLES:
        html = render_html_deck(outline, style_id).html
        assert html.count('class="slide pptf-slide') == 3
        assert "Minimal &lt;deck&gt;" in html
        assert "一句结论 &amp; 行动" in html
        assert "立即执行" in html
        snap = outline_to_snapshot(outline, style_id)
        assert len(snap["pages"]) == 3
        assert snap["author"] == "PPTForge"
        assert [p["role"] for p in snap["pages"]] == ["cover", "section", "summary"]


def test_optional_chrome_dom_smoke(outline: DeckOutline, tmp_path: Path) -> None:
    # 确定性断言始终执行；仅当显式开启本地 Chrome smoke 且二进制可用时额外校验 DOM。
    html_path = tmp_path / "swiss.html"
    deck = render_html_deck(outline, "swiss", out_path=html_path)
    assert html_path.read_text(encoding="utf-8") == deck.html
    assert "<script" not in deck.html.lower()
    assert "<<<<<<<" not in deck.html and ">>>>>>>" not in deck.html
    assert "text" in ELEMENT_KINDS
    assert "content" in SLIDE_ROLES
    if os.environ.get("PPTFORGE_STYLE002_CHROME_SMOKE") != "1":
        return
    chrome = shutil.which("google-chrome") or shutil.which("chromium")
    if chrome is None:
        return
    proc = subprocess.run(
        [
            chrome,
            "--headless=new",
            "--no-sandbox",
            "--disable-gpu",
            "--dump-dom",
            html_path.as_uri(),
        ],
        capture_output=True,
        text=True,
        timeout=60,
        check=False,
    )
    assert proc.returncode == 0, proc.stderr[:500]
    assert proc.stdout.count('class="slide pptf-slide') == len(outline.slides)
    assert 'data-pptf-style="swiss"' in proc.stdout


def test_malformed_template_raises_stylepack_error_with_field_paths() -> None:
    raw = json.loads((HTML_TEMPLATES_DIR / "swiss.json").read_text(encoding="utf-8"))
    assert HtmlTemplate.from_dict(raw).style_id == "swiss"
    raw_validated = validate_html_template_data(raw)
    assert raw_validated.to_dict() == HtmlTemplate.from_dict(raw).to_dict()

    for non_mapping in ([], "template", 3, None, True):
        with pytest.raises(StylePackValidationError):
            HtmlTemplate.from_dict(non_mapping)  # type: ignore[arg-type]
        with pytest.raises(StylePackValidationError):
            validate_html_template_data(non_mapping)  # type: ignore[arg-type]

    for key in (
        "schema_version",
        "style_id",
        "version",
        "provenance",
        "fonts",
        "font_weights",
        "type_multipliers",
        "layout",
        "density",
    ):
        bad = copy.deepcopy(raw)
        del bad[key]
        for validator in (HtmlTemplate.from_dict, validate_html_template_data):
            with pytest.raises(StylePackValidationError) as excinfo:
                validator(bad)
            assert key in (excinfo.value.field or "")

    bad = copy.deepcopy(raw)
    bad["extra_top"] = 1
    for validator in (HtmlTemplate.from_dict, validate_html_template_data):
        with pytest.raises(StylePackValidationError) as excinfo:
            validator(bad)
        assert "extra_top" in (excinfo.value.field or "")

    for section in ("fonts", "font_weights", "type_multipliers", "layout", "density"):
        original = raw[section]
        assert isinstance(original, dict)
        for key in list(original):
            bad = copy.deepcopy(raw)
            del bad[section][key]
            for validator in (HtmlTemplate.from_dict, validate_html_template_data):
                with pytest.raises(StylePackValidationError) as excinfo:
                    validator(bad)
                assert section in (excinfo.value.field or "")
                assert str(key) in (excinfo.value.field or "")
        bad = copy.deepcopy(raw)
        bad[section]["unknown_extra"] = 1
        for validator in (HtmlTemplate.from_dict, validate_html_template_data):
            with pytest.raises(StylePackValidationError) as excinfo:
                validator(bad)
            assert section in (excinfo.value.field or "")
            assert "unknown_extra" in (excinfo.value.field or "")
        for wrong in (None, [], "not-a-mapping", 3):
            bad = copy.deepcopy(raw)
            bad[section] = wrong
            for validator in (HtmlTemplate.from_dict, validate_html_template_data):
                with pytest.raises(StylePackValidationError) as excinfo:
                    validator(bad)
                assert section in (excinfo.value.field or "")

    wrong_values: list[tuple[str, Any, str]] = [
        (
            "fonts",
            {
                "display": "Archivo",
                "body": ["Source Han Sans CN", "sans-serif"],
                "mono": ["IBM Plex Mono", "Microsoft YaHei", "monospace"],
            },
            "fonts.display",
        ),
        (
            "fonts",
            {
                "display": [1, "sans-serif"],
                "body": ["Source Han Sans CN", "sans-serif"],
                "mono": ["IBM Plex Mono", "Microsoft YaHei", "monospace"],
            },
            "fonts.display",
        ),
        ("font_weights", {**raw["font_weights"], "body": "bold"}, "font_weights.body"),
        ("font_weights", {**raw["font_weights"], "body": 450}, "font_weights.body"),
        ("type_multipliers", {**raw["type_multipliers"], "body": "1.0"}, "type_multipliers.body"),
        ("layout", {**raw["layout"], "band_full_bleed": "yes"}, "layout.band_full_bleed"),
        ("layout", {**raw["layout"], "header_top_px": 1.5}, "layout.header_top_px"),
        ("layout", {**raw["layout"], "grid_color_token": "not-a-color"}, "layout.grid_color_token"),
        ("density", {**raw["density"], "compact": "0.8"}, "density.compact"),
        ("density", {**raw["density"], "standard": 0.9}, "density.standard"),
    ]
    for section, replacement, expected_field in wrong_values:
        bad = copy.deepcopy(raw)
        bad[section] = replacement
        for validator in (HtmlTemplate.from_dict, validate_html_template_data):
            with pytest.raises(StylePackValidationError) as excinfo:
                validator(bad)
            assert expected_field in (excinfo.value.field or "")


def test_whitespace_only_required_text_rejected() -> None:
    blanks = ("", "   ", "\t", "\n\n", " \t\n ")
    for kind in ("text", "quote", "callout"):
        for blank in blanks:
            with pytest.raises(DesignValidationError, match="不能为空|缺少|纯空白"):
                SlideElement(kind=kind, text=blank)
            with pytest.raises(DesignValidationError):
                SlideElement.from_dict({"kind": kind, "text": blank})
    for blank in blanks:
        with pytest.raises(DesignValidationError):
            SlideElement(kind="chart", text=blank)
        with pytest.raises(DesignValidationError):
            SlideElement(kind="chart", title="占位", text=blank)
        with pytest.raises(DesignValidationError):
            SlideElement.from_dict({"kind": "chart", "text": blank})
    for kind in ("text", "quote", "callout", "chart"):
        slide = {"role": "content", "title": "标题", "elements": [{"kind": kind, "text": " \t "}]}
        with pytest.raises(DesignValidationError):
            DeckOutline.from_dict({"title": "Deck", "slides": [slide]})
    # 正常非空白文本通过校验，且渲染出非空内容
    assert SlideElement(kind="text", text=" 有效文本 ").text == " 有效文本 "
    assert SlideElement(kind="text", text="有效", title=" ", caption="\t").text == "有效"
    outline = DeckOutline(
        title="Whitespace guard",
        slides=(
            SlideSpec(
                role="summary",
                title="结论",
                elements=(
                    SlideElement(kind="text", text=" 有效正文 "),
                    SlideElement(kind="quote", text="有效引语"),
                    SlideElement(kind="callout", text="有效结论"),
                    SlideElement(kind="chart", title="占位", text="有效占位说明"),
                ),
            ),
        ),
    )
    for style_id in STYLES:
        html = render_html_deck(outline, style_id).html
        assert "有效正文" in html
        assert "有效引语" in html
        assert "有效结论" in html
        assert "有效占位说明" in html
        snap = outline_to_snapshot(outline, style_id)
        all_text = "\n".join(
            block["text"] for page in snap["pages"] for block in page["text_blocks"]
        )
        assert "有效正文" in all_text and "有效占位说明" in all_text
