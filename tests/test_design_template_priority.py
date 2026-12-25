"""AESTH-004：风格模板优先级与内置风格模板包回归测试（无 skip，离线确定性）。"""

from __future__ import annotations

import hashlib
import json
import xml.etree.ElementTree as ET
import zipfile
from pathlib import Path
from typing import Any

import pytest
from PIL import Image
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.util import Inches, Pt

from pptforge.design import (
    DEFAULT_STYLE_ID,
    DESIGN_SOURCE_SCHEMA_VERSION,
    DESIGN_TOKENS_SCHEMA_VERSION,
    REQUIRED_LAYOUT_TYPES,
    SOURCE_METADATA_SCHEMA_VERSION,
    STYLEPACK_SCHEMA_VERSION,
    DesignInputError,
    DesignOrigin,
    DesignProfile,
    DesignSource,
    DesignValidationError,
    SourceMetadata,
    SourceNotice,
    StylePack,
    StylePackNotFoundError,
    StylePackValidationError,
    TemplateTokens,
    auto_select_style,
    contrast_ratio,
    design_source_review_profile_id,
    design_source_to_review_profile,
    get_stylepack,
    list_profiles,
    list_stylepacks,
    load_review_json,
    load_stylepack,
    resolve_design_source,
    resolve_design_source_to_review_profile,
    resolve_stylepack,
    review_deck,
    validate_profile,
    validate_stylepack,
    validate_stylepack_data,
    write_review_json,
)
from pptforge.design.stylepacks import (
    REQUIRED_ANTI_SLOP_IDS,
    REQUIRED_CONTRAST_CHECKS,
    STYLEPACKS_DIR,
)
from pptforge.engine.fonts import set_run_font

REPO_ROOT = Path(__file__).resolve().parents[1]
UGLY_DECK = REPO_ROOT / "examples" / "product" / "ugly_decks" / "theme_card_audit_ugly.pptx"
_A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"


# ---------------------------------------------------------------------------
# helpers
# ---------------------------------------------------------------------------


def _sha(path: Path) -> str:
    return hashlib.sha256(path.read_bytes()).hexdigest()


def _rewrite_theme(pptx_path: Path, transform: Any) -> None:
    with zipfile.ZipFile(pptx_path) as archive:
        infos = archive.infolist()
        payload = {info.filename: archive.read(info.filename) for info in infos}
    theme_names = [
        name
        for name in payload
        if name.startswith("ppt/theme/theme") and name.endswith(".xml")
    ]
    assert theme_names
    payload[theme_names[0]] = transform(payload[theme_names[0]])
    tmp = pptx_path.with_suffix(".tmp")
    with zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as out:
        for info in infos:
            out.writestr(info, payload[info.filename])
    tmp.replace(pptx_path)


def _customize_theme(
    pptx_path: Path,
    *,
    accent1: str = "7C3AED",
    fonts: tuple[str, str] = ("Microsoft YaHei", "Microsoft YaHei"),
    theme_name: str = "Brand Theme",
    clr_name: str = "Brand",
    extra_slots: dict[str, str] | None = None,
) -> None:
    def transform(data: bytes) -> bytes:
        root = ET.fromstring(data)
        root.set("name", theme_name)
        ns = {"a": _A_NS}
        clr = root.find(".//a:clrScheme", ns)
        assert clr is not None
        clr.set("name", clr_name)
        slots = {"accent1": accent1, "dk2": "2B2358", "lt2": "F2EEFA"}
        if extra_slots:
            slots.update(extra_slots)
        for slot, value in slots.items():
            element = clr.find(f"a:{slot}", ns)
            assert element is not None
            for child in list(element):
                element.remove(child)
            srgb = ET.SubElement(element, f"{{{_A_NS}}}srgbClr")
            srgb.set("val", value)
        font_scheme = root.find(".//a:fontScheme", ns)
        assert font_scheme is not None
        major, minor = fonts
        for which, face in (("majorFont", major), ("minorFont", minor)):
            node = font_scheme.find(f"a:{which}", ns)
            if node is None:
                continue
            for tag in ("latin", "ea"):
                element = node.find(f"a:{tag}", ns)
                if element is not None:
                    element.set("typeface", face)
        return ET.tostring(root, xml_declaration=True, encoding="UTF-8")

    _rewrite_theme(pptx_path, transform)


def _make_deck(
    path: Path,
    *,
    width_in: float = 13.333,
    height_in: float = 7.5,
    slides: int = 1,
    logo: bool = False,
    logo_color: tuple[int, int, int] = (200, 30, 30),
    title: str | None = None,
    asset_dir: Path | None = None,
) -> Path:
    prs = Presentation()
    prs.slide_width = Inches(width_in)
    prs.slide_height = Inches(height_in)
    for _ in range(slides):
        slide = prs.slides.add_slide(prs.slide_layouts[6])
        if title is not None:
            box = slide.shapes.add_textbox(
                Inches(0.8), Inches(0.5), Inches(11.5), Inches(0.9)
            )
            run = box.text_frame.paragraphs[0].add_run()
            run.text = title
            run.font.size = Pt(32)
            run.font.color.rgb = RGBColor.from_string("0B1F3A")
            set_run_font(run, "Microsoft YaHei")
            body = slide.shapes.add_textbox(
                Inches(0.8), Inches(1.8), Inches(11.0), Inches(3.0)
            )
            body_run = body.text_frame.paragraphs[0].add_run()
            body_run.text = "留存提升 12%，口径来自脱敏样本。"
            body_run.font.size = Pt(18)
            body_run.font.color.rgb = RGBColor.from_string("1F2937")
            set_run_font(body_run, "Microsoft YaHei")
    if logo:
        target = prs.slides[0] if slides > 0 else prs.slides.add_slide(prs.slide_layouts[6])
        image_dir = asset_dir or path.parent
        image_dir.mkdir(parents=True, exist_ok=True)
        image_path = image_dir / f"{path.stem}-logo.png"
        Image.new("RGB", (64, 64), logo_color).save(image_path)
        target.shapes.add_picture(
            str(image_path), Inches(0.2), Inches(0.2), Inches(0.4), Inches(0.4)
        )
    prs.save(str(path))
    return path


def _branded_deck(
    path: Path,
    *,
    accent1: str = "7C3AED",
    fonts: tuple[str, str] = ("Microsoft YaHei", "Microsoft YaHei"),
    width_in: float = 13.333,
    height_in: float = 7.5,
    slides: int = 2,
    logo: bool = True,
    title: str | None = None,
) -> Path:
    _make_deck(
        path,
        width_in=width_in,
        height_in=height_in,
        slides=slides,
        logo=logo,
        title=title,
        asset_dir=path.parent,
    )
    _customize_theme(path, accent1=accent1, fonts=fonts)
    return path


def _notice_codes(source: DesignSource) -> list[str]:
    return [notice.code for notice in source.notices]


def _assert_roundtrip(source: DesignSource) -> None:
    payload = source.to_dict()
    assert DesignSource.model_validate(source.to_dict()) == source
    assert DesignSource.model_validate_json(source.to_json()).to_dict() == payload
    assert TemplateTokens.from_dict(source.tokens.to_dict()).to_dict() == source.tokens.to_dict()
    assert (
        SourceMetadata.from_dict(source.metadata.to_dict()).to_dict()
        == source.metadata.to_dict()
    )


def _independent_contrast(foreground: str, background: str) -> float:
    def luminance(color: str) -> float:
        channels = [int(color[i : i + 2], 16) / 255.0 for i in (0, 2, 4)]
        linear = [
            value / 12.92 if value <= 0.04045 else ((value + 0.055) / 1.055) ** 2.4
            for value in channels
        ]
        return 0.2126 * linear[0] + 0.7152 * linear[1] + 0.0722 * linear[2]

    first, second = luminance(foreground), luminance(background)
    lighter, darker = max(first, second), min(first, second)
    return (lighter + 0.05) / (darker + 0.05)


def _stylepack_data(style_id: str) -> dict[str, Any]:
    return json.loads((STYLEPACKS_DIR / f"{style_id}.json").read_text(encoding="utf-8"))


# ---------------------------------------------------------------------------
# 风格模板包：内置资产、token、WCAG、版式目录、许可证
# ---------------------------------------------------------------------------


def test_builtin_stylepacks_list_get_validate_and_metadata() -> None:
    assert list_stylepacks() == ("editorial", "swiss", "technical")
    assert auto_select_style() == DEFAULT_STYLE_ID == "swiss"
    for style_id in list_stylepacks():
        pack = get_stylepack(style_id)
        assert validate_stylepack(pack) is pack
        assert load_stylepack(style_id) == pack
        assert pack.schema_version == STYLEPACK_SCHEMA_VERSION == 1
        assert pack.style_id == style_id
        assert pack.review_profile_id == style_id
        assert pack.review_profile_id in list_profiles()
        assert pack.version == "1.0.0"
        assert pack.display_name and pack.description
        assert pack.tokens.schema_version == DESIGN_TOKENS_SCHEMA_VERSION == 1
        assert pack.provenance["license"] == "MIT"
        assert pack.provenance["assets"].startswith("none")
        assert "Microsoft YaHei" in pack.provenance["fonts_policy"]
        assert set(pack.layouts) >= set(REQUIRED_LAYOUT_TYPES)
        assert {item["rule_id"] for item in pack.anti_slop} >= set(REQUIRED_ANTI_SLOP_IDS)
        assert all(item["severity"] == "redline" for item in pack.anti_slop)
        assert pack.style_bans
        # roundtrip / deterministic
        dumped = pack.to_dict()
        assert StylePack.from_dict(dumped).to_dict() == dumped
        assert StylePack.model_validate_json(pack.to_json()).to_dict() == dumped
        assert json.dumps(pack.to_dict(), ensure_ascii=False, sort_keys=True) == json.dumps(
            pack.to_dict(), ensure_ascii=False, sort_keys=True
        )


def test_stylepack_tokens_and_wcag_contrast() -> None:
    for style_id in list_stylepacks():
        pack = get_stylepack(style_id)
        tokens = pack.tokens
        assert tokens.canvas_width_in == pytest.approx(13.333, abs=0.001)
        assert tokens.canvas_height_in == pytest.approx(7.5, abs=0.001)
        assert tokens.grid["columns"] == 12
        assert 0 < tokens.grid["margin_x_in"] * 2 < tokens.canvas_width_in
        assert 0 < tokens.grid["margin_y_in"] * 2 < tokens.canvas_height_in
        assert list(tokens.spacing.values()) == sorted(tokens.spacing.values())
        assert all(value >= 0 for value in tokens.radius.values())
        assert tokens.radius["none"] == 0.0
        assert tokens.hairline_pt >= 0.25
        assert tokens.line_rules
        assert tokens.type_scale["body"] >= 18.0
        assert min(tokens.type_scale.values()) >= 13.0
        assert 1.1 <= tokens.type_ratio <= 3.0

        # 字体 token 只用微软雅黑体系，不引入外部字体文件
        aliases = {"Microsoft YaHei", "Microsoft YaHei UI", "微软雅黑", "微软雅黑 UI"}
        assert tokens.fonts["body"] in aliases
        assert tokens.fonts["display"] in aliases
        assert tokens.fonts["mono"] in aliases
        assert set(tokens.fonts["allowed"]) <= aliases
        assert set(tokens.fonts["fallbacks"]) <= aliases
        assert "不打包" in tokens.fonts["strategy"] or "no font files" in tokens.fonts["strategy"]

        # WCAG 对比度（测试侧独立计算，不复用生产 helper 结论）
        for foreground, background, minimum in REQUIRED_CONTRAST_CHECKS:
            actual = _independent_contrast(
                tokens.palette[foreground], tokens.palette[background]
            )
            assert actual >= minimum - 1e-9, (
                f"{style_id}: {foreground}/{background} {actual:.2f} < {minimum}"
            )
        for check in tokens.contrast["checks"]:
            actual = _independent_contrast(
                tokens.palette[check["foreground"]], tokens.palette[check["background"]]
            )
            assert actual >= check["minimum"] - 1e-9
            assert actual == pytest.approx(
                contrast_ratio(
                    tokens.palette[check["foreground"]], tokens.palette[check["background"]]
                ),
                abs=1e-9,
            )
        assert tokens.contrast["min_body"] >= 4.5
        assert tokens.contrast["min_large"] >= 3.0

        # 不得打包外部素材/字体文件（目录只需 __init__.py + 3 个 JSON）
        files = [
            path
            for path in STYLEPACKS_DIR.rglob("*")
            if path.is_file() and "__pycache__" not in path.parts
        ]
        assert all(path.suffix in {".py", ".json"} for path in files)


def test_stylepack_layout_catalog_semantic_slots_no_coordinates() -> None:
    forbidden = {"x", "y", "left", "top", "right", "bottom", "width", "height", "bbox", "rect"}
    for style_id in list_stylepacks():
        pack = get_stylepack(style_id)
        tokens = pack.tokens
        for layout_name in REQUIRED_LAYOUT_TYPES:
            layout = pack.layouts[layout_name]
            assert set(layout) == {"purpose", "density", "slots", "rules"}
            assert layout["purpose"]
            assert layout["density"] in {"low", "medium", "high"}
            assert layout["rules"]
            assert layout["slots"]
            slot_names = [slot["slot"] for slot in layout["slots"]]
            assert len(slot_names) == len(set(slot_names))
            for slot in layout["slots"]:
                assert not (set(slot) & forbidden)
                if "color_token" in slot:
                    assert slot["color_token"] in tokens.palette
                if "surface_token" in slot:
                    assert slot["surface_token"] in tokens.palette
                if "size_token" in slot:
                    assert slot["size_token"] in tokens.type_scale
                if "font_token" in slot:
                    assert slot["font_token"] in {"body", "display", "mono"}


def test_stylepack_validation_rejects_invalid_tokens_and_low_contrast() -> None:
    # 低对比度：ink 改为接近纸底颜色
    low = _stylepack_data("editorial")
    low["tokens"]["palette"]["ink"] = "E8E0D0"
    with pytest.raises(StylePackValidationError) as exc_info:
        validate_stylepack_data(low)
    assert isinstance(exc_info.value, DesignValidationError)
    assert isinstance(exc_info.value, ValueError)

    # 删除 WCAG checks（即使颜色未变也必须显式声明校验）
    no_checks = _stylepack_data("swiss")
    no_checks["tokens"]["contrast"]["checks"] = []
    with pytest.raises(StylePackValidationError):
        validate_stylepack_data(no_checks)

    # 降低 WCAG 阈值
    weak = _stylepack_data("technical")
    weak["tokens"]["contrast"]["min_body"] = 2.0
    with pytest.raises(StylePackValidationError):
        validate_stylepack_data(weak)

    # 非法颜色
    bad_hex = _stylepack_data("swiss")
    bad_hex["tokens"]["palette"]["accent"] = "ZZZZZZ"
    with pytest.raises(StylePackValidationError):
        validate_stylepack_data(bad_hex)

    # 非法 token / 字号 / 字体
    bad_scale = _stylepack_data("editorial")
    bad_scale["tokens"]["type_scale"]["body"] = 10.0
    with pytest.raises(StylePackValidationError):
        validate_stylepack_data(bad_scale)
    bad_font = _stylepack_data("editorial")
    bad_font["tokens"]["fonts"]["body"] = "Comic Sans MS"
    with pytest.raises(StylePackValidationError):
        validate_stylepack_data(bad_font)

    # 未知 token 引用 / 坐标键 / 缺少必需版式
    bad_ref = _stylepack_data("swiss")
    bad_ref["layouts"]["cover"]["slots"][0]["color_token"] = "nope"
    with pytest.raises(StylePackValidationError):
        validate_stylepack_data(bad_ref)
    bad_coord = _stylepack_data("swiss")
    bad_coord["layouts"]["cover"]["slots"][0]["x"] = 1.5
    with pytest.raises(StylePackValidationError):
        validate_stylepack_data(bad_coord)
    missing_layout = _stylepack_data("technical")
    del missing_layout["layouts"]["quote"]
    with pytest.raises(StylePackValidationError):
        validate_stylepack_data(missing_layout)

    # 缺少必需 anti-slop / 未知 review profile
    missing_slop = _stylepack_data("editorial")
    missing_slop["anti_slop"] = [
        item for item in missing_slop["anti_slop"] if item["rule_id"] != "SLOP005"
    ]
    with pytest.raises(StylePackValidationError):
        validate_stylepack_data(missing_slop)
    bad_profile = _stylepack_data("editorial")
    bad_profile["review_profile_id"] = "unknown-profile"
    with pytest.raises(StylePackValidationError):
        validate_stylepack_data(bad_profile)


def test_stylepack_unknown_and_resolve_errors() -> None:
    with pytest.raises(StylePackNotFoundError):
        get_stylepack("unknown")
    with pytest.raises(StylePackNotFoundError):
        get_stylepack("")
    with pytest.raises(StylePackNotFoundError):
        resolve_stylepack(style_id="nope")
    with pytest.raises(StylePackNotFoundError):
        resolve_stylepack(default_style="nope")
    with pytest.raises(ValueError):
        validate_stylepack("not-a-stylepack")  # type: ignore[arg-type]

    path_like = "/home/10053917/private/stylepack"
    with pytest.raises(StylePackNotFoundError) as exc_info:
        get_stylepack(path_like)
    message = str(exc_info.value)
    assert "/home/" not in message
    assert "10053917" not in message
    assert "<redacted-path>" in message

    assert resolve_stylepack(style_id="editorial").style_id == "editorial"
    assert resolve_stylepack(default_style="technical").style_id == "technical"
    assert resolve_stylepack().style_id == DEFAULT_STYLE_ID
    assert (
        resolve_stylepack(style_id="technical", default_style="editorial").style_id
        == "technical"
    )


# ---------------------------------------------------------------------------
# 优先级矩阵
# ---------------------------------------------------------------------------


def test_priority_matrix_template_style_source_preset(tmp_path: Path) -> None:
    template = _branded_deck(tmp_path / "template.pptx", accent1="0F766E", slides=1)
    source = _branded_deck(tmp_path / "source.pptx", accent1="7C3AED")
    plain = _make_deck(tmp_path / "plain.pptx", slides=1)

    # 仅模板
    tpl_only = resolve_design_source(template_path=template)
    assert tpl_only.origin is DesignOrigin.user_template
    assert tpl_only.style_id is None
    assert tpl_only.review_profile_id == "consulting"
    assert tpl_only.tokens.palette["accent"] == "0F766E"
    assert tpl_only.metadata.inherited_layouts is True
    assert tpl_only.metadata.layout_rebuilt is False

    # 仅显式 style
    style_only = resolve_design_source(style_id="editorial")
    assert style_only.origin is DesignOrigin.user_style
    assert style_only.style_id == "editorial"
    assert style_only.review_profile_id == "editorial"
    assert (
        style_only.tokens.palette["accent"]
        == get_stylepack("editorial").tokens.palette["accent"]
    )

    # 仅品牌源稿
    source_only = resolve_design_source(source_deck_path=source)
    assert source_only.origin is DesignOrigin.source_theme
    assert source_only.style_id is None
    assert source_only.review_profile_id == "consulting"
    assert source_only.tokens.palette["accent"] == "7C3AED"
    assert source_only.metadata.inherited_theme_colors is True
    assert source_only.metadata.inherited_layouts is False
    assert source_only.metadata.layout_rebuilt is True

    # 仅预设（无任何来源）→ 自动选择 swiss
    preset_only = resolve_design_source()
    assert preset_only.origin is DesignOrigin.preset_style
    assert preset_only.style_id == DEFAULT_STYLE_ID
    assert preset_only.review_profile_id == "swiss"
    assert _notice_codes(preset_only) == ["DS001"]

    # 模板 + 源 + style + default_style → 模板最高
    all_inputs = resolve_design_source(
        template_path=template,
        source_deck_path=source,
        style_id="technical",
        default_style="editorial",
    )
    assert all_inputs.origin is DesignOrigin.user_template
    assert all_inputs.style_id is None
    assert all_inputs.tokens.palette["accent"] == "0F766E"
    assert all_inputs.review_profile_id == "consulting"
    assert "DS006" in _notice_codes(all_inputs)
    assert "DS007" in _notice_codes(all_inputs)

    # 模板 + style → 模板最高
    template_style = resolve_design_source(template_path=template, style_id="technical")
    assert template_style.origin is DesignOrigin.user_template
    assert template_style.tokens.palette["accent"] == "0F766E"
    assert "DS007" in _notice_codes(template_style)

    # 模板 + 源 → 模板最高
    template_source = resolve_design_source(template_path=template, source_deck_path=source)
    assert template_source.origin is DesignOrigin.user_template
    assert template_source.tokens.palette["accent"] == "0F766E"
    assert "DS006" in _notice_codes(template_source)

    # style + 源 → style 覆盖源品牌
    style_source = resolve_design_source(source_deck_path=source, style_id="technical")
    assert style_source.origin is DesignOrigin.user_style
    assert style_source.style_id == "technical"
    assert style_source.review_profile_id == "technical"
    assert style_source.tokens.palette["accent"] == get_stylepack("technical").tokens.palette[
        "accent"
    ]
    assert style_source.metadata.brand_detected is True
    assert style_source.metadata.inherited_theme_colors is False
    assert style_source.metadata.inherited_layouts is False
    assert style_source.metadata.layout_rebuilt is True
    assert "DS005" in _notice_codes(style_source)

    # 源 + default_style → 源品牌优先于默认预设
    source_default = resolve_design_source(source_deck_path=source, default_style="technical")
    assert source_default.origin is DesignOrigin.source_theme
    assert source_default.tokens.palette["accent"] == "7C3AED"
    assert source_default.review_profile_id == "consulting"

    # style + default_style → 显式 style 优先于 default_style
    style_default = resolve_design_source(style_id="editorial", default_style="technical")
    assert style_default.origin is DesignOrigin.user_style
    assert style_default.style_id == "editorial"
    assert style_default.review_profile_id == "editorial"

    # 无品牌源稿 + default_style → 预设按 default_style
    unbranded_fallback = resolve_design_source(
        source_deck_path=plain, default_style="technical"
    )
    assert unbranded_fallback.origin is DesignOrigin.preset_style
    assert unbranded_fallback.style_id == "technical"
    assert unbranded_fallback.review_profile_id == "technical"
    assert "DS002" in _notice_codes(unbranded_fallback)


def test_explicit_style_preserves_source_logo_metadata_only(tmp_path: Path) -> None:
    source = _branded_deck(tmp_path / "source.docx.pptx", accent1="7C3AED", logo=True)
    style = get_stylepack("editorial")
    source_result = resolve_design_source(source_deck_path=source)
    assert source_result.metadata.logo["present"] is True
    assert source_result.metadata.logo["count"] >= 1
    assert source_result.metadata.logo["media_sha256"]

    result = resolve_design_source(source_deck_path=source, style_id="editorial")
    assert result.origin is DesignOrigin.user_style
    assert result.tokens.to_dict() == style.tokens.to_dict()
    assert result.metadata.inherited_logo is True
    assert result.metadata.logo["present"] is True
    assert result.metadata.brand_detected is True
    assert result.metadata.inherited_theme_colors is False
    assert result.metadata.inherited_fonts is False
    assert result.metadata.inherited_canvas is False
    assert result.metadata.inherited_layouts is False
    assert result.metadata.layout_rebuilt is True
    assert result.metadata.theme_slots.get("accent1") == "7C3AED"
    assert "DS005" in _notice_codes(result)


def test_source_brand_inheritance_and_layout_rebuild_semantics(tmp_path: Path) -> None:
    source = _branded_deck(
        tmp_path / "brand_4x3.pptx",
        accent1="7C3AED",
        width_in=10.0,
        height_in=7.5,
        logo=True,
    )
    sha_before = _sha(source)
    result = resolve_design_source(source_deck_path=source)
    assert _sha(source) == sha_before

    assert result.origin is DesignOrigin.source_theme
    assert result.style_id is None
    assert result.review_profile_id == "consulting"
    assert result.tokens.palette["accent"] == "7C3AED"
    assert result.tokens.canvas_width_in == pytest.approx(10.0)
    assert result.tokens.canvas_height_in == pytest.approx(7.5)
    assert result.metadata.brand_detected is True
    assert result.metadata.theme_slots["accent1"] == "7C3AED"
    assert result.metadata.inherited_theme_colors is True
    assert result.metadata.inherited_fonts is True
    assert result.metadata.inherited_master is True
    assert result.metadata.inherited_canvas is True
    assert result.metadata.inherited_logo is True
    # 源稿旧布局不继承：只接受骨架重建
    assert result.metadata.inherited_layouts is False
    assert result.metadata.layout_rebuilt is True
    assert result.metadata.layout_count is not None and result.metadata.layout_count >= 1
    assert "DS010" in _notice_codes(result)
    assert result.tokens.fonts["body"] == "Microsoft YaHei"


def test_source_brand_font_policy_falls_back_to_yahei_with_warning(tmp_path: Path) -> None:
    source = _branded_deck(
        tmp_path / "brand_calibri.pptx",
        accent1="7C3AED",
        fonts=("Calibri", "Calibri"),
        logo=False,
    )
    result = resolve_design_source(source_deck_path=source)
    assert result.origin is DesignOrigin.source_theme
    assert result.metadata.brand_detected is True
    assert result.metadata.inherited_theme_colors is True
    assert result.metadata.inherited_fonts is False
    assert result.tokens.fonts["body"] == "Microsoft YaHei"
    assert result.tokens.fonts["display"] == "Microsoft YaHei"
    assert result.tokens.fonts["mono"] == "Microsoft YaHei"
    assert "DS004" in _notice_codes(result)
    assert "Calibri" not in json.dumps(result.tokens.to_dict())
    assert "Calibri" in result.metadata.theme_fonts["major_latin"]


def test_office_default_source_falls_back_to_preset_with_warning(tmp_path: Path) -> None:
    # 项目自带丑稿（只读）作为真实 Office 默认无品牌主题样张
    assert UGLY_DECK.is_file()
    sha_before = _sha(UGLY_DECK)
    result = resolve_design_source(source_deck_path=UGLY_DECK)
    assert _sha(UGLY_DECK) == sha_before

    assert result.origin is DesignOrigin.preset_style
    assert result.style_id == DEFAULT_STYLE_ID
    assert result.review_profile_id == "swiss"
    assert result.metadata.brand_detected is False
    assert result.metadata.source_kind == "source_deck"
    assert result.metadata.slide_count == 4
    assert result.metadata.sha256 == sha_before
    assert result.metadata.inherited_theme_colors is False
    assert result.metadata.inherited_layouts is False
    assert result.metadata.layout_rebuilt is True
    assert "DS002" in _notice_codes(result)
    assert any(
        notice.level == "warning" and "Office" in notice.message for notice in result.notices
    )
    assert result.tokens.to_dict() == get_stylepack("swiss").tokens.to_dict()

    # 合成默认 Office 源稿同样回退
    plain = _make_deck(tmp_path / "plain.pptx", slides=1)
    plain_result = resolve_design_source(source_deck_path=plain, default_style="editorial")
    assert plain_result.origin is DesignOrigin.preset_style
    assert plain_result.style_id == "editorial"
    assert "DS002" in _notice_codes(plain_result)

    # 主题不可解析源稿：显式 warning 回退预设（不当作品牌）
    broken = _make_deck(tmp_path / "broken_theme.pptx", slides=1)
    _rewrite_theme(
        broken,
        lambda _data: (
            f'<?xml version="1.0"?><a:theme xmlns:a="{_A_NS}" name="Broken">'
            "<a:themeElements/></a:theme>"
        ).encode(),
    )
    broken_result = resolve_design_source(
        source_deck_path=broken, default_style="technical"
    )
    assert broken_result.origin is DesignOrigin.preset_style
    assert broken_result.style_id == "technical"
    assert "DS003" in _notice_codes(broken_result)
    assert broken_result.metadata.brand_detected is False


def test_template_theme_unavailable_keeps_template_and_records_warning(tmp_path: Path) -> None:
    template = _make_deck(tmp_path / "tpl_broken_theme.pptx", width_in=10.0, height_in=7.5)
    _rewrite_theme(
        template,
        lambda _data: (
            f'<?xml version="1.0"?><a:theme xmlns:a="{_A_NS}" name="Broken">'
            "<a:themeElements/></a:theme>"
        ).encode(),
    )
    result = resolve_design_source(template_path=template)
    assert result.origin is DesignOrigin.user_template
    assert result.metadata.inherited_theme_colors is False
    assert result.metadata.inherited_fonts is False
    assert result.metadata.inherited_canvas is True
    assert result.metadata.inherited_layouts is True
    assert result.metadata.layout_rebuilt is False
    assert "DS003" in _notice_codes(result)
    assert result.tokens.canvas_width_in == pytest.approx(10.0)
    assert result.tokens.palette["background"] == "F4F6FA"
    assert result.tokens.fonts["body"] == "Microsoft YaHei"

    # 默认 Office 模板仍是 user_template：继承主题色/画布/版式，字体回退微软雅黑并告警
    office_template = _make_deck(tmp_path / "tpl_office_default.pptx", width_in=10.0, height_in=7.5)
    office_result = resolve_design_source(template_path=office_template)
    assert office_result.origin is DesignOrigin.user_template
    assert office_result.style_id is None
    assert office_result.metadata.inherited_theme_colors is True
    assert office_result.metadata.inherited_fonts is False
    assert office_result.metadata.inherited_layouts is True
    assert office_result.metadata.layout_rebuilt is False
    assert "DS004" in _notice_codes(office_result)
    assert office_result.tokens.fonts["body"] == "Microsoft YaHei"
    assert office_result.tokens.palette["background"] == "FFFFFF"


def test_empty_source_deck_falls_back_with_warning(tmp_path: Path) -> None:
    # 0 页但主题是品牌主题：仍按空稿处理，回退预设并记录 DS011
    empty_branded = _branded_deck(
        tmp_path / "empty_branded.pptx", accent1="7C3AED", slides=0, logo=False
    )
    result = resolve_design_source(
        source_deck_path=empty_branded, default_style="editorial"
    )
    assert result.origin is DesignOrigin.preset_style
    assert result.style_id == "editorial"
    assert result.metadata.slide_count == 0
    assert result.metadata.brand_detected is True
    assert result.metadata.inherited_theme_colors is False
    assert result.metadata.inherited_layouts is False
    assert result.metadata.layout_rebuilt is True
    assert "DS011" in _notice_codes(result)
    assert result.tokens.to_dict() == get_stylepack("editorial").tokens.to_dict()

    empty_plain = _make_deck(tmp_path / "empty_plain.pptx", slides=0)
    plain_result = resolve_design_source(source_deck_path=empty_plain)
    assert plain_result.origin is DesignOrigin.preset_style
    assert plain_result.style_id == DEFAULT_STYLE_ID
    assert "DS011" in _notice_codes(plain_result)


# ---------------------------------------------------------------------------
# 错误语义与只读
# ---------------------------------------------------------------------------


def test_missing_non_pptx_corrupt_encrypted_errors(tmp_path: Path) -> None:
    valid = _branded_deck(tmp_path / "valid.pptx", logo=False)
    template_sha = _sha(valid)

    cases: list[tuple[dict[str, Any], str]] = []

    cases.append(({"template_path": tmp_path / "missing-template.pptx"}, "template_missing"))
    wrong_suffix = tmp_path / "template.docx"
    wrong_suffix.write_text("content", encoding="utf-8")
    cases.append(({"template_path": wrong_suffix}, "template_invalid_type"))
    cases.append(({"source_deck_path": tmp_path / "missing-source.pptx"}, "source_missing"))
    wrong_source_suffix = tmp_path / "source.doc"
    wrong_source_suffix.write_text("content", encoding="utf-8")
    cases.append(({"source_deck_path": wrong_source_suffix}, "source_invalid_type"))

    directory = tmp_path / "dir.pptx"
    directory.mkdir()
    cases.append(({"template_path": directory}, "template_not_file"))

    text_file = tmp_path / "fake.pptx"
    text_file.write_text("not a presentation", encoding="utf-8")
    cases.append(({"template_path": text_file}, "template_corrupt"))
    cases.append(({"source_deck_path": text_file}, "source_corrupt"))

    zip_not_deck = tmp_path / "zip_not_deck.pptx"
    with zipfile.ZipFile(zip_not_deck, "w") as archive:
        archive.writestr("hello.txt", "not a pptx")
    cases.append(({"template_path": zip_not_deck}, "template_corrupt"))
    cases.append(({"source_deck_path": zip_not_deck}, "source_corrupt"))

    encrypted = tmp_path / "encrypted.pptx"
    encrypted.write_bytes(b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1" + b"\x00" * 128)
    cases.append(({"template_path": encrypted}, "template_encrypted"))
    cases.append(({"source_deck_path": encrypted}, "source_encrypted"))

    empty_file = tmp_path / "empty.pptx"
    empty_file.write_bytes(b"")
    cases.append(({"template_path": empty_file}, "template_corrupt"))

    for kwargs, expected_code in cases:
        with pytest.raises(DesignInputError) as exc_info:
            resolve_design_source(**kwargs)
        error = exc_info.value
        assert error.code == expected_code
        assert isinstance(error, ValueError)
        text = str(error)
        assert str(tmp_path) not in text
        assert "/home/" not in text
        assert "10053917" not in text
        assert "not a presentation" not in text

    with pytest.raises(DesignInputError) as exc_info:
        resolve_design_source(
            template_path=tmp_path / "missing.pptx",
            source_deck_path=tmp_path / "missing-source.pptx",
        )
    assert exc_info.value.code == "template_missing"
    assert _sha(valid) == template_sha


def test_unknown_style_and_unknown_source_fallbacks_are_explicit(tmp_path: Path) -> None:
    template = _branded_deck(tmp_path / "valid.pptx", logo=False)
    with pytest.raises(StylePackNotFoundError) as exc_info:
        resolve_design_source(template_path=template, style_id="does-not-exist")
    assert isinstance(exc_info.value, DesignValidationError)
    assert isinstance(exc_info.value, ValueError)
    assert "/home/" not in str(exc_info.value)

    with pytest.raises(StylePackNotFoundError):
        resolve_design_source(default_style="does-not-exist")
    with pytest.raises(StylePackNotFoundError):
        resolve_design_source(style_id="")

    # 源稿缺失且无任何可用来源 → 回退内置预设并显式记录 DS001
    result = resolve_design_source()
    assert result.origin is DesignOrigin.preset_style
    assert result.metadata.source_kind == "none"
    assert "DS001" in _notice_codes(result)


def test_template_and_source_inputs_are_read_only(tmp_path: Path) -> None:
    template = _branded_deck(tmp_path / "template.pptx", accent1="0F766E", logo=True)
    source = _branded_deck(tmp_path / "source.pptx", accent1="7C3AED", logo=True)
    template_sha = _sha(template)
    source_sha = _sha(source)
    for kwargs in (
        {"template_path": template},
        {"template_path": template, "source_deck_path": source, "style_id": "editorial"},
        {"source_deck_path": source},
        {"source_deck_path": source, "style_id": "technical"},
        {"source_deck_path": source, "default_style": "editorial"},
    ):
        resolve_design_source(**kwargs)
    assert _sha(template) == template_sha
    assert _sha(source) == source_sha


# ---------------------------------------------------------------------------
# provenance / 脱敏 / 确定性 / roundtrip
# ---------------------------------------------------------------------------


def test_serialization_redacts_paths_usernames_and_secrets(tmp_path: Path) -> None:
    template = _make_deck(tmp_path / "tpl_private.pptx", title="脱敏测试")
    _customize_theme(
        template,
        accent1="0F766E",
        theme_name="Brand /home/10053917/secret-user sk-abcdefghijklmnopqrstuvwx",
    )
    source = resolve_design_source(template_path=template)
    payload = source.to_dict()
    dumped = json.dumps(payload, ensure_ascii=False)
    assert str(tmp_path) not in dumped
    assert "/home/" not in dumped
    assert "10053917" not in dumped
    assert "sk-abcdefghijklmnopqrstuvwx" not in dumped
    assert "<redacted-path>" in dumped

    # 构造含敏感信息的对象：构造与序列化都必须脱敏
    metadata = SourceMetadata(
        source_kind="none",
        theme_name="Theme /home/alice/private api_key=abcdef123456",
        layout_names=["Layout /home/alice/a.pptx"],
        theme_fonts={"major_latin": "Font ghp_1234567890abcdefghij"},
    )
    meta_dump = json.dumps(metadata.to_dict(), ensure_ascii=False)
    assert "/home/" not in meta_dump
    assert "alice" not in meta_dump
    assert "abcdef123456" not in meta_dump
    assert "ghp_1234567890abcdefghij" not in meta_dump
    assert "<redacted-path>" in meta_dump
    assert "<redacted-secret>" in meta_dump

    notice = SourceNotice(
        code="DS099",
        message="见 /home/bob/private 与 token=abcdef123456",
        level="warning",
        detail="Bearer abcdefghijklmnopqrstuvwxyz",
    )
    notice_dump = json.dumps(notice.to_dict(), ensure_ascii=False)
    assert "/home/" not in notice_dump
    assert "bob" not in notice_dump
    assert "abcdef123456" not in notice_dump
    assert "Bearer <redacted-secret>" in notice_dump

    source2 = DesignSource(
        origin=DesignOrigin.preset_style,
        tokens=get_stylepack("swiss").tokens,
        metadata=metadata,
        style_id="swiss",
        style_version="1.0.0",
        review_profile_id="swiss",
        notices=[notice],
    )
    source2_dump = json.dumps(source2.to_dict(), ensure_ascii=False)
    assert "/home/" not in source2_dump
    assert "alice" not in source2_dump
    assert "bob" not in source2_dump
    assert "abcdef123456" not in source2_dump


def test_source_metadata_and_design_source_roundtrip_and_determinism(tmp_path: Path) -> None:
    template = _branded_deck(tmp_path / "template.pptx", accent1="0F766E", logo=True)
    source = _branded_deck(tmp_path / "source.pptx", accent1="7C3AED", logo=True)

    scenarios = [
        {"template_path": template},
        {"template_path": template, "source_deck_path": source, "style_id": "editorial"},
        {"style_id": "technical"},
        {"source_deck_path": source},
        {"source_deck_path": source, "style_id": "editorial"},
        {"default_style": "editorial"},
        {},
    ]
    for kwargs in scenarios:
        first = resolve_design_source(**kwargs)
        second = resolve_design_source(**kwargs)
        assert first == second
        assert first.to_dict() == second.to_dict()
        assert first.schema_version == DESIGN_SOURCE_SCHEMA_VERSION == 1
        assert first.metadata.schema_version == SOURCE_METADATA_SCHEMA_VERSION == 1
        assert first.tokens.schema_version == DESIGN_TOKENS_SCHEMA_VERSION == 1
        assert json.dumps(first.to_dict(), ensure_ascii=False, sort_keys=True) == json.dumps(
            second.to_dict(), ensure_ascii=False, sort_keys=True
        )
        _assert_roundtrip(first)
        dumped = json.dumps(first.to_dict(), ensure_ascii=False)
        assert str(tmp_path) not in dumped
        assert "/home/" not in dumped
        assert "sha256" in first.to_dict()["metadata"]
        assert "notices" in first.to_dict() and isinstance(first.to_dict()["notices"], list)
        # 不包含时间戳类易变字段
        for forbidden in ("timestamp", "created_at", "absolute_path", "file_path"):
            assert forbidden not in dumped


def test_design_source_validation_contract() -> None:
    pack = get_stylepack("swiss")
    valid = DesignSource(
        origin=DesignOrigin.preset_style,
        tokens=pack.tokens,
        metadata=SourceMetadata(source_kind="none"),
        style_id="swiss",
        style_version="1.0.0",
        review_profile_id="swiss",
    )
    assert valid.schema_version == 1
    assert valid.warnings == []
    assert valid.fallback_codes == []

    with pytest.raises(DesignValidationError):
        DesignSource(
            origin="unknown-origin",  # type: ignore[arg-type]
            tokens=pack.tokens,
            metadata=SourceMetadata(),
            style_id="swiss",
            style_version="1.0.0",
            review_profile_id="swiss",
        )
    with pytest.raises(DesignValidationError):
        DesignSource(
            origin=DesignOrigin.preset_style,
            tokens=pack.tokens,
            metadata=SourceMetadata(),
            style_id="swiss",
            style_version="1.0.0",
            review_profile_id="unknown-profile",
        )
    with pytest.raises(DesignValidationError):
        DesignSource(
            origin=DesignOrigin.user_template,
            tokens=pack.tokens,
            metadata=SourceMetadata(source_kind="user_template"),
            style_id="swiss",
            style_version="1.0.0",
            review_profile_id="swiss",
        )
    with pytest.raises(DesignValidationError):
        SourceMetadata(source_kind="weird")
    with pytest.raises(DesignValidationError):
        TemplateTokens.from_dict({**pack.tokens.to_dict(), "unknown": 1})
    with pytest.raises(DesignValidationError):
        unpack_unknown = valid.to_dict()
        unpack_unknown["origin"] = "bad"
        DesignSource.from_dict(unpack_unknown)


# ---------------------------------------------------------------------------
# review profile 映射与既有契约兼容
# ---------------------------------------------------------------------------


def test_design_source_to_review_profile_mapping(tmp_path: Path) -> None:
    for style_id in list_stylepacks():
        source = resolve_design_source(style_id=style_id)
        assert design_source_review_profile_id(source) == style_id
        profile = design_source_to_review_profile(source)
        assert isinstance(profile, DesignProfile)
        assert profile.profile_id == style_id
        validate_profile(profile)
        resolved_source, resolved_profile = resolve_design_source_to_review_profile(
            style_id=style_id
        )
        assert resolved_source.to_dict() == source.to_dict()
        assert resolved_profile.profile_id == style_id

    template = _branded_deck(tmp_path / "template.pptx", logo=False)
    source_deck = _branded_deck(tmp_path / "source.pptx", logo=False)
    for kwargs in (
        {"template_path": template},
        {"source_deck_path": source_deck},
    ):
        source = resolve_design_source(**kwargs)
        assert source.review_profile_id == "consulting"
        assert design_source_to_review_profile(source).profile_id == "consulting"

    auto_source = resolve_design_source()
    assert auto_source.review_profile_id == "swiss"
    assert design_source_to_review_profile(auto_source).profile_id == "swiss"
    preset_source = resolve_design_source(default_style="editorial")
    assert design_source_to_review_profile(preset_source).profile_id == "editorial"

    with pytest.raises(DesignValidationError):
        design_source_to_review_profile("not-a-source")  # type: ignore[arg-type]


def test_review_deck_contract_unchanged_with_resolved_profile(tmp_path: Path) -> None:
    deck = _branded_deck(
        tmp_path / "review_deck.pptx",
        accent1="7C3AED",
        slides=1,
        logo=False,
        title="留存增长来自续费",
    )
    source = resolve_design_source(source_deck_path=deck)
    profile = design_source_to_review_profile(source)
    assert profile.profile_id == "consulting"
    review = review_deck(deck, profile=profile)
    assert review.profile_id == profile.profile_id
    assert review.profile_version == profile.version
    assert review.schema_version == 1
    assert review.to_dict()["schema_version"] == 1
    assert "appendix" not in review.to_dict()
    report_path = tmp_path / "design-review.json"
    write_review_json(review, report_path)
    loaded = load_review_json(report_path)
    assert loaded.to_dict() == review.to_dict()
    assert str(tmp_path) not in report_path.read_text(encoding="utf-8")

    # 显式风格映射同样可直接用于 review_deck（profile 契约兼容）
    style_source = resolve_design_source(style_id="swiss")
    style_review = review_deck(deck, profile=design_source_to_review_profile(style_source))
    assert style_review.profile_id == "swiss"
    assert style_review.to_dict()["schema_version"] == 1
