"""GEN-004 模板/品牌解析与安全继承。

只读解析用户 PPTX 模板：优先级为用户模板 > PPTForge 安全默认主题。
从模板提取主题色/字体策略/画布尺寸/母版版式：

- 模板文件本身必须通过扩展名、大小、zip 包安全与 OOXML 包预检；缺失/损坏/
  超大/非 PPTX/不安全输入显式报错（CLI rc=2），不修改模板文件；
- 调色板对比度不足或不可解析时按既有安全规则回退默认色板并记录 RD001；
- 字体仅在微软雅黑体系（静态门允许的别名）内应用模板优先级，否则回退
  默认 Microsoft YaHei 并记录 RD001；latin/ea/cs 始终同设；
- 母版/版式可安全继承时以模板为基底（strip 原 slides 后按页型匹配版式，
  保留母版/版式装饰与主题/画布），保留页型匹配回退 RD006 记录；无可用
  版式时显式回退默认基底并保留模板主题与画布，不冒充已继承版式。

边界：模板母版/版式中的装饰形状与静态文本按原样继承，引擎不会重排或
重着色它们；模板占位符几何不绑定语义内容（语义坐标由确定性骨架计算）。
模板含外部关系、宏/ActiveX 活动内容、非法 zip 成员、DTD/ENTITY 或超限
压缩包均视为不安全输入拒绝。
"""

from __future__ import annotations

import hashlib
import math
import os
import re
import stat
import zipfile
from dataclasses import dataclass, replace
from pathlib import Path
from typing import Any

from pptx import Presentation
from pptx.presentation import Presentation as PptxPresentation

from pptforge.engine.ooxml_fix import fix_chart_axis_ids
from pptforge.engine.renderer import Renderer
from pptforge.engine.theme_xml import apply_theme_xml
from pptforge.gates.ooxml import MAX_XML_BYTES, validate_pptx_package
from pptforge.models import Deck
from pptforge.refine.ooxml import LayoutInfo, get_layout, strip_slides
from pptforge.refine.optimize import theme_from_profile
from pptforge.refine.template import (
    FallbackNote,
    TemplateProfile,
    load_template_profile,
    match_layout,
)
from pptforge.theme import (
    DEFAULT_THEME,
    FONT_FAMILY,
    Palette,
    Theme,
    is_font_family_allowed,
)

MAX_TEMPLATE_FILE_BYTES = 100 * 1024 * 1024
MIN_SLIDE_SIZE_IN = 1.0
MAX_SLIDE_SIZE_IN = 100.0
_ROLE_ORDER = ("cover", "section", "content", "summary")
_EMU_PER_INCH = 914400
_MIN_CONTRAST = 4.5
_EXTERNAL_REL_RE = re.compile(rb'TargetMode\s*=\s*["\']External["\']', re.IGNORECASE)


@dataclass(frozen=True)
class RoleLayout:
    """一个页型在模板中的版式匹配结果（无匹配时为显式回退）。"""

    role: str
    layout: LayoutInfo | None
    matched_by: str
    reason: str
    fallback_code: str | None = None

    def to_report(self) -> dict[str, Any]:
        return {
            "layout": self.layout.name if self.layout is not None else None,
            "matched_by": self.matched_by,
            "reason": self.reason,
            "fallback_code": self.fallback_code,
        }


@dataclass(frozen=True)
class TemplateInfo:
    """严格校验后的模板画像（只读）。"""

    report_path: str
    file_path: Path
    sha256: str
    width_in: float
    height_in: float
    profile: TemplateProfile
    role_layouts: dict[str, RoleLayout]


@dataclass(frozen=True)
class ResolvedDeliveryTheme:
    """模板主题解析结果与回退记录。"""

    theme: Theme
    palette_source: str  # "template" | "default"
    font_source: str  # "template" | "default"
    font_family: str
    palette_tokens: dict[str, str]
    fallbacks: list[dict[str, str]]


def _sha256_file(path: Path) -> str:
    digest = hashlib.sha256()
    with path.open("rb") as handle:
        for chunk in iter(lambda: handle.read(1024 * 1024), b""):
            digest.update(chunk)
    return digest.hexdigest()


def _note(code: str, message: str, detail: str = "") -> dict[str, str]:
    return {"code": code, "message": message, "detail": detail}


def _validate_template_file(path: Path) -> None:
    if not os.path.lexists(path):
        raise FileNotFoundError(f"模板 PPTX 不存在：{path}")
    mode = os.lstat(path).st_mode
    if stat.S_ISLNK(mode):
        raise ValueError(f"模板不能是符号链接（不安全输入）：{path}")
    if not stat.S_ISREG(mode):
        raise ValueError(f"模板不是常规文件：{path}")
    if path.suffix.lower() != ".pptx":
        raise ValueError(f"模板不是 PPTX 文件（需要 .pptx）：{path}")
    size = os.stat(path).st_size
    if size == 0:
        raise ValueError(f"模板文件为空：{path}")
    if size > MAX_TEMPLATE_FILE_BYTES:
        raise ValueError(
            f"模板文件超过大小上限 {MAX_TEMPLATE_FILE_BYTES} 字节（{size}）：{path}"
        )


def _read_zip_member_bounded(
    zf: zipfile.ZipFile, info: zipfile.ZipInfo, limit: int
) -> bytes | None:
    chunks: list[bytes] = []
    total = 0
    with zf.open(info, "r") as handle:
        while True:
            chunk = handle.read(65536)
            if not chunk:
                break
            total += len(chunk)
            if total > limit:
                return None
            chunks.append(chunk)
    return b"".join(chunks)


def _validate_template_package(path: Path) -> None:
    try:
        with zipfile.ZipFile(path) as zf:
            names = set(zf.namelist())
            if "ppt/presentation.xml" not in names or "[Content_Types].xml" not in names:
                raise ValueError(
                    f"模板不是有效 PPTX（缺少 presentation.xml/[Content_Types].xml）：{path}"
                )
            for info in zf.infolist():
                lower = info.filename.lower()
                if "vbaproject" in lower or "activex/" in lower:
                    raise ValueError(
                        f"模板包含宏/ActiveX 活动内容，视为不安全输入：{path}"
                    )
                if lower.endswith(".rels"):
                    data = _read_zip_member_bounded(zf, info, MAX_XML_BYTES)
                    if data is not None and _EXTERNAL_REL_RE.search(data):
                        raise ValueError(
                            f"模板包含外部关系（{info.filename}），视为不安全输入：{path}"
                        )
    except zipfile.BadZipFile as exc:
        raise ValueError(f"模板不是有效 PPTX（zip 损坏）：{path}：{exc}") from exc
    except (OSError, RuntimeError) as exc:
        raise ValueError(f"无法读取模板文件：{path}：{exc}") from exc
    report = validate_pptx_package(path, require_slides=False)
    if not report.ok:
        raise ValueError(
            f"模板文件损坏或包结构不安全（{path}）：" + "；".join(report.issues[:5])
        )


def _validate_canvas(prs: PptxPresentation, path: Path) -> tuple[float, float]:
    width_emu = prs.slide_width
    height_emu = prs.slide_height
    if width_emu is None or height_emu is None:
        raise ValueError(f"模板缺少画布尺寸：{path}")
    width_in = float(width_emu) / _EMU_PER_INCH
    height_in = float(height_emu) / _EMU_PER_INCH
    if not math.isfinite(width_in) or not math.isfinite(height_in):
        raise ValueError(f"模板画布尺寸非法：{path}")
    for label, value in (("宽", width_in), ("高", height_in)):
        if value < MIN_SLIDE_SIZE_IN or value > MAX_SLIDE_SIZE_IN:
            raise ValueError(
                f"模板画布{label}度 {value:.3f}in 超出安全范围 "
                f"[{MIN_SLIDE_SIZE_IN}, {MAX_SLIDE_SIZE_IN}]：{path}"
            )
    return width_in, height_in


def _pick_blank_layout(layouts: list[LayoutInfo]) -> LayoutInfo | None:
    for layout in layouts:
        name = layout.name.casefold()
        if "blank" in name or "空白" in name:
            return layout
    for layout in layouts:
        if not layout.placeholders:
            return layout
    return layouts[0] if layouts else None


def _resolve_role_layouts(profile: TemplateProfile) -> dict[str, RoleLayout]:
    layouts = profile.layouts
    blank = _pick_blank_layout(layouts)
    resolved: dict[str, RoleLayout] = {}
    for role in _ROLE_ORDER:
        match = match_layout(profile, role_hint=role)
        if match.layout is not None:
            resolved[role] = RoleLayout(
                role=role,
                layout=match.layout,
                matched_by=match.matched_by,
                reason=match.reason,
            )
            continue
        if blank is not None:
            resolved[role] = RoleLayout(
                role=role,
                layout=blank,
                matched_by="fallback",
                reason=f"{match.reason}；回退模板空白/首个版式 {blank.name!r}",
                fallback_code="RD006",
            )
        else:
            resolved[role] = RoleLayout(
                role=role,
                layout=None,
                matched_by="fallback",
                reason=match.reason,
                fallback_code="RD006",
            )
    return resolved


def load_delivery_template(template: str | Path) -> TemplateInfo:
    """严格校验并解析用户模板；只读，绝不修改模板文件。"""
    raw_path = Path(template)
    _validate_template_file(raw_path)
    _validate_template_package(raw_path)
    try:
        prs = Presentation(str(raw_path))
    except Exception as exc:
        raise ValueError(f"无法打开模板 PPTX（{raw_path}）：{exc}") from exc
    width_in, height_in = _validate_canvas(prs, raw_path)
    try:
        profile = load_template_profile(raw_path, template=raw_path)
    except Exception as exc:
        raise ValueError(f"无法解析模板配置（{raw_path}）：{exc}") from exc
    if profile.origin != "template":
        raise ValueError(f"模板不可用（无法作为模板加载）：{raw_path}")
    sha256 = profile.sha256 or _sha256_file(raw_path)
    return TemplateInfo(
        report_path=str(template),
        file_path=raw_path.resolve(),
        sha256=sha256,
        width_in=width_in,
        height_in=height_in,
        profile=profile,
        role_layouts=_resolve_role_layouts(profile),
    )


def _luminance(color: str) -> float:
    channels: list[float] = []
    for start in (0, 2, 4):
        raw = int(color[start : start + 2], 16) / 255.0
        channels.append(
            raw / 12.92 if raw <= 0.03928 else ((raw + 0.055) / 1.055) ** 2.4
        )
    return 0.2126 * channels[0] + 0.7152 * channels[1] + 0.0722 * channels[2]


def _contrast_ratio(first: str, second: str) -> float:
    lum_a = _luminance(first)
    lum_b = _luminance(second)
    lighter, darker = max(lum_a, lum_b), min(lum_a, lum_b)
    return (lighter + 0.05) / (darker + 0.05)


def _candidate_palette(colors: dict[str, str]) -> Palette:
    base = DEFAULT_THEME.palette

    def pick(key: str, fallback: str) -> str:
        value = colors.get(key)
        if (
            isinstance(value, str)
            and len(value) == 6
            and all(ch in "0123456789abcdefABCDEF" for ch in value)
        ):
            return value.upper()
        return fallback

    return Palette(
        dark=pick("dk1", base.dark),
        panel=pick("dk2", base.panel),
        blue=pick("accent1", base.blue),
        cyan=pick("accent2", base.cyan),
        bg=pick("lt2", base.bg),
        white=pick("lt1", base.white),
        amber=pick("accent3", base.amber),
        red=pick("accent4", base.red),
        tint=pick("accent5", base.tint),
        tint_alt=pick("accent6", base.tint_alt),
        ink=base.ink,
        mute=base.mute,
    )


def _palette_passes_contrast(palette: Palette) -> bool:
    text_pairs = (
        (palette.bg, palette.dark),
        (palette.bg, palette.mute),
        (palette.bg, palette.blue),
        (palette.bg, palette.red),
        (palette.bg, palette.ink),
        (palette.dark, palette.white),
        (palette.dark, palette.cyan),
        (palette.tint, palette.dark),
        (palette.tint_alt, palette.dark),
        (palette.panel, palette.white),
        (palette.panel, palette.cyan),
    )
    return all(
        _contrast_ratio(first, second) >= _MIN_CONTRAST
        for first, second in text_pairs
    )


def _palette_tokens(palette: Palette) -> dict[str, str]:
    return {
        "dark": palette.dark.upper(),
        "panel": palette.panel.upper(),
        "blue": palette.blue.upper(),
        "cyan": palette.cyan.upper(),
        "bg": palette.bg.upper(),
        "white": palette.white.upper(),
        "ink": palette.ink.upper(),
        "mute": palette.mute.upper(),
        "red": palette.red.upper(),
        "amber": palette.amber.upper(),
        "tint": palette.tint.upper(),
        "tint_alt": palette.tint_alt.upper(),
    }


def _resolve_font(profile: TemplateProfile) -> tuple[str, str, list[dict[str, str]]]:
    theme = profile.theme
    if theme.source != "template":
        return "default", FONT_FAMILY, []
    raw_fonts: list[str] = []
    for value in (
        theme.major_ea,
        theme.minor_ea,
        theme.major_latin,
        theme.minor_latin,
        theme.major_cs,
        theme.minor_cs,
    ):
        if value and value.strip():
            cleaned = " ".join(value.split())
            if cleaned not in raw_fonts:
                raw_fonts.append(cleaned)
    chosen = next(
        (name for name in raw_fonts if is_font_family_allowed(name)), None
    )
    if chosen is not None:
        return "template", chosen, []
    if raw_fonts:
        note = _note(
            "RD001",
            "模板字体不在微软雅黑体系内（静态门约束），回退默认字体 Microsoft YaHei",
            "font_family_fallback:" + ",".join(raw_fonts[:4]),
        )
        return "default", FONT_FAMILY, [note]
    return "default", FONT_FAMILY, []


def resolve_template_theme(info: TemplateInfo) -> ResolvedDeliveryTheme:
    """解析模板主题 token：配色/字体按安全规则回退并显式记录。"""
    profile = info.profile
    base_theme = theme_from_profile(profile, info.width_in, info.height_in)
    fallbacks: list[dict[str, str]] = []
    for fallback in profile.fallbacks:
        if fallback.code == "RD006":
            continue
        fallbacks.append(fallback.to_dict())

    if profile.theme.source == "template":
        candidate = _candidate_palette(profile.theme.colors)
        if _palette_passes_contrast(candidate):
            palette_source = "template"
        else:
            palette_source = "default"
            fallbacks.append(
                _note(
                    "RD001",
                    "模板调色板对比度不足或不可读，回退到 PPTForge 默认安全色板",
                    "palette_contrast_fallback",
                )
            )
    else:
        palette_source = "default"
        if not any(note["code"] == "RD001" for note in fallbacks):
            detail = profile.theme.fallback_reason or "theme_unavailable"
            fallbacks.append(
                FallbackNote(
                    code="RD001",
                    message="模板主题不可解析，回退到 PPTForge 默认主题 token",
                    detail=detail,
                ).to_dict()
            )

    font_source, font_family, font_fallbacks = _resolve_font(profile)
    fallbacks.extend(font_fallbacks)
    theme = replace(base_theme, font_family=font_family)
    return ResolvedDeliveryTheme(
        theme=theme,
        palette_source=palette_source,
        font_source=font_source,
        font_family=font_family,
        palette_tokens=_palette_tokens(theme.palette),
        fallbacks=fallbacks,
    )


def _remove_placeholders(slide: Any) -> None:
    for shape in list(slide.shapes):
        if getattr(shape, "is_placeholder", False):
            element = shape._element
            element.getparent().remove(element)


def _load_default_theme_blob() -> bytes:
    prs = Presentation()
    for master in prs.slide_masters:
        for rel in master.part.rels.values():
            if rel.is_external or not rel.reltype.endswith("/theme"):
                continue
            return bytes(rel.target_part.blob)
    raise ValueError("PPTForge 默认主题模板不可用")


def _reset_unusable_theme_parts(prs: PptxPresentation) -> None:
    """模板主题 XML 不可解析时用默认主题部件重建，避免输出残缺主题。"""
    default_blob = _load_default_theme_blob()
    seen: set[int] = set()
    for master in prs.slide_masters:
        for rel in master.part.rels.values():
            if rel.is_external or not rel.reltype.endswith("/theme"):
                continue
            part = rel.target_part
            if id(part) in seen:
                continue
            seen.add(id(part))
            part._blob = default_blob


def _role_fallback_notes(role_layouts: dict[str, RoleLayout]) -> list[dict[str, str]]:
    notes: list[dict[str, str]] = []
    for role in _ROLE_ORDER:
        entry = role_layouts[role]
        if entry.fallback_code is None:
            continue
        if entry.layout is not None:
            message = (
                f"页型 {role} 无匹配模板版式，回退模板空白/首个版式 {entry.layout.name!r}"
            )
        else:
            message = f"页型 {role} 无可用模板版式"
        notes.append(_note(entry.fallback_code, message, entry.reason))
    return notes


def render_template_deck(
    deck: Deck,
    info: TemplateInfo,
    theme: Theme,
    output: str | Path,
) -> dict[str, Any]:
    """按模板基底渲染 Deck，返回版式继承元数据（含显式回退）。"""
    problems = deck.validate()
    if problems:
        raise ValueError("Deck 校验失败：" + "；".join(problems))
    out_path = Path(output)
    layout_fallbacks = _role_fallback_notes(info.role_layouts)
    prs: PptxPresentation | None = None
    layouts_for_roles: dict[str, Any] = {}

    if any(entry.layout is not None for entry in info.role_layouts.values()):
        try:
            prs = Presentation(str(info.file_path))
        except Exception as exc:
            layout_fallbacks.append(
                _note(
                    "RD006",
                    "模板基底无法打开，回退 PPTForge 默认基底版式（保留模板主题与画布）",
                    str(exc),
                )
            )
            prs = None
        else:
            if len(prs.slide_masters) == 0:
                layout_fallbacks.append(
                    _note(
                        "RD006",
                        "模板缺少母版/版式，回退 PPTForge 默认基底版式（保留模板主题与画布）",
                        "masters=0",
                    )
                )
                prs = None
            else:
                try:
                    for role in _ROLE_ORDER:
                        role_layout = info.role_layouts[role].layout
                        if role_layout is not None:
                            layouts_for_roles[role] = get_layout(prs, role_layout)
                except (KeyError, IndexError, ValueError) as exc:
                    layout_fallbacks.append(
                        _note(
                            "RD006",
                            "模板版式无法安全解析，回退 PPTForge 默认基底版式"
                            "（保留模板主题与画布）",
                            str(exc),
                        )
                    )
                    prs = None
                    layouts_for_roles = {}

    inherited = False
    if prs is not None:
        if any(page.role not in layouts_for_roles for page in deck.pages):
            layout_fallbacks.append(
                _note(
                    "RD006",
                    "模板缺少部分页型可用版式，回退 PPTForge 默认基底版式（保留模板主题与画布）",
                    "missing_role_layouts",
                )
            )
            prs = None
        else:
            strip_slides(prs)
            renderer = Renderer(theme, use_slide_background=True)
            for page in deck.pages:
                slide = renderer.append_page(prs, layouts_for_roles[page.role], page)
                _remove_placeholders(slide)
            if info.profile.theme.source != "template":
                _reset_unusable_theme_parts(prs)
            apply_theme_xml(prs, theme)
            fix_chart_axis_ids(prs)
            prs.save(str(out_path))
            inherited = True

    if not inherited:
        Renderer(theme).save(deck, out_path)
        if not layout_fallbacks:
            layout_fallbacks.append(
                _note(
                    "RD006",
                    "模板版式未继承，使用 PPTForge 默认基底版式（保留模板主题与画布）",
                    "layout_inheritance_fallback",
                )
            )
        roles_meta = {
            role: {
                "layout": None,
                "matched_by": "fallback",
                "reason": "模板版式未继承，使用 PPTForge 默认版式",
                "fallback_code": "RD006",
            }
            for role in _ROLE_ORDER
        }
    else:
        roles_meta = {
            role: info.role_layouts[role].to_report() for role in _ROLE_ORDER
        }

    return {
        "inherited": inherited,
        "master_count": info.profile.master_count,
        "layout_count": len(info.profile.layouts),
        "roles": roles_meta,
        "fallbacks": layout_fallbacks,
    }


def _dedupe_notes(notes: list[dict[str, str]]) -> list[dict[str, str]]:
    seen: set[tuple[str, str, str]] = set()
    result: list[dict[str, str]] = []
    for note in notes:
        normalized = {
            "code": str(note.get("code", "")),
            "message": str(note.get("message", "")),
            "detail": str(note.get("detail", "")),
        }
        key = (normalized["code"], normalized["message"], normalized["detail"])
        if key in seen:
            continue
        seen.add(key)
        result.append(normalized)
    return result


def template_report_payload(
    info: TemplateInfo,
    resolved: ResolvedDeliveryTheme,
    layout_meta: dict[str, Any],
) -> dict[str, Any]:
    """构造交付报告的增量 ``template`` 字段（向后兼容，仅模板路径写入）。"""
    theme_fallbacks = _dedupe_notes(resolved.fallbacks)
    layout_fallbacks = _dedupe_notes(layout_meta.get("fallbacks", []))
    return {
        "path": info.report_path,
        "sha256": info.sha256,
        "origin": "template",
        "canvas": {
            "width_in": round(info.width_in, 3),
            "height_in": round(info.height_in, 3),
            "aspect": info.profile.aspect,
        },
        "theme": {
            "source": info.profile.theme.source,
            "palette_source": resolved.palette_source,
            "font_source": resolved.font_source,
            "font_family": resolved.font_family,
            "palette": dict(resolved.palette_tokens),
            "fallbacks": theme_fallbacks,
        },
        "layout": {
            "inherited": bool(layout_meta.get("inherited", False)),
            "master_count": int(layout_meta.get("master_count", 0)),
            "layout_count": int(layout_meta.get("layout_count", 0)),
            "roles": {
                role: dict(entry)
                for role, entry in layout_meta.get("roles", {}).items()
            },
            "fallbacks": layout_fallbacks,
        },
        "fallbacks": _dedupe_notes([*theme_fallbacks, *layout_fallbacks]),
    }
