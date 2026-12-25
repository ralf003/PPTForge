"""Refine 模板/主题 profile 抽取与版式匹配（RF-004）。

优先级：用户显式模板 > 源 PPTX（继承其 theme/master/layout）> PPTForge 默认主题兜底。
只读：不修改源/模板文件；只解析包内 theme XML 与 master/layout/placeholder 能力。
版式匹配：名称精确匹配 → 角色启发式 → 占位符类型匹配 → 显式回退（不硬套，记录原因）。
不做静默换主题：任何兜底都写入 ``TemplateProfile.fallbacks``（RD001 主题回退 / RD006 版式回退）。
"""

from __future__ import annotations

import hashlib
import xml.etree.ElementTree as ET
from dataclasses import asdict, dataclass, field
from pathlib import Path
from typing import Any

from pptx import Presentation
from pptx.presentation import Presentation as PptxPresentation

from pptforge.refine.ooxml import LayoutInfo, list_layouts
from pptforge.theme import DEFAULT_THEME, FONT_FAMILY

_A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"
_EMU_PER_INCH = 914400
_THEME_REL_SUFFIX = "/theme"

_ROLE_KEYWORDS: dict[str, tuple[str, ...]] = {
    "cover": ("title slide", "cover", "封面"),
    "section": ("section", "divider", "分隔", "章节", "目录"),
    "content": ("title and content", "content", "正文", "内容"),
    "summary": ("summary", "conclusion", "结论", "总结", "title and content", "content"),
}


@dataclass
class FallbackNote:
    """一次显式回退记录：RD001（主题/模板回退）或 RD006（版式匹配回退）。"""

    code: str
    message: str
    detail: str = ""

    def to_dict(self) -> dict[str, str]:
        return asdict(self)


@dataclass
class ThemeProfile:
    """主题配色与字体 token（来源：template / source / default）。"""

    source: str
    theme_part: str | None = None
    colors: dict[str, str] = field(default_factory=dict)
    major_latin: str | None = None
    major_ea: str | None = None
    major_cs: str | None = None
    minor_latin: str | None = None
    minor_ea: str | None = None
    minor_cs: str | None = None
    fallback_reason: str | None = None

    def to_dict(self) -> dict[str, Any]:
        return asdict(self)


@dataclass
class TemplateProfile:
    """Refine 模板/主题/版式能力画像。"""

    origin: str  # "template" | "source" | "default"
    path: str | None
    sha256: str | None
    slide_width_in: float | None
    slide_height_in: float | None
    aspect: str  # "16:9" | "16:10" | "4:3" | "custom"
    master_count: int
    layouts: list[LayoutInfo] = field(default_factory=list)
    theme: ThemeProfile = field(
        default_factory=lambda: _default_theme_profile("uninitialized")
    )
    fallbacks: list[FallbackNote] = field(default_factory=list)

    def to_dict(self) -> dict[str, Any]:
        return {
            "origin": self.origin,
            "path": self.path,
            "sha256": self.sha256,
            "slide_width_in": self.slide_width_in,
            "slide_height_in": self.slide_height_in,
            "aspect": self.aspect,
            "master_count": self.master_count,
            "layout_count": len(self.layouts),
            "layouts": [asdict(layout) for layout in self.layouts],
            "theme": self.theme.to_dict(),
            "fallbacks": [note.to_dict() for note in self.fallbacks],
        }


@dataclass
class LayoutMatch:
    """一次版式匹配的结果；``layout is None`` 表示显式回退（不硬套）。"""

    layout: LayoutInfo | None
    matched_by: str  # name | role | placeholders | fallback
    reason: str
    requested: str = ""
    fallback_code: str | None = None

    def to_dict(self) -> dict[str, Any]:
        return {
            "layout": asdict(self.layout) if self.layout is not None else None,
            "matched_by": self.matched_by,
            "reason": self.reason,
            "requested": self.requested,
            "fallback_code": self.fallback_code,
        }


def _default_theme_profile(reason: str) -> ThemeProfile:
    palette = DEFAULT_THEME.palette
    colors = {
        "dk1": palette.dark,
        "lt1": palette.white,
        "dk2": palette.panel,
        "lt2": palette.bg,
        "accent1": palette.blue,
        "accent2": palette.cyan,
        "accent3": palette.amber,
        "accent4": palette.red,
        "accent5": palette.tint,
        "accent6": palette.tint_alt,
        "hlink": palette.blue,
        "folHlink": palette.cyan,
    }
    font = FONT_FAMILY
    return ThemeProfile(
        source="default",
        theme_part=None,
        colors=colors,
        major_latin=font,
        major_ea=font,
        major_cs=font,
        minor_latin=font,
        minor_ea=font,
        minor_cs=font,
        fallback_reason=reason,
    )


def _local_name(tag: str) -> str:
    return tag.rsplit("}", 1)[-1]


def _parse_theme_xml(blob: bytes) -> tuple[dict[str, str], dict[str, str | None]] | None:
    try:
        root = ET.fromstring(blob)
    except ET.ParseError:
        return None
    ns = {"a": _A_NS}
    clr_scheme = root.find(".//a:clrScheme", ns)
    font_scheme = root.find(".//a:fontScheme", ns)
    if clr_scheme is None or font_scheme is None:
        return None
    colors: dict[str, str] = {}
    for slot in clr_scheme:
        value: str | None = None
        for child in slot:
            child_tag = _local_name(child.tag)
            if child_tag == "srgbClr":
                value = child.get("val")
            elif child_tag == "sysClr":
                value = child.get("lastClr") or child.get("val")
            if value:
                break
        if value:
            colors[_local_name(slot.tag)] = value.strip().upper()
    if not colors:
        return None
    fonts: dict[str, str | None] = {}
    for which in ("majorFont", "minorFont"):
        node = font_scheme.find(f"a:{which}", ns)
        prefix = "major" if which == "majorFont" else "minor"
        for script in ("latin", "ea", "cs"):
            value = None
            if node is not None:
                el = node.find(f"a:{script}", ns)
                if el is not None:
                    raw = (el.get("typeface") or "").strip()
                    value = raw or None
            fonts[f"{prefix}_{script}"] = value
    return colors, fonts


def _find_theme_part(prs: PptxPresentation) -> tuple[str, bytes] | None:
    for master in prs.slide_masters:
        for rel in master.part.rels.values():
            if rel.is_external or not rel.reltype.endswith(_THEME_REL_SUFFIX):
                continue
            part = rel.target_part
            return str(part.partname).lstrip("/"), bytes(part.blob)
    try:
        for part in prs.part.package.iter_parts():
            partname = str(part.partname).lstrip("/")
            if partname.startswith("ppt/theme/") and partname.endswith(".xml"):
                return partname, bytes(part.blob)
    except Exception:
        return None
    return None


def extract_theme(prs: PptxPresentation, origin: str) -> tuple[ThemeProfile, str | None]:
    """从 Presentation 的 theme 部件提取配色/字体；失败时回退默认主题并返回原因。"""
    try:
        found = _find_theme_part(prs)
    except Exception as exc:
        reason = f"theme_part_unreadable: {exc}"
        return _default_theme_profile(reason), reason
    if found is None:
        reason = "theme_part_missing"
        return _default_theme_profile(reason), reason
    partname, blob = found
    parsed = _parse_theme_xml(blob)
    if parsed is None:
        reason = "theme_xml_unavailable"
        return _default_theme_profile(reason), reason
    colors, fonts = parsed
    profile = ThemeProfile(
        source=origin,
        theme_part=partname,
        colors=colors,
        major_latin=fonts.get("major_latin"),
        major_ea=fonts.get("major_ea"),
        major_cs=fonts.get("major_cs"),
        minor_latin=fonts.get("minor_latin"),
        minor_ea=fonts.get("minor_ea"),
        minor_cs=fonts.get("minor_cs"),
    )
    return profile, None


def _emu_to_inches(value: Any) -> float | None:
    if value is None:
        return None
    return round(float(value) / _EMU_PER_INCH, 3)


def _aspect(width_in: float | None, height_in: float | None) -> str:
    if not width_in or not height_in or height_in <= 0:
        return "custom"
    ratio = width_in / height_in
    if abs(ratio - 16 / 9) <= 0.02:
        return "16:9"
    if abs(ratio - 16 / 10) <= 0.02:
        return "16:10"
    if abs(ratio - 4 / 3) <= 0.02:
        return "4:3"
    return "custom"


def _open_presentation(path: Path) -> PptxPresentation:
    try:
        return Presentation(str(path))
    except Exception as exc:
        raise ValueError(f"无法打开 PPTX（{path}）：{exc}") from exc


def load_template_profile(
    source: str | Path,
    template: str | Path | None = None,
) -> TemplateProfile:
    """抽取模板/主题/版式画像；只读，不修改源或模板文件。"""
    source_path = Path(source)
    if not source_path.is_file():
        raise FileNotFoundError(f"源 PPTX 不存在：{source_path}")
    fallbacks: list[FallbackNote] = []
    origin = "source"
    chosen = source_path
    if template is not None:
        template_path = Path(template)
        if not template_path.is_file():
            raise FileNotFoundError(f"模板 PPTX 不存在：{template_path}")
        try:
            prs = _open_presentation(template_path)
            origin = "template"
            chosen = template_path
        except ValueError as exc:
            fallbacks.append(
                FallbackNote(
                    code="RD001",
                    message="用户模板不可用，回退到源 PPTX 的主题/版式",
                    detail=str(exc),
                )
            )
            chosen = source_path
            prs = _open_presentation(source_path)
    else:
        prs = _open_presentation(source_path)

    sha256 = hashlib.sha256(chosen.read_bytes()).hexdigest()
    layouts = list_layouts(prs)
    if not layouts:
        fallbacks.append(
            FallbackNote(
                code="RD006",
                message="基底无可用版式，后续页面将回退到 PPTForge 骨架",
                detail=f"path={chosen} layouts=0",
            )
        )
    theme, theme_reason = extract_theme(prs, origin)
    if theme.source == "default":
        fallbacks.append(
            FallbackNote(
                code="RD001",
                message="模板/源主题不可用，回退到 PPTForge 默认主题 token",
                detail=str(theme_reason),
            )
        )
    width_in = _emu_to_inches(prs.slide_width)
    height_in = _emu_to_inches(prs.slide_height)
    return TemplateProfile(
        origin=origin,
        path=str(chosen.resolve()),
        sha256=sha256,
        slide_width_in=width_in,
        slide_height_in=height_in,
        aspect=_aspect(width_in, height_in),
        master_count=len(prs.slide_masters),
        layouts=layouts,
        theme=theme,
        fallbacks=fallbacks,
    )


def _match_role(layouts: list[LayoutInfo], role_hint: str) -> LayoutInfo | None:
    key = role_hint.strip().casefold()
    keywords = _ROLE_KEYWORDS.get(key)
    if keywords is None:
        return None
    for layout in layouts:
        name = layout.name.casefold()
        if any(keyword in name for keyword in keywords):
            return layout
    for layout in layouts:
        types = {ph.type_name.upper() for ph in layout.placeholders}
        if key == "cover" and ("CENTER_TITLE" in types or {"TITLE", "SUBTITLE"} <= types):
            return layout
        if key in ("content", "summary") and "TITLE" in types and (
            {"BODY", "OBJECT"} & types
        ):
            return layout
    return None


def match_layout(
    profile: TemplateProfile,
    *,
    layout_name: str | None = None,
    role_hint: str | None = None,
    required_placeholders: tuple[str, ...] | list[str] | None = None,
) -> LayoutMatch:
    """按名称 → 角色 → 占位符顺序匹配版式；失败返回显式回退（RD006），不静默硬套。"""
    requested = layout_name or role_hint or ""
    if layout_name is not None:
        target = layout_name.strip().casefold()
        for layout in profile.layouts:
            if layout.name.strip().casefold() == target:
                return LayoutMatch(
                    layout=layout,
                    matched_by="name",
                    reason=f"版式名精确匹配：{layout.name!r}",
                    requested=layout_name,
                )
    if role_hint is not None:
        matched = _match_role(profile.layouts, role_hint)
        if matched is not None:
            return LayoutMatch(
                layout=matched,
                matched_by="role",
                reason=f"按角色 {role_hint!r} 启发式匹配：{matched.name!r}",
                requested=requested or role_hint,
            )
    if required_placeholders is not None:
        need = {
            str(item).strip().upper()
            for item in required_placeholders
            if str(item).strip()
        }
        if need:
            for layout in profile.layouts:
                have = {ph.type_name.upper() for ph in layout.placeholders}
                if need <= have:
                    return LayoutMatch(
                        layout=layout,
                        matched_by="placeholders",
                        reason=f"占位符类型匹配：{sorted(need)}",
                        requested=requested or ",".join(sorted(need)),
                    )
    reasons: list[str] = []
    if layout_name is not None:
        reasons.append(f"未找到同名版式 {layout_name!r}")
    if role_hint is not None:
        reasons.append(f"角色 {role_hint!r} 无可用版式")
    if required_placeholders is not None:
        need_list = sorted(
            {str(item).strip().upper() for item in required_placeholders if str(item).strip()}
        )
        reasons.append(f"占位符类型 {need_list} 无可用版式")
    if not reasons:
        reasons.append("未提供 layout_name / role_hint / required_placeholders")
    return LayoutMatch(
        layout=None,
        matched_by="fallback",
        reason="；".join(reasons),
        requested=requested,
        fallback_code="RD006",
    )
