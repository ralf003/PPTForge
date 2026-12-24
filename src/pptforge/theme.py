"""设计系统：色板、投影级字号、字体、画布与布局 token。

所有视觉决策统一从这里取，禁止在渲染代码里散落硬编码。
字体默认微软雅黑（Microsoft YaHei），latin 与 eastAsia 同名。
骨架坐标以 13.333×7.5 基准画布声明，由 Renderer 按实际画布尺寸等比映射。
"""

from __future__ import annotations

from dataclasses import dataclass, field

# 基准画布：16:9，单位英寸（骨架坐标的声明空间）
SLIDE_WIDTH_IN = 13.333
SLIDE_HEIGHT_IN = 7.5

# 默认字体：微软雅黑（在 PPTX 内仅为字体名字符串，Windows 端正确显示）
FONT_FAMILY = "Microsoft YaHei"

# 微软雅黑合法别名：真实 PPTX 可能写入中文名或 UI 变体
FONT_FAMILY_ALIASES: frozenset[str] = frozenset(
    {FONT_FAMILY, "Microsoft YaHei UI", "微软雅黑", "微软雅黑 UI"}
)


def normalize_font_name(name: str) -> str:
    """字体名规范化：折叠空白并忽略大小写。"""
    return " ".join(name.split()).casefold()


_NORMALIZED_FONT_ALIASES = frozenset(normalize_font_name(alias) for alias in FONT_FAMILY_ALIASES)


def is_font_family_allowed(name: str) -> bool:
    """判断字体名是否为微软雅黑或其合法别名（大小写/空白不敏感）。"""
    return normalize_font_name(name) in _NORMALIZED_FONT_ALIASES


@dataclass(frozen=True)
class Palette:
    """色板（RGB 十六进制字符串，不带 #）。"""

    dark: str = "0B1F3A"
    panel: str = "132C4F"
    blue: str = "1F6FEB"
    cyan: str = "22D3EE"
    bg: str = "F4F6FA"
    ink: str = "1F2937"
    mute: str = "4B5563"
    red: str = "DC2626"
    white: str = "FFFFFF"
    # 强调与分层底色（骨架用）。tint 与 bg 的像素距离必须 > 视觉门 INK_DIFF(24)，
    # 否则分层盒在降采样网格里被当成背景，留白门失效；DCE6F5 实测距离 29.3。
    amber: str = "F59E0B"
    tint: str = "DCE6F5"
    tint_alt: str = "D6E4F7"


@dataclass(frozen=True)
class FontScale:
    """投影级字号（pt）。整体偏大，保证会场后排可读。"""

    cover_title: int = 54
    cover_sub: int = 24
    page_title: int = 34
    section_label: int = 16
    item_name: int = 22
    body: int = 18
    caption: int = 14
    footnote: int = 13
    # 指标大数字分档字号（stat 骨架）
    value_xl: int = 66
    value_lg: int = 52
    value_md: int = 42
    value_sm: int = 34
    value_boost: int = 8


@dataclass(frozen=True)
class LayoutSpec:
    """基准画布（13.333×7.5）下的布局 token（英寸）。"""

    content_top: float = 1.75
    content_bottom: float = 7.10
    claim_band_top: float = 5.95
    claim_band_h: float = 1.55
    hero_band_h: float = 2.60
    split_col_w: float = 5.05
    min_font_pt: int = 13


@dataclass(frozen=True)
class Theme:
    """完整设计系统。"""

    font_family: str = FONT_FAMILY
    palette: Palette = field(default_factory=Palette)
    scale: FontScale = field(default_factory=FontScale)
    layout: LayoutSpec = field(default_factory=LayoutSpec)
    slide_width_in: float = SLIDE_WIDTH_IN
    slide_height_in: float = SLIDE_HEIGHT_IN


DEFAULT_THEME = Theme()
