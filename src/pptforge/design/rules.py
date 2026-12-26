"""稳定规则目录：Heuristic/Replay/Profile 共用的 rule_id 单一事实来源。

规则码格式：大写字母前缀 + 3 位数字，永不复用。profile 的 redlines 与
ai_slop_banned 只能引用目录内规则；Replay 遇到目录外 rule_id 必须显式失败。
"""

from __future__ import annotations

from dataclasses import dataclass


@dataclass(frozen=True)
class RuleInfo:
    rule_id: str
    dimension: str
    default_severity: str
    title: str
    description: str
    actionable_fix: str


def _rule(
    rule_id: str,
    dimension: str,
    default_severity: str,
    title: str,
    description: str,
    actionable_fix: str,
) -> RuleInfo:
    return RuleInfo(
        rule_id=rule_id,
        dimension=dimension,
        default_severity=default_severity,
        title=title,
        description=description,
        actionable_fix=actionable_fix,
    )


_RULES = (
    # ---- 确定性结构/可读性（Heuristic 与既有静态门一致口径） ----
    _rule(
        "TYPO001",
        "typography",
        "critical",
        "字体不合规",
        "字体不在风格允许清单内（默认 Microsoft YaHei / 微软雅黑别名；"
        "profile 可配置 allowed_fonts）",
        "将 latin/eastAsia/cs 字体统一设为 Microsoft YaHei（微软雅黑）",
    ),
    _rule(
        "TYPO002",
        "typography",
        "critical",
        "字号低于下限",
        "字号低于投影级下限（全稿下限 13pt）",
        "提升字号到投影级下限以上：正文建议 ≥18pt，全稿不得低于 13pt",
    ),
    _rule(
        "TYPO003",
        "typography",
        "warning",
        "字体未显式设置",
        "页面存在文本但未显式指定字体，依赖主题/渲染器默认字体",
        "显式指定 Microsoft YaHei 字体，避免跨端回退到默认字体",
    ),
    _rule(
        "TYPO004",
        "typography",
        "warning",
        "主体正文字号偏小",
        "主体正文字号中位数低于风格正文下限",
        "把主体正文提升到风格正文下限（≥18pt）；说明性文字仍不得低于 13pt",
    ),
    _rule(
        "LAYOUT001",
        "layout",
        "critical",
        "元素越界",
        "元素几何超出画布边界",
        "在画布/骨架网格内重新推导坐标，确保元素不越出画布",
    ),
    _rule(
        "LAYOUT002",
        "layout",
        "critical",
        "文本溢出",
        "估算文本所需高度超出文本框容量，易出现字压字",
        "精简文案或增大文本框，避免文字溢出压叠相邻元素",
    ),
    _rule(
        "LAYOUT003",
        "layout",
        "critical",
        "文本框重叠",
        "两个含文字的文本框区域相交，版面排挤",
        "调整文本框位置与尺寸，消除重叠区域并重新排布",
    ),
    _rule(
        "LAYOUT004",
        "layout",
        "warning",
        "单页内容元素过多",
        "每页内容元素数量超过风格上限，焦点被稀释",
        "删减或合并内容元素，遵循每页单一焦点与风格元素上限",
    ),
    _rule(
        "LAYOUT005",
        "layout",
        "critical",
        "页面近乎空白",
        "页面既无文本内容也无图片/表格/图表等视觉元素",
        "补充标题与实质内容，或改用有内容的骨架/版式",
    ),
    _rule(
        "HIER001",
        "hierarchy",
        "critical",
        "缺少标题",
        "页面缺少可识别的标题，或标题文本为空",
        "为每页添加清晰、非空、可识别的标题",
    ),
    _rule(
        "HIER002",
        "hierarchy",
        "warning",
        "标题字号不足",
        "标题字号低于风格要求的标题下限",
        "提升标题字号并强化层级，确保投影距离可读",
    ),
    _rule(
        "HIER003",
        "hierarchy",
        "warning",
        "标题与正文层级比不足",
        "标题字号相对正文中位数偏小，缺少清晰层级",
        "拉大标题与正文的字号差，建立一眼可辨的视觉层级",
    ),
    _rule(
        "HIER004",
        "hierarchy",
        "warning",
        "标题过长",
        "标题字数超过风格上限，图面焦点被长句稀释",
        "把标题压缩到风格字数上限内，解释移入正文或备注",
    ),
    _rule(
        "DENSITY001",
        "content",
        "warning",
        "单页文本量过载",
        "单页可见文本字数超过风格上限，形成满屏小字",
        "精简正文，把证据、口径与细节移入备注",
    ),
    _rule(
        "CONTENT001",
        "content",
        "critical",
        "受保护字段缺失",
        "输入约定的受保护字段（数字/引用/专有名词）未在页面文本中保真出现",
        "恢复受保护的数字、引用或专有名词，确保内容保真",
    ),
    _rule(
        "CONTENT002",
        "content",
        "critical",
        "期望备注缺失",
        "输入约定的页面备注内容缺失",
        "补齐页面备注中约定的证据、口径或缺口说明",
    ),
    _rule(
        "CONTENT003",
        "content",
        "warning",
        "页面备注缺失",
        "启用了 require_notes，但页面备注为空",
        "为页面补充备注，记录证据、缺口与口径",
    ),
    _rule(
        "CONSIST001",
        "consistency",
        "warning",
        "版式同构度过高",
        "连续页面的布局签名重复比例超过风格上限，视觉节奏单调",
        "按内容形态选择不同骨架/版式节奏，避免连续同构页面",
    ),
    _rule(
        "CONSIST002",
        "consistency",
        "warning",
        "字体家族不统一",
        "全稿显式字体家族数量超过风格上限",
        "全稿统一字体家族（默认 Microsoft YaHei），用字重与字号做层级",
    ),
    _rule(
        "COLOR001",
        "color",
        "critical",
        "对比度不足",
        "前景/背景对比度低于 WCAG AA 阈值",
        "调整前景或背景明度，确保正文 ≥4.5、大字号 ≥3.0 的对比度",
    ),
    _rule(
        "COLOR002",
        "color",
        "warning",
        "配色/强调色过多",
        "强调色或背景色数量超过风格上限，色彩缺少主次",
        "收敛强调色数量，建立主色 + 辅色 + 中性色的配色层级",
    ),
    # ---- AI-slop 红线（样式 profile 禁用清单） ----
    _rule(
        "SLOP001",
        "craft",
        "redline",
        "标题下装饰线",
        "标题下方紧贴一条细横线/色条，属于典型 AI-slop 装饰",
        "删除标题下装饰线，用字号、字重与留白建立层级",
    ),
    _rule(
        "SLOP002",
        "craft",
        "redline",
        "无意义色条",
        "存在与内容无关联的孤立细色条/色块，承担不了信息角色",
        "删除与内容无关的装饰色条，让色彩只服务分组、强调或数据",
    ),
    _rule(
        "SLOP003",
        "craft",
        "redline",
        "默认字体敷衍",
        "显式使用系统默认字体（如 Calibri/Arial/等线），缺少字体设计意图",
        "放弃系统默认字体，使用风格约定的 Microsoft YaHei 并做字重层级",
    ),
    _rule(
        "SLOP004",
        "craft",
        "redline",
        "堆叠圆角空卡片",
        "同一页出现多个不含任何文本的圆角卡片容器",
        "去掉空圆角卡片堆叠，用内容本身或骨架结构组织信息",
    ),
    _rule(
        "SLOP005",
        "craft",
        "redline",
        "emoji 图标",
        "页面文本中包含 emoji 表情/图标字符，风格不专业且跨端渲染不稳",
        "移除 emoji 图标，改用一致的原生图形、编号或文字标签",
    ),
    # ---- 渲染视觉门映射 ----
    _rule(
        "VISUAL001",
        "layout",
        "critical",
        "疑似空页（渲染）",
        "渲染后非背景像素占比低于该页型下限，疑似空页/内容丢失",
        "检查配图/文字层是否加载，补充实质内容或更换骨架",
    ),
    _rule(
        "VISUAL002",
        "layout",
        "critical",
        "大片留白（渲染）",
        "渲染后最大空白块占画布比例超过该页型上限",
        "重排内容填充留白区，或按页型选择更合适的骨架",
    ),
    # ---- 视觉/专家评审可引用规则（Replay/后续 VLM adapter） ----
    _rule(
        "VIS001",
        "hierarchy",
        "warning",
        "视觉层级与焦点不清",
        "页面缺少唯一的视觉焦点，或主次层级难以辨认",
        "明确唯一主张与焦点元素，压缩次要元素的视觉权重",
    ),
    _rule(
        "VIS002",
        "layout",
        "warning",
        "构图/对齐/留白失衡",
        "视觉构图松散、对齐不一致或留白分布失衡",
        "按统一网格重排元素，调整对齐与留白节奏",
    ),
    _rule(
        "VIS003",
        "color",
        "warning",
        "色彩关系不协调",
        "配色缺少主次、对比失衡或强调色使用随意",
        "收敛色板并明确主色/辅色/强调色角色，统一语义色",
    ),
    _rule(
        "VIS004",
        "typography",
        "warning",
        "字体排版粗糙",
        "字距、行长、换行、对齐或字重组合粗糙，影响阅读节奏",
        "统一字号阶梯、对齐方式与行长，优化换行与行距",
    ),
    _rule(
        "VIS005",
        "consistency",
        "warning",
        "视觉节奏/风格不统一",
        "跨页视觉语言与节奏不一致，像多套模板拼接",
        "统一母版、标题位置、色彩与组件语言，建立跨页节奏",
    ),
    _rule(
        "VIS006",
        "craft",
        "warning",
        "画面工艺/AI 生成痕迹明显",
        "画面存在典型 AI 生成感（空洞装饰、模板腔、无意义图形堆叠）",
        "回到内容结构，删除无信息量的装饰，用真实信息图层级",
    ),
    _rule(
        "VIS007",
        "content",
        "warning",
        "信息图/图表表达不清",
        "图表或图示缺少标题、单位、对比关系或引导，读者难以获取结论",
        "为图表补结论式标题、单位与重点标注，删去无关网格噪音",
    ),
    _rule(
        "VIS008",
        "craft",
        "warning",
        "装饰元素喧宾夺主",
        "装饰图形/色块/阴影抢占注意力，压过内容本身",
        "降低装饰元素面积、饱和度与对比，把视觉权重还给内容",
    ),
)

RULE_CATALOG: dict[str, RuleInfo] = {rule.rule_id: rule for rule in _RULES}
KNOWN_RULE_IDS: frozenset[str] = frozenset(RULE_CATALOG)

REQUIRED_AI_SLOP_RULE_IDS: tuple[str, ...] = (
    "SLOP001",
    "SLOP002",
    "SLOP003",
    "SLOP004",
    "SLOP005",
)

# 每套内置 profile 必须把核心硬缺陷与渲染空页/留白纳入红线
REQUIRED_REDLINE_RULE_IDS: tuple[str, ...] = (
    "TYPO001",
    "TYPO002",
    "LAYOUT001",
    "LAYOUT002",
    "LAYOUT003",
    "COLOR001",
    "HIER001",
    "LAYOUT005",
    "VISUAL001",
    "VISUAL002",
    "CONTENT001",
    "CONTENT002",
    "SLOP001",
    "SLOP002",
    "SLOP003",
    "SLOP004",
    "SLOP005",
)


def rule_info(rule_id: str) -> RuleInfo:
    """按 rule_id 取规则元数据；未知规则由调用方决定报错方式。"""
    return RULE_CATALOG[rule_id]
