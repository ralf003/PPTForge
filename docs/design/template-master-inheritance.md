# 模板/源稿母版最小深度继承（AESTH-013 第一切片）

在 AESTH-009 色板/字体/画布 tokens 注入之上，redesign 增加最小稳定子集：

- **提取（只读、无私有文本/路径）**：源模板/源稿 PPTX 的母版与常见 layout（Title Slide / Title and Content /
  Section Header / Summary 等角色）的 `p:bgPr` 纯色背景、形状 Logo（rect/rounded_rect/circle/line）或图片 Logo
  位置、以及标题/正文/强调色（母版 `txStyles` 或主题 tx1/accent1）。
- **映射**：纯色背景渲染为可编辑 `brand-background` 形状（按角色覆盖母版背景）；形状 Logo 保留几何/颜色为可编辑
  native shape；图片 Logo 不嵌源图/SVG，安全降级为 `brand-logo-placeholder` 可编辑占位框并记录 warning；
  标题/正文字体色与强调色在满足 4.5:1 对比度时应用到对应文本。背景对比度不足时回退内置/母版背景并记录 limitation。
- **优先级**：沿用 AESTH-009：显式用户模板最高（即使同时给 `--style`，版式语法用显式风格、tokens/master 用模板）；
  显式 `--style` 优先于源稿品牌（不继承源稿 master）；无显式风格时源稿品牌 master 生效；内置预设无 master。
- **边界/后续**：不做母版/版式全克隆；不导出背景图/图片/字体资产，不支持 group/复杂几何与任意 OOXML/SVG；
  仅 map 常见 layout 背景与 Logo；后续切片再扩展版式占位符几何/装饰形状与背景图资产安全导出。
