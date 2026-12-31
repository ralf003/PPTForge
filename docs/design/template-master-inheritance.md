# 模板母版最小深度继承（AESTH-013 切片 1）

在 AESTH-009 tokens 注入之上，只读提取源模板/源稿的母版与常见 layout（cover/section/summary/content）：
- `p:bgPr` 纯色背景 → 可编辑 `brand-background` 形状（角色覆盖母版；对比度不足回退并 warning）。
- 形状 Logo（rect/rounded_rect/circle/line）→ 可编辑 native shape；图片 Logo → 不嵌源图/SVG，安全降级为
  `brand-logo-placeholder` 并记 warning。
- 标题/正文/强调色（母版 txStyles 或主题 tx1/accent1）→ 对比度≥4.5 时应用到对应文本。

优先级沿用 AESTH-009：用户模板 > 显式 `--style`（仅版式语法） > 源稿品牌 > 内置预设；显式 `--style` 下不继承
源稿 master。边界：不克隆完整母版/版式几何，不导出背景图/图片/字体资产，不支持 group/复杂几何/SVG；
背景仅纯色（`p:bgPr solidFill`）。后续切片：背景图资产导出、placeholder 几何、装饰形状与复杂主题 XML。
