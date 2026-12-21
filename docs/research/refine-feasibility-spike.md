# Refine 可行性隔离 Spike（R1）

> 执行日期：2026-12-21。隔离 worktree，仅临时脚本与 `/tmp` 产物，未修改生产代码。  
> 目标：验证“提取现有 PPTX 内容后重新生成优化稿 + 主题/母版/版式整体继承”的最小技术可行性。

## 1. 环境

- python-pptx / Python 3.11（`/tmp/pptforge-venv`）
- LibreOffice 7.3（`soffice --headless`）
- 本地中文字体（Microsoft YaHei / Noto CJK）
- `ooxml-validate@0.0.6` + Open XML SDK 3.5.1（`ooxml-validate /tmp/...`）
- Pillow（生成测试图片）

## 2. Spike 脚本与结果

### 2.1 读取现有 PPTX

对 `examples/sample_spec.yaml` 生成的 6 页 PPTX（`/tmp/verify-main2.pptx`）执行：

```python
prs = Presentation(src)
# slides=6, slide_width=12191695 EMU, slide_height=6858000 EMU
# masters=1, layouts_in_first_master=11
# 每页可读出 shapes（AUTO_SHAPE/TEXT_BOX）、slide_layout.name='Blank'、notes 文本
```

结论：python-pptx 可以稳定读取页/形状/基本形状类型/notes/母版/布局列表；示例稿所有页使用 `Blank` layout。

### 2.2 主题/母版/版式继承重建

以源 PPTX 为 `Presentation(src)` 基底，使用 XML `sldIdLst` 移除现有 slide 关系（python-pptx 无公开删页 API），保留 master/layout/theme，再通过源 `slide_layouts` 添加新页保存：

```text
STRIPPED slides=0 masters=1 layouts=11
REBUILT /tmp/r1_rebuilt_from_source.pptx exists=True
OUTPUT parts:
  theme = ['ppt/theme/theme1.xml', 'ppt/theme/theme2.xml']
  masters = ['ppt/slideMasters/slideMaster1.xml', ...]
  layouts = 11
  slides = ['ppt/slides/slide1.xml']
theme has YaHei=True len=7744
```

主题 XML 读取结果（源稿由 `theme.py` 写入）：

```text
dk1=0B1F3A lt1=FFFFFF dk2=132C4F lt2=F4F6FA
accent1=1F6FEB accent2=22D3EE accent3=F59E0B accent4=DC2626
majorFont/minorFont latin/ea/cs = Microsoft YaHei
```

结论：**“保留目标模板/源稿 theme1.xml + slideMaster + slideLayouts，基于其 layout 新建页面并写回新 PPTX”在当前最小场景可工作**；但需注意 `sldIdLst` 删除属于 XML 级操作，R2/R3 需要为它设计契约测试与未知部件保留策略。

### 2.3 含 table/chart/picture/group/notes 的源稿提取

用 python-pptx 构造 `/tmp/r1_rich_source.pptx`：

```text
RICH slide shapes= ['TABLE (19)', 'CHART (3)', 'PICTURE (13)', 'GROUP (6)']
RICH tables=1 charts=1 groups=1 notes=speaker note content
RICH media= ['ppt/media/image1.png']
```

结论：python-pptx 可以读取原生 table（cell 文本）与 chart 对象（可经 chart API 读取 categories/series 数据）、picture 与 notes；group shape 可作为一个 shape 读取，需要递归遍历子形状；媒体可通过 PPTX zip 的 `ppt/media/*` 或 picture part 访问。**截图/嵌入图片型图表无法还原为数据图表，必须在报告中标记**。

### 2.4 重建产物的验证

```text
ooxml-validate /tmp/r1_rebuilt_from_source.pptx -> exit 0, valid=true, errors=[]
soffice --headless --convert-to pdf /tmp/r1_rebuilt_from_source.pptx -> exit 0
pdfinfo -> Creator Impress, Producer LibreOffice 7.3
```

结论：最小重建产物可以通过 Open XML SDK 与真实渲染链；R4 实现时必须把该链路纳入每次 PR 的 L2/L3/L4 门禁。

## 3. 已确认技术限制/风险

1. python-pptx **没有公开 slide 复制/删除 API**：需用 OOXML 操作或模板基底重建；删除 slide 必须同步处理关系/内容类型/孤立部件，避免输出损坏。
2. `Presentation(template)` 可继承 theme/master/layout，但若需把源稿内容映射到模板版式/占位符，需要自己实现 placeholder/layout 匹配；盲套可能错位。
3. 图表/表格数据可读但转换到新对象时需验证细节（数字格式、坐标轴、图例、颜色、合并/隐藏行、图片型图表不可逆）。
4. 复杂对象（SmartArt、OLE、视频/音频、动画/切换、嵌套 group、自定义 XML）当前无可靠重建路径；必须纳入不可迁移报告与人工确认，不静默丢失。
5. 渲染环境差异：LibreOffice vs PowerPoint 字体/度量可能不同；CI `render-preview` 缺 CJK 字体已实测出现豆腐块，必须修复环境或在报告中标记无效。
6. LLM `rewrite` 模式必须独立于 `verbatim` 基线做事实/引用/受保护字段校验；首期默认 `verbatim`，避免保真风险。

## 4. 待 R2/R3 验证项

- 模板基底 + 幻灯片删除/新增的 OOXML 最小操作单元与回归测试设计；
- 源稿 layout/placeholder 匹配策略与不匹配回退规则；
- 复制/转换 group shape、chart/table 数据保真、notes/media 覆盖测试矩阵；
- 结合真实企业样本（多版式、图片型图表、动画、中文长文本）做 spike 与性能/兼容性验证。
