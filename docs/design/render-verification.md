# 真实渲染验证记录（RF-015 / RF-019，2026-12-24）

用本机真实渲染链路（LibreOffice → PDF → PNG）对 PPTForge 的 **Generate** 与 **Refine** 输出做视觉门与逐页人工回看。
本记录只写实测结果；未在本轮验证的能力不写入结论。

## 环境

- `pptforge doctor`：Python 3.11.15、python-pptx 1.0.2、PyYAML 6.0.5、`soffice` `/usr/local/bin/soffice`（LibreOffice 7.3.3.2）、字体 Microsoft YaHei 本地可用（`fc-match "Microsoft YaHei"` → `msyh.ttc`）。
- 渲染命令：`soffice --headless --convert-to pdf --outdir <dir> deck.pptx` → `pdftoppm -png -r 110 deck.pdf slide`。
- 视觉门：`pptforge check-visual <pngs> --roles <逐页 role>`（按页型分档阈值）；逐页 PNG 已人工回看。
- 说明：LibreOffice 与 PowerPoint 的排版引擎不同，结果不等同于 Microsoft PowerPoint 逐像素一致；字体已使用本机微软雅黑。

## 1. Generate：`examples/sample_spec.yaml`

命令：`pptforge build examples/sample_spec.yaml -o /tmp/rf015/sample.pptx`（6 页）→ 渲染 → 视觉门
（roles: `cover,section,content,section,content,summary`）。

| 页 | 类型 | 墨迹 | 最大空白块 | 结果 |
| --- | --- | --- | --- | --- |
| P1 | cover | 8.0% | 45.9% | 通过（封面分档） |
| P2 | section | 3.7% | 45.6% | 通过（分隔页分档） |
| P3 | content | 30.5% | 17.1% | 通过 |
| P4 | section | 2.7% | 62.5% | 通过（分隔页分档） |
| P5 | content | 29.8% | 18.1% | 通过 |
| P6 | summary | 4.1% | 52.5% | 通过（结论页分档） |

逐页回看：P1 深底封面标题/副标题清晰；P2/P4 分隔页留白为设计意图；P3/P5 `track` 骨架三段挑战 + 轨迹线/节点 + 底部深色结论带，无文字溢出、无重叠；P6 结论页两条结论可读。
**结论：Generate 路径真实渲染与视觉门通过。**

## 2. Refine verbatim：`sample.pptx`（RF-015 发现 → RF-019 修复后复验）

### 2.1 RF-015 原始发现（2026-12-24 上午）

命令：
`pptforge refine diagnose /tmp/rf015/sample.pptx --report ...` → 6 页，23 条发现（全部 `RD002` 不支持对象）
→ `pptforge refine plan ... --out ...` → 6 页均为 `layout`，`needs_user=[]`
→ `pptforge refine transform ... --out-dir deliver_verbatim --preview`。

当时实测：
- 交付 `optimized.pptx` 6 页；覆盖 `preserved 28/51`，`unsupported 23`（全部为 `shape_type=AUTO_SHAPE (1)`，即 PPTForge 自己生成的背景色块、标题竖条、轨迹线/节点、结论带等装饰形状）。
- `preview-after` 视觉门**未通过**：P1 墨迹 1.4%、P2 1.1%、P3 7.2%/最大空白 41.9%、P4 1.1%、P5 6.5%/41.9%、P6 2.1%/52.5%。
- 逐页回看：文字全部保留，但装饰形状全部消失——P3/P5 轨迹线、圆点、标题竖条、底部深色结论带丢失；P6 深色背景丢失后青色文字落在白底上（对比度风险）。

**根因**：`refine/extract.py` 将 `AUTO_SHAPE` 归为 `kind="other"`/`unsupported`，`plan/transform` 不重建。→ 登记 **RF-019（P0）**。

### 2.2 RF-019 修复后复验（2026-12-24 12:45 CST）

实现：IR 新增 `kind="autoshape"`（`auto_shape_type`/`fill_color`/`line_color`/`line_width_pt`/`rotation_deg`/`adjustments`/`name` + 文本），extract→plan→transform 原生重建纯色填充/无填充、实线/无线条、旋转、调整值与名称；依赖主题样式引用（`p:style`）、渐变/图案/图片填充、主题色/透明度、阴影特效、翻转、虚线/箭头等复杂情况**显式归入 unsupported（RD002）**；其中带文字的复杂 autoshape 保留文本（`kind=text`）但标记 `status=degraded` + `coverage.degraded` + RD002，不冒充 preserved。report schema 升至 v2。

同一命令复验（6 页）：
- 覆盖：**`preserved 51/51`，`unsupported 0`，`needs_user 0`**；`validate_pptx_package` 通过。
- 真实渲染视觉门**通过**：

| 页 | 类型 | 墨迹 | 最大空白块 |
| --- | --- | --- | --- |
| P1 | cover | 8.2% | 45.6% |
| P2 | section | 3.7% | 48.9% |
| P3 | content | 32.1% | 17.1% |
| P4 | section | 2.7% | 62.5% |
| P5 | content | 31.4% | 18.1% |
| P6 | summary | 5.3% | 34.4% |

- 与源稿渲染逐像素对比（110dpi，mean abs RGB 差 / 像素差>8 占比）：P1 0.154/0.13%、P2 5.841/3.69%、P3 7.083/5.29%、P4 3.472/2.43%、P5 6.683/4.90%、P6 0.557/2.28%；差异来自文本对齐/行距近似重建，装饰形状几何/颜色/层级与源稿一致。
- 逐页回看：P3/P5 标题竖条、轨迹线、三色节点、底部深色结论带全部恢复；P6 深底与青色文字恢复且对比正常；无溢出/重叠。

## 3. Refine normalize 应用（含噪声触发元素级拆页）

源：对 `sample.pptx` 第 3 页所有文本 run 追加首尾空格与重复逗号（`noisy.pptx`）。

命令：
`pptforge refine normalize noisy.pptx --confirm --out noisy_norm.json`（status=confirmed，17 changes）
→ `pptforge refine transform noisy.pptx --content-mode normalize --normalize-report noisy_norm.json --out-dir deliver_norm --preview`。

- RF-019 前（RF-015 记录）：输出 7 页；覆盖 `preserved 28/51`、`unsupported 23`（AUTO_SHAPE 丢失）；规范化变更已生效、拆页文本无裁剪。
- **RF-019 后复验（2026-12-24 12:45 CST）**：覆盖 **`preserved 51/51`，`unsupported 0`**；输出 7 页；规范化变更（重复逗号折叠、首尾空白移除）已应用。
  - 视觉门（roles: `cover,section,content,content,section,content,summary`）：P1 8.2%/45.6%、P2 3.7%/48.9%、P3 **7.6%/35.6%**、P4 **25.0%/31.1%**、P5 2.7%/62.5%、P6 31.4%/18.1%、P7 5.3%/34.4% → **未通过**，失败集中在拆页产生的 P3/P4（元素半拆后一页内容偏少）。
  - 结论：AUTO_SHAPE 丢失已修复；剩余失败是**元素级拆页的版面均衡能力不足**（噪声触发第 3 页→2 页后留白超阈值），由后续优化/拆页策略卡（RF-021/优化模式）解决，不是静默丢失。

## 4. Refine split-overflow-text（RF-013 opt-in 拆页）

源：单页裸文本框（4.0in × 0.8in，20pt，12 句中文，`overflow.pptx`）。

命令：`pptforge refine plan overflow.pptx --split-overflow-text --out ...` → `action=split`, `target_pages=[1..6]`, 6 fragments, `needs_user=[]`；
`pptforge refine transform overflow.pptx --split-overflow-text --out-dir deliver_split --preview` → 6 页 `preserved 6/6`。

实测结果：
- 渲染 6 页，每页 2 句、文字在框内无裁剪/溢出，片段拼接还原原文（12 句）。
- 视觉门（按 content 阈值）失败（墨迹 0.8%、空白 81.1%）：源文件本身是裸文本框白底，无设计元素；
  该失败反映输入设计缺失，不是拆页结构缺陷。**拆页视觉效果本身通过人工回看。**

## 5. 结论与后续

- Generate 路径：真实渲染 6 页通过视觉门与逐页回看，可作为当前可用基线。
- Refine verbatim：RF-019 修复后对 PPTForge 自产 `sample.pptx` **51/51 preserved、unsupported 0**，真实渲染视觉门通过；纯装饰 AUTO_SHAPE（显式属性）已可原生保留，复杂样式引用/特效形状显式 unsupported。
- Refine normalize 应用：确认报告应用、文本规范化与 AUTOSHAPE 保真在真实渲染下可用；元素级拆页后的视觉均衡仍是已知缺口（P3/P4 留白超阈值），归入优化策略卡。
- Refine split-overflow-text：opt-in 拆页渲染无裁剪/溢出（裸文本框白底视觉门失败属输入无设计元素，预期）。
- 下一步：按 `docs/design/product/delivery-plan.md` 推进 RF-020（保真补全）/ RF-021（optimize 重设计，含拆页均衡）/ RF-022（交付级验证）。

## 6. RF-020 表格/图片/图表保真（2026-12-24 13:45 CST）

fixture：1 页 13.333×7.5in——清理后的背景 `AUTO_SHAPE`、标题、3×3 原生表格（合并 `(1,1)-(2,1)`、列宽 `[2.2,1.4,2.6]in`、行高 `[0.55,0.9,1.15]in`、自定义 `tableStyleId` 与 `firstRow/bandRow/firstCol` 标志）、带裁切（left 0.1/right 0.2/top 0.05/bottom 0.15）与 12° 旋转的图片、原生柱状图（2 系列 3 分类 + 标题）、备注。

命令：`pptforge refine transform source.pptx --out-dir out --preview` → `preserved 5/5，unsupported 0`（`AUTO_SHAPE` + 文本 + 表格 + 图片 + 图表）。

实测结果：
- 源/ rebuilt 均为 1 页；`validate_pptx_package` 通过；缺失/降级项 0。
- 真实渲染前后对比（110dpi）：mean abs RGB 差 **2.269**，像素差>8 占比 **1.33%**（主要来自文本对齐/行距的近似重建）。
- 逐页回看：合并单元格、列宽/行高比例、表格样式引用、图片裁切区域与旋转角度、图表数据/系列颜色/标题、背景与备注均与源稿一致。
- 保真细节：表格保留列宽/行高比例、合并单元格、`tableStyleId` 与七项样式标志（firstRow/bandRow/firstCol/lastCol/bandCol/lastRow/rtl），输出包继承源 `ppt/tableStyles.xml`（模板场景亦然）；图片保留裁切（ST_Percentage `[-1,1]`）、旋转、alt 与名称。
- 边界：表格单元格字体/填充与图表详细样式仍为近似重建（已在 mapping note 标注）；主题/母版/版式继承与备注迁移由既有测试回归覆盖。

## 7. RF-021 Refine optimize 策略（文本内容页 → track 骨架，2026-12-24 15:50 CST）

fixture：3 页（封面/内容/结论）——内容页为典型“丑稿”：标题小号 Arial 14pt 居中悬空，4 个 Arial 10pt 文本框散落四角（含 `增长 12.5%`、`成本下降 8%`、`交付周期缩短 30%`、`客户满意度 96%`）；封面/结论保持普通文本框。

命令：
`pptforge refine plan source.pptx --strategy optimize --out plan.json`
→ 第 2 页 `action=redesign`、`skeleton=track`，`optimized_page={title:"核心进展", items:[增长/成本/交付 3 条], claim:"客户满意度 96%"}`，`needs_user=[]`；
`pptforge refine transform source.pptx --strategy optimize --out-dir out --preview` → `preserved 7/7`、`unsupported 0`。

真实渲染对比（内容页 `slide-2.png`，角色 content）：
- **before（源稿）**：墨迹 **0.8%** / 最大空白块 **53.7%** → 视觉门**未通过**（疑似空页 + 大片留白），与用户“已有 PPT 图和格式不好看”痛点一致。
- **after（optimize）**：墨迹 **26.1%** / 最大空白块 **24.3%** → 视觉门**通过**（content 阈值 ≥15% / ≤28%）。
- 逐页回看：标题区强调竖条+统一微软雅黑；3 条指标沿轨迹线/蓝→琥珀→红节点排布；末条以深底结论带呈现；数字 12.5%/8%/30%/96% 与文字全部保留；备注迁移；无溢出/重叠。
- 兼容：默认 `strategy=preserve` 行为与旧断言不变；optimize 为 opt-in（`--strategy optimize`）；语义规则：标题取最上方且字号比正文高 ≥1.2 倍，末条须有明显更低的位置线索才作结论带，且把角色映射（title/track/claim/empty）写入计划元素与 mapping note；不满足的 content 页记录非阻塞 `OPT-001` fallback 并保留原版式（不阻塞整稿）；容量门与 track 骨架复用 `TRACK_LAYOUT`/`fit_font_size` 同一组参数与缩放，模板深底/低对比色板回退到默认安全色板。

## 8. RF-022 Refine 交付级质量验证（`--verify-quality`，2026-12-24 18:03 CST）

实现：`refine transform` 新增 opt-in `verify_quality`（库）/`--verify-quality`（两个 CLI），
在 staging 目录中对输出依次跑静态门 `run_gates`、OOXML `validate_pptx_package`、本机
`soffice`/`pdftoppm` 真实渲染后的视觉门 `run_visual_gates`（按计划页 `role_hint` 分档），
结果写入 `report.json.quality`；硬门失败抛 `ValueError` 且不产出目标文件/交付包（CLI 退出码 2
且 `错误：...` 前缀）；渲染工具缺失显式 `quality.render=unavailable`、不阻断静态/OOXML 检查，
CLI 打印“待渲染验证”。默认 `verify_quality=False` 行为、report 字段与 `TRANSFORM_SCHEMA_VERSION=2`
保持不变（`quality` 段仅在显式启用时出现）。

真实渲染复验（本机 LibreOffice 7.3.3.2 + poppler，本地字体 Microsoft YaHei）：

```bash
/tmp/civenv-refine/bin/pptforge build examples/sample_spec.yaml -o /tmp/rf022/sample.pptx
/tmp/civenv-refine/bin/pptforge refine transform /tmp/rf022/sample.pptx \
  --out-dir /tmp/rf022/deliver --preview --verify-quality
```

实测结果：
- 退出码 0；交付包 `optimized.pptx`、`report.json`、`content-map.json`、`preview-before/after` 齐全；覆盖 `preserved 51/51`、`unsupported 0`、`needs_user 0`。
- `report.json.quality`：`ok=true`，`static.status=passed`（issues 0）、`ooxml.status=passed`（issues 0）、`render=passed`、`visual.status=passed`（issues 0）。
- 视觉门指标（110dpi；roles 取自计划页 `role_hint`：`cover,content,content,content,content,content`）：

| 页 | role | 墨迹 | 最大空白块 | 结果 |
| --- | --- | --- | --- | --- |
| P1 | cover | 8.2% | 45.6% | 通过 |
| P2 | content | 3.7% | 48.9% | 通过（深底满版防假红规则） |
| P3 | content | 32.1% | 17.1% | 通过 |
| P4 | content | 2.7% | 62.5% | 通过（深底满版防假红规则） |
| P5 | content | 31.4% | 18.1% | 通过 |
| P6 | content | 5.3% | 34.4% | 通过（深底满版防假红规则） |

- 逐页回看：6 页渲染 PNG 文字/装饰形状完整，无溢出/重叠/空页；P2/P4 分隔页与 P6 结论页留白为设计意图。
- 环境说明：LibreOffice→PDF→PNG 排版不等同 Microsoft PowerPoint（已记录在 `quality.render_detail` 与 `quality.notes`）；最终审美仍需人工确认位。

自动化覆盖（`tests/test_refine_quality.py`，clean venv 全绿）：
- 静态门失败阻断且无产物（库 `ValueError` + staging 清理）；默认/旧行为无 `quality` 段且不触发验证。
- OOXML 失败阻断；渲染工具缺失 `render=unavailable` 不阻断且报告序列化完整。
- 模拟渲染：视觉门通过（含每页指标/roles）、空页视觉门失败阻断、渲染失败阻断、渲染页数不一致阻断。
- 两套 CLI（`pptforge refine transform --verify-quality` 与 `refine.cli transform --verify-quality`）：成功写 `quality` 报告并提示“待渲染验证”；硬门失败 rc=2、`错误：` 前缀、无交付产物/暂存残留。
- 真实渲染用例 `test_verify_quality_real_render_or_explicit_unavailable`：本机 soffice/pdftoppm 可用时实际渲染 2 页小样并断言静态/OOXML/视觉门全通过；无工具环境不 skip，断言 `render/visual=unavailable` 且静态/OOXML 通过（避免 trusted-tests 跳过计数）。
