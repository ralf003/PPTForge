# RF-026：opt-in optimize 下稀疏 cover/summary 页的确定性语义重排

## 根因

在 `--strategy optimize --preserve-theme-shapes` 下，`examples/product/ugly_decks/` 的通用丑稿
（`quarterly_review_ugly` / `market_insight_ugly` / `product_launch_ugly`）的封面 P1 与拆分后结论页 P7
都是**纯文本、白色背景、几何稀疏**的页面：

- cover 只有 3 个 8–15pt 文本框（标题/副标题/日期或元信息），原 `preserve-layout` optimize 仅做
  字体、投影字号、间距、对比度局部规范化，保留原来的稀疏坐标；
- summary 只有 2 个 10–12pt 文本框（页标题 + 一句结论），同样保留稀疏坐标；
- 基线真实渲染（LibreOffice 7.3.3.2）实测：

| 页面 | 基线墨迹 / 最大空白块 | 视觉门要求 |
| --- | --- | --- |
| quarterly P1 cover | 1.5% / 73.3% | ≥2% / ≤72% |
| quarterly P7 summary | 1.0% / 74.4% | ≥2% / ≤60% |
| market P1 cover | 1.1% / 75.6% | ≥2% / ≤72% |
| market P7 summary | 0.9% / 77.5% | ≥2% / ≤60% |
| product P1 cover | 1.3% / 73.1% | ≥2% / ≤72% |
| product P7 summary | 1.0% / 77.5% | ≥2% / ≤60% |

`theme_card_audit_ugly.pptx` 的封面/结论页含 `p:style` 色块/背景带，几何不稀疏，基线视觉门即 4/4 通过，
不在本次重排触发范围内。

## 设计选择与理由

采用“**显式语义规格 + 复用 Renderer/骨架体系**”路线，而不是在 `refine/optimize.py` 里散落坐标做
in-place 挪动：

1. **语义规格**：`build_optimized_page()` 在 opt-in 条件下，仅当页面**全部元素均为 `kind == "text"`**
   （无 autoshape/图片/表格/图表/不可安全重建对象）、无 unsupported/degradation、非多栏布局时，
   为 cover/summary 产出 `mode = "sparse-page-v1"`、`skeleton = "cover" | "summary"` 的语义 spec；
   `optimized_page_model()` 将 spec 转成 `Page(role=cover|summary, skeleton=cover|summary)`，
   经既有 `_render_redesign_page()` 走 Renderer 骨架渲染。`_build_sparse_page_spec()` 内另有
   同样的纯文本/无降级防御检查，避免任何非文本对象进入语义 spec 或被误标 empty / 触发 roles KeyError。
2. **新增两个确定性骨架**（按 AGENTS 骨架铁律三处同步）：
   - `engine/skeletons.py`：`_cover` / `_summary` 注册进 `REGISTRY`，布局 token 集中在
     `COVER_LAYOUT` / `SUMMARY_LAYOUT`，不散落坐标；
   - `models.py`：`SKELETONS` 追加 `"cover"`、`"summary"`；
   - `tests/test_skeletons.py`：追加两页生成并通过静态门用例。
   - 两骨架复用现有 `theme.scale`、`theme.palette`、`Renderer._add_text` / `fit_font_size` 体系与
     `theme_from_profile()` 配色（模板/源主题配色可用则沿用，对比度不足按现有规则回退默认色板），
     字体统一 `Microsoft YaHei`（latin/ea/cs），投影级字号 ≥13pt。
3. **视觉形态与背景门禁**：沿用 Renderer 标准 cover/summary 的深底全幅设计（主题 `palette.dark`），
   封面为强调竖条 + 单行优先的大标题 + 副标题 + 底部元信息行；结论页为强调竖条 + 标题 +
   逐行结论要点（每次要点带强调条，多要点分隔线）。两骨架通过 `_background_slide()` 调用既有
   `Renderer._add_slide(p.dark)` 完成 per-slide setup 与 layout 继承，再移除临时满版形状并写入
   slide 级 `p:bg` 纯色（保持形状树“文本优先”、输出 `elements[0]` 仍为文本的旧契约，无额外形状）。
   同时扩展 `gates/checks.py` 的 `_slide_background_hex()`：满版形状背景优先级不变，若无满版形状则
   从 slide/layout/master 的 `p:bgPr/a:solidFill` 解析纯色背景（支持 srgb/sys/scheme 主题色）用于
   真实对比度检查。主题色来自 `theme_from_profile()`，与模板/源主题基底兼容（浅色/低对比模板会安全
   回退默认色板；直接低对比渲染会被静态门报错）。版式继承经既有 `_render_redesign_page()` →
   `get_layout()` / `Renderer.append_page()` → `_blank_layout` → `_add_slide()` 链路；备注走既有
   redesign 备注迁移，数量、文本与顺序保持不变。
4. **触发边界**：仅 `strategy=optimize` 且显式 `preserve_theme_shapes=True`，且页面
   `role_hint in ("cover", "summary")`、全部元素均为纯文本、非多栏布局时触发。
   含 picture/table/chart/other 或 unsupported/degradation 的页面在进入稀疏重建前即被拒绝，
   走原 preserve/fallback 语义（显式 OPT-001，不丢对象、不假 preserved、无 KeyError）；
   带 autoshape/色块的封面与多栏页面仍走原 `preserve-layout`（`layout-optimize-v1`），
   默认 `preserve` 与未传 `--preserve-theme-shapes` 的旧行为/旧契约完全不变。

## 语义提取与内容保真

- **cover**：先按源画布→目标画布的 box_mapper 语义（aspect-fit 居中缩放，与 layout 路径一致）映射
  元素几何；按最大字号（同字号取映射后靠上/靠左/ID 稳定排序）选标题；其余按映射后位置排序，
  映射后 top 小于**目标 `canvas_h / 2`** 的第一个为副标题，其余为页脚元信息行，每源元素保留为独立
  `items[]` 项。非默认画布高度或 4:3/letterbox 模板下分类与目标坐标一致。
- **summary**：最靠上的文本为标题，其余文本依次为结论要点行；同一源元素多段落时首段为要点名、
  其余段为说明，全部段落原样进入 spec 并以独立段落渲染。
- 段落文本以 `\n` 在 spec 中无损连接，渲染时按段落拆分，不拼接、不改写、不截断；空文本框标记
  `role="empty"` 并记录“无内容损失”（沿用既有 optimize 语义）。数字、引用、专有名词均原样保留。
- 容量/适配校验在 spec 生成阶段完成（沿用 `fit_rendered_lines` 与静态门口径，并考虑主题缩放）。
  稀疏骨架不可用（如 >3 行 cover 元信息、>4 条 summary 要点、长副标题/超长文本）时**先回退尝试既有
  `build_layout_optimized_page()`**，可容纳则继续走 `layout-optimize-v1`（内容与 notes 保留）；
  仅当稀疏骨架与原布局优化都失败时，才返回合并后的明确原因并走 `OPT-001` 显式回退保留原版式，
  不静默截断、不假成功；`report.json` 的 coverage / needs_user / fallback 语义与既有路径一致。
- 标题单行优先：在保留单行可读的前提下比多行更宽容字号（约 0.90 安全余量以吸收 LibreOffice/
  PowerPoint CJK 字体替换差异）；若单行字号低于基准 75% 则回退多行适配。正文/副标题/元信息/
  结论要点均按角色最大字号降档拟合，保证静态门无溢出。

## plan / optimized_page 字段与兼容性

仅新增、不破坏既有字段；`preserve` 与旧 `layout-optimize-v1`/`track` spec 保持不变。

稀疏页 `optimized_page` 新增/使用的字段：

| 字段 | 说明 |
| --- | --- |
| `skeleton` | 新值 `"cover"` / `"summary"`（此前纯文本 cover/summary 走 `"preserve-layout"`） |
| `mode` | `"sparse-page-v1"` |
| `title` / `subtitle` | 标题/副标题语义文本（段落以 `\n` 保留） |
| `items` | cover 为页脚元信息行；summary 为结论要点（`name`/可选 `desc`） |
| `claim` | 当前稀疏页为 `null`（字段保留） |
| `roles` | 源元素 ID → `title` / `subtitle` / `meta` / `point` / `empty` |
| `elements` | 与既有 layout spec 对齐的逐元素审计项（`source_id/kind/role/actions/sizes_before_pt/sizes_after_pt/contrast_fixed/...`），保留兼容键；`role="empty"` 的已移除空文本框审计诚实：`actions=[]`、`sizes_before_pt=[]`、`sizes_after_pt=[]`、所有 normalized/changed 标志为 false，不计入 rendered stats |
| `stats` | 与既有 spec 对齐的统计键（`elements/text_elements/font_normalized/size_changed/spacing_normalized/contrast_fixed/detached_text/decorations`）；`text_elements` 按 `kind=="text"` 统计；`decorations` 为骨架实际渲染的装饰形状数（cover：竖条+规则线=2；summary：标题竖条+每条强调条+要点分隔线+title-only 规则线），不含被移除空文本框 |
| `reason` | 语义重排说明；plan 单个元素映射备注复用 `骨架重排：…（optimize→cover/summary）` |

兼容点：plan JSON 仅在 `strategy=optimize` 且稀疏重建生效时出现上述字段；transform 仍用
`build_optimized_page()` 对源页重算 spec 做防篡改一致性校验，改动/未知骨架仍在写文件前抛错，
staging 原子提交与失败无产物逻辑未变；transform 仍按计划 `role_hint` 输出 quality roles；
`template` 4:3/画布缩放、非默认 source/template layout 继承（输出 slide 保留自定义 layout 名称与
模板画布）均已纳入回归测试。

## 本地验收结果（部分验收）

环境：干净 venv `/home/10053917/civenv-rf026`；`ruff check src tests` 全通过；`mypy src` 48 文件无问题；
`pytest` 688 passed（含新增 77 项稀疏/非文本/回退/布局继承/对比度/背景解析/审计/背景艺术/主题 metrics 回归测试；base 版本
`tests/test_refine_layout_optimize.py` 原样未改且两项 trusted 测试通过）；渲染环境
LibreOffice 7.3.3.2 + pdftoppm，`TMPDIR=/home/10053917/tmp-rf026`。新增测试文件无任何
`skip`/`skipif`：有渲染工具时执行真实渲染视觉门阈值断言，CI 无工具时执行确定性替代断言
（输出存在/可解析、静态门 issues=0、spec skeleton/mode、文本/notes 保真、p:bg 背景与对比度）。

命令（每份 fixture）：

```bash
pptforge refine plan <src> --strategy optimize --preserve-theme-shapes --out <out>/plan.json
pptforge refine transform <src> --out-dir <out> --strategy optimize --preserve-theme-shapes --preview
pptforge check-visual <out>/preview-after/slide-1.png <out>/preview-after/slide-7.png --roles cover,summary
```

`theme_card_audit_ugly` 另对 4 页 PNG 跑 `--roles cover,content,content,content`。

| fixture | 目标页处理 | 整稿 coverage / notes | cover/summary 静态门 | 最终视觉门（墨迹 / 最大空白块） |
| --- | --- | --- | --- | --- |
| quarterly_review_ugly | P1→cover（sparse-page-v1）、P7→summary（sparse-page-v1） | 22/22 preserved，notes_migrated=6，OPT-001 仅 P3/P4/P5 非文本对象 | P1=0、P7=0 | P1 8.2% / 33.7%；P7 4.2% / 41.9% |
| market_insight_ugly | 同上 | 22/22 preserved，notes_migrated=6，OPT-001 仅 P3/P4/P5 | P1=0、P7=0 | P1 7.3% / 32.7%；P7 3.2% / 41.9% |
| product_launch_ugly | 同上 | 22/22 preserved，notes_migrated=6，OPT-001 仅 P3/P4/P5 | P1=0、P7=0 | P1 8.0% / 32.7%；P7 3.7% / 41.9% |
| theme_card_audit_ugly | P1/P2/P4 保持 preserve-layout；P3 layout（含 table） | 38/38 preserved，notes_migrated=4，OPT-001 仅 P3 | P1=0、P4=0 | 4/4 通过：P1 37.5%/26.2%、P2 67.4%/7.8%、P3 51.1%/11.2%、P4 62.1%/10.6% |

`check-visual` 三份丑稿 cover/summary 均返回 `视觉门通过：2 页`；`theme_card_audit_ugly` 返回
`视觉门通过：4 页`。

### 真实 PNG 逐页回看

- 三份丑稿 P1：深底全幅封面，左侧强调竖条、单行白色大标题（quarterly 长标题按单行优先降到 45pt，
  避免孤字换行）、青色副标题、底部蓝色分隔线 + 白色元信息/日期；无溢出、无重叠、无异常留白。
- 三份丑稿 P7：深底全幅结论页，左上标题、暗底中部一行白色结论要点 + 青色强调条；无溢出/重叠/
  异常留白。数字/术语（如 `12.5%`、`104.8%`、`2026-10-08`、`门店体验`）均在图面中保留。
- `theme_card_audit_ugly` P1/P4：继续走 `preserve-layout`，原主题形状/色块/卡片与文字完整保留，
  视觉与基线一致（4/4 通过）。

**结论：部分验收。** RF-026 目标（Golden A 中 cover/summary 稀疏页通过静态门与视觉门）已关闭；
`quarterly_review_ugly` / `market_insight_ugly` / `product_launch_ugly` 的 P3–P6（table/chart/picture
及拆分页）仍存在旧的字体/字号/溢出/视觉问题，属于 RF-027 范围，Golden A 整体仍待 RF-027 关闭。

## 评审修订对应（round 2）

1. **非文本对象零静默丢失**：稀疏触发条件收紧为“全部元素 `kind == "text"`”，并在
   `_build_sparse_page_spec()` 内再次拒绝非文本/降级对象；新增 picture/table/chart/混合对象在
   cover 实提取 + summary 直接 `SourceSlide` 的回归用例，验证不进入 sparse、无 KeyError、coverage
   真实保留输出对象（图片/表格/图表仍在重建稿中），notes 迁移正常。
2. **稀疏失败回退 `layout-optimize-v1`**：稀疏 spec 不可用时先调用 `build_layout_optimized_page()`；
   仅两者都失败才返回合并原因并 `OPT-001`。新增 4 行 cover 元信息、超长副标题、>4 条 summary 要点
   用例，验证仍走 `preserve-layout` / `layout-optimize-v1`、roles/元素完整保留且输出内容与 notes 无损；
   超长标题/超长 summary 文本双失败用例验证合并原因与显式回退。
3. **layout 继承契约**：`_background_slide()` 基于标准 `Renderer._add_slide()` 完成 layout 继承与
   per-slide setup（不自赋私有 `_pptforge_scale`），随后将临时满版形状转为 slide 级 `p:bg` 以保持
   输出元素顺序；版式继承走 `get_layout()` / `append_page()` / `_blank_layout` 既有链路。
   新增自定义非 Blank layout 的 source 与 template 双回归测试，断言输出 slide 继承自定义 layout 名称
   与模板画布尺寸且静态门通过。
4. **几何 token 化**：`_cover` 底部规则线与 `_summary` 标题-only 规则线、要点说明间距全部移入
   `COVER_LAYOUT` / `SUMMARY_LAYOUT` 并统一引用，无散落坐标常量。
5. **静态对比度门真实生效（不改既有断言）**：恢复 `p:bg` 页面背景（不新增满版形状），扩展
   `gates/checks.py` 的背景解析（详见 Round 3）；新增输出 WCAG 对比度 ≥4.5 断言、
   slide/layout/master 三层 `p:bg` 解析与低对比报错用例、满版形状优先级不回归用例、低对比骨架
   直接被静态门报错用例、浅色/低对比模板经 `theme_from_profile()` 安全回退默认色板并通过静态门/
   视觉门用例；`tests/test_refine_layout_optimize.py` 恢复为 base `11bb1b9` 原样，两项 trusted
   测试原样通过。

## 评审修订对应（Round 3）

1. **背景解析三态（GATE-BG-INHERIT）**：`gates/checks.py` 将 `p:bg` 解析改为
   `absent / solid / unsupported` 三态。存在 `p:bg` 但不可解析（gradFill/blipFill/bgRef/未知
   颜色/不支持变换）时立即停止向下回退，不误用 layout/master；slide 无 `p:bg` 时才继续
   layout，layout 无 `p:bg` 才继续 master。DrawingML 颜色变换按 XML 顺序完整实现
   `tint/shade/lumMod/lumOff/satMod`（支持 srgb/sys/scheme，scheme 从 master theme 解析），
   `alpha` 及未知变换标 unsupported 停止回退。满版形状按 z-order 顶层优先，满版图片/渐变/
   不可判定填充直接返回 unknown 停回退；透明文本框不阻断背景解析。新增回归覆盖
   gradFill/bgRef/blipFill、layout/master 深/浅底、slide 无背景回退、满版图片、满版渐变、
   五种颜色变换与多变换顺序、alpha/未知变换。
2. **稀疏审计诚实化（SPARSE-STATS-AUDIT）**：`role="empty"` 条目不再计算字号变化/动作，
   `actions=[]`、`sizes_before_pt=[]`、`sizes_after_pt=[]`、normalized/changed 均 false；
   `text_elements` 按 `kind=="text"` 统计；`decorations` 改为按骨架实际渲染装饰形状计数
   （cover 2；summary 标题竖条+每条强调条+分隔线+title-only 规则线），测试将计数与重建稿
   非文本形状数逐一核对，空文本框不再混入 rendered stats。
3. **无形状背景建页 helper（BG-SLIDE-SHAPE-COUPLING）**：`engine/renderer.py` 新增
   `Renderer._add_background_slide()`（layout 继承 + per-slide setup + slide 级 `p:bg`，
   不创建满版形状），非法/非 6 位 hex 颜色通过 `_safe_bg_hex()` 回退安全深色（默认色板
   `dark` 也做校验）；骨架 `_background_slide()` 直接委托该 helper，消除对
   `slide.shapes[-1]` 的位置耦合，不会误删 layout 占位符/额外形状。新增非 Blank layout
   含占位符 + 额外形状用例与非法颜色串/非法主题色防御用例。
4. **cover 画布中点与几何映射（COVER-HALF-THRESHOLD）**：`build_optimized_page()` 新增
   `source_width_in/source_height_in`（plan/transform 传入 IR 源画布尺寸）；稀疏页先把元素
   几何按与 layout `_map_box_values` 相同的 aspect-fit+居中+clamp 语义映射到目标画布，再以
   目标 `canvas_h / 2` 划分 subtitle/meta。新增 13.333×10 非默认画布、4:3 源 + 10×10
   letterbox 模板、以及直接 `_build_sparse_page_spec` 映射分类用例，验证 subtitle/meta
   分类与目标坐标正确。

## 评审修订对应（Round 4）

- **GATE-BG-STYLE-FILL-MISCLASSIFIED**：修正 `_full_bleed_shape_state()` 对满版形状样式的判定：
  - 仅 `fill.type == MSO_FILL_TYPE.BACKGROUND`（显式 `noFill`，无论是否有 text_frame）判 transparent；
  - 或 `fill.type is None` 且无 `p:style` 非零 `a:fillRef`（idx != 0）且确为真实文本框
    （`p:cNvSpPr@txBox=1`）判 transparent；`p:style/a:fillRef idx="0"` 正确解析为无填充样式
    （textbox 可透明；非 textbox 仍停止回退，不误用下层背景）；
  - 其余 `fill.type is None` 的样式推导填充（`fillRef idx != 0`，含 `add_shape()` 默认主题填充）、
    无法解析的 idx/无 fillRef 的未知样式、渐变/图片/复杂填充均判 unknown/opaque，停止向
    slide/layout/master 回退，避免假对比度失败。
- 新增回归：`add_shape()` 默认 `p:style` 满版带文本 autoshape（`fill.type=None`）不被判 transparent；
  显式 `noFill` 满版带文本形状仍 transparent；无 `p:style` 文本盒 `fill.type=None` 仍 transparent；
  `fillRef idx=0` 在 autoshape 与 textbox 下的正确解析；未知 idx/缺失 fillRef/非零 idx 均停止回退。
  4 份 fixture 视觉与静态结果复跑不变；base 旧测试未改、无 skip。

## 评审修订对应（Round 5）

- **同步 main**：已合并 `origin/main 18ff949`（GEN-004），merge commit `9fb3387`；保留 GEN-004
  模板/品牌/多画布/门禁改动 + GEN-003 generate 改动 + RF-026 全部稀疏逻辑。`gates/checks.py`
  冲突已手工合并：保留 RF-026 三态背景/对比度解析，同时 GEN-004 的 slide 级背景识别由共享
  `p_bg_state()` 覆盖（solid fill 可识别，渐变/图片等 unsupported 停回退）。
- **SPARSE-BG-ART-LOSS**：新增共享模块 `src/pptforge/gates/background.py`（slide/layout/master
  `p:bg` 三态 `absent/solid/solid-ref/unsupported` + theme 颜色解析），`gates/checks.py`、
  `refine/extract.py` 共用，消除复制漂移；`SourceSlide` 增加 `background_state`（IR 校验同步）。
  sparse 仅当 `background_state in ("absent","solid")` 时进入；gradFill/blipFill/patternFill/
  显式 slide/layout bgRef/transform/unsupported 返回 `None`+明确 reason，回退 layout/preserve。
  `transform.py` 在 layout-optimize/preserve 页面复制源 slide 级 `p:bg`（含 gradFill/blipFill
  及嵌入图片关系），确保背景艺术不丢。新增 slide/layout/master 渐变背景、slide 嵌入图片
  blipFill 背景回归：验证 extract `background_state=unsupported`、不进入 sparse、输出保真背景
  （渐变 XML / blipFill 图片关系与原图字节一致）、coverage/notes 完整。
- **GATE-BG-COLORSPACE-APPROX**：按评审选项 (b) 将 DrawingML 颜色变换（tint/shade/lumMod/
  lumOff/satMod/alpha/未知）统一标 unsupported 并停止向下回退/跳过对比度检查，不再使用近似
  sRGB 计算；`black tint=50000`、shade/lumMod/lumOff/satMod/组合顺序/scheme 变换均有回归断言
  （`_slide_background_hex is None`、不产生对比度假报/漏报）。
- **SPARSE-SPEC-DEFAULT-THEME**：`build_optimized_page()` / `_build_sparse_page_spec()` 新增
  `theme` 参数，plan 与 transform 两侧统一传入 `theme_from_profile()` 的解析主题（scale /
  min_font_pt）；track 与 sparse fit 均使用该主题 metrics。新增自定义 `cover_title=40` /
  `min_font_pt=16`（monkeypatch `theme_from_profile`）回归：spec sizes 与真实渲染 run 字号
  一致（40pt）；`min_font_pt=16` 下超容副标题显式回退而默认 13pt 可容纳。
- **SPARSE-ROLE-FALLBACK**：`_build_sparse_page_spec()` 改为显式 `cover` / `summary` /
  其它角色返回 `None`+reason，不再把非 cover 一律当 summary；新增 section/content/other 回归。

## 已知边界与遗留项

- 仅处理 opt-in optimize 下纯文本 cover/summary；带 autoshape/多栏的页面仍保留原 `preserve-layout`
  几何优化语义，不会自动改成深底封面/结论页。
- cover 元信息行上限 3 行、summary 要点上限 4 条；超出时先回退 `layout-optimize-v1`，两者都无法
  安全容纳时才显式 `OPT-001`（不截断）。多段文本按首段/其余段拆分；极端长文本可能触发回退。
- 新骨架背景为 slide 级 `p:bg` 主题纯色（不新增满版形状），静态门对比度真实生效：
  `gates/checks.py` 与 `gates/background.py` 以三态解析满版形状与 slide/layout/master 的 `p:bg`；
  DrawingML 颜色变换与不可解析背景/满版图片/渐变/alpha 等标 unknown 停止回退（跳过对比度而非拿
  低层颜色误判）；低对比/浅色模板由 `theme_from_profile()` 安全回退默认色板；非法 hex/非法主题色
  由 Renderer safe helper 回退安全深色（均有回归测试覆盖）。带渐变/图片背景艺术的 cover/summary
  不进入 sparse，回退 layout/preserve 并复制保留源 slide `p:bg` 艺术（含嵌入图片）。
  既有 `tests/test_refine_layout_optimize.py` 保持 base 版本不变（含 `elements[0]` 文本断言），
  两项 trusted 测试通过，新增测试文件无任何 skip/skipif。
- 本地视觉复核基于 LibreOffice 7.3.3.2 渲染，字体替换与 PowerPoint 存在细微字宽差异；单行标题已留
  90% 安全余量，最终交付仍保留人工/视觉确认位。
- 本次未改 README / docs/status / 依赖 / `.github` / `scripts` / `examples`；未改 `theme.py` 公共契约。
  按评审要求扩展了 `src/pptforge/gates/checks.py` 的背景解析（三态 + 颜色变换），并在
  `src/pptforge/engine/renderer.py` 增加无形状 `p:bg` 建页 helper；满版形状优先级与现有检查均未削弱，
  base 版本既有测试未修改。
