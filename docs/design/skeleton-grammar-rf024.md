# RF-024 视觉语法扩展：flow + matrix 原生骨架验证记录（2026-12-24）

本卡在既有 7 个骨架（track/stat/topology/hero/split/table/chart）之外新增 2 个确定性骨架：
`flow`（3–5 步顺序流程图）与 `matrix`（4–6 条 2 列卡片矩阵）。旧骨架实现、坐标、配色与默认
输出保持不变；不新增依赖，不修改 refine/**、CLI、README、产品文档或治理路径。

## 1. 契约与注册

| 项 | flow | matrix |
| --- | --- | --- |
| 条目来源 | `Page.items`（`name` + 可选 `desc`） | `Page.items`（`name` + `desc`） |
| 条目范围 | 3–5 条（`FLOW_MIN_ITEMS=3`、`FLOW_MAX_ITEMS=5`） | 4–6 条（`MATRIX_MIN_ITEMS=4`、`MATRIX_MAX_ITEMS=6`） |
| 容量口径 | `SKELETON_CAPACITY["flow"] = 5` | `SKELETON_CAPACITY["matrix"] = 6` |
| 最小口径 | `SKELETON_MIN_ITEMS["flow"] = 3` | `SKELETON_MIN_ITEMS["matrix"] = 4` |
| 可选结论带 | `Page.claim`，复用 `_claim_band` | `Page.claim`，复用 `_claim_band` |
| 标题/口径句 | `_header`（title + 可选 subtitle） | `_header`（title + 可选 subtitle） |
| 备注 | `_notes` 写入 `note` | `_notes` 写入 `note` |

- `src/pptforge/models.py`：`SKELETONS` 追加 `flow`、`matrix`；`Page.validate()` 对两种骨架校验
  条目上下限（空、不足、超容量都产生校验问题，`Deck.validate()`/构建路径抛 `ValueError`）。
- `src/pptforge/engine/skeletons.py`：新增 `_flow`、`_matrix`、`_arrow` 与布局常量
  `FLOW_LAYOUT`、`MATRIX_LAYOUT`；注册进 `REGISTRY`；`render_skeleton()` 增加最小条目校验。
- `src/pptforge/engine/renderer.py`：实际分发统一走 `render_skeleton()` → `REGISTRY`，无需改动；
  SDK 侧 `Page.validate()` 直接生效。
- 错误契约：未知骨架仍抛 `ValueError("未知骨架 ...")`；`flow` 6 条 / `matrix` 7 条抛含
  “容量上限”的 `ValueError`；空条目抛含“至少需要一个条目”的 `ValueError`；`flow` <3 条、
  `matrix` <4 条抛含“条目不足”的 `ValueError`，均不静默降级/截断。
- 坐标全部只在 `engine/skeletons.py` 推导；调用方只提供语义（name/desc/claim/note），
  坐标不随文本长度抖动（文本长度仅影响 `fit_font_size` 字号分档）；颜色与字体全部取自
  `theme.py` 的 Palette/FontScale，字体为 Microsoft YaHei，字号遵循投影级分档，下限 13pt。

## 2. 视觉结构与参数

### 2.1 flow（顺序流程图）

- 结构：横向等宽步骤卡（圆角矩形，`p.tint` 底色、无阴影/无 `p:style`）+ 顶部居中蓝色编号
  徽标（圆形 `p.blue` + 白色加粗数字）+ 步骤名称（`p.dark` 加粗）+ 可选说明（`p.mute`）
  + 相邻卡片之间的蓝色右箭头（`RIGHT_ARROW`，共 n-1 个）；可挂底部深色结论带。
- 坐标参数（基准画布 13.333×7.5in，经 `_box()` 跨画布缩放）：
  - 内容区 `x=0.85in`、总宽 `11.63in`、卡片间距 `gap=0.46in`；
  - 卡宽 `(11.63 - 0.46*(n-1)) / n`（3 步≈3.57in，4 步≈2.56in，5 步≈1.96in）；
  - 可用高度 `limit - y0 - 0.30`，卡高 `min(3.60, max(2.20, 可用高度))`，在可用区内垂直居中；
    `limit = claim_band_top - 0.15`（有 claim）或 `content_bottom`（无 claim）；
  - 徽标直径 `0.58in`、顶部内边距 `0.28in`；名称框距卡顶 `1.04in`、高 `0.78in`；
    说明框距名称 `0.12in`、底部留白 `0.20in`；卡片左右文字内边距 `0.16in`；
  - 箭头 `高 0.42in`、`宽 min(0.30, gap-0.14)=0.30in`，在卡间水平居中、卡片垂直中心对齐。
- 字号基准：名称 22pt（`s.item_name`）、编号 20pt 加粗、说明 18pt（`s.body`），按可用宽高
  `fit_font_size` 收缩至下限 13pt。

### 2.2 matrix（2 列卡片矩阵）

- 结构：2 列卡片网格（圆角矩形 `p.tint`、无阴影/无 `p:style`），每卡左侧圆形蓝色编号徽标
  （`p.blue` + 白色加粗数字），右侧上下排列名称（`p.dark` 加粗）与说明（`p.mute`）；
  可挂底部深色结论带。4 条为 2×2；5 条为 2×3 且末行第 5 条跨两列通栏；6 条为 2×3。
- 坐标参数（基准画布 13.333×7.5in，跨画布缩放）：
  - 内容区 `x=0.85in`、总宽 `11.63in`、列间距 `0.35in`、行间距 `0.26in`、顶部留白 `0.10in`；
  - 列宽 `(11.63 - 0.35) / 2 = 5.64in`；行数 `2`（4 条）或 `3`（5/6 条）；
  - 可用高度 `limit - y0 - 0.20`；行高 `min(行高上限, (可用高度 - 0.26*(rows-1)) / rows)`，
    行高上限 2 行 `1.90in` / 3 行 `1.65in`，网格在可用区垂直居中；
  - 徽标直径 `0.52in`、距卡左 `0.26in`、垂直居中；文字区起始偏移
    `0.26 + 0.52 + 0.24 = 1.02in`，右侧留白 `0.25in`；
  - 名称框高 `0.52in`（2 行）/`0.38in`（3 行），名称与说明间距 `0.08in`/`0.04in`；
    说明框高 `min(0.86, max(0.50, row_h - name_h - gap - 0.22))`，内容组垂直居中。
- 字号基准：名称 22pt、编号 20pt 加粗、说明 18pt，按可用宽高收缩至下限 13pt。

## 3. 验证命令

干净环境（本机 `/tmp` 空间紧张，临时目录与 venv 放在 `/home/10053917` 自有目录）：

```bash
mkdir -p /home/10053917/rf024-tmp
export TMPDIR=/home/10053917/rf024-tmp
uv venv /home/10053917/civenv-rf024
VIRTUAL_ENV=/home/10053917/civenv-rf024 uv pip install -e '.[dev]'

/home/10053917/civenv-rf024/bin/pptforge doctor
/home/10053917/civenv-rf024/bin/ruff check src tests
/home/10053917/civenv-rf024/bin/mypy src
PYTHONPATH=$PWD/src /home/10053917/civenv-rf024/bin/pytest -q
```

结果：`ruff` 全通过、`mypy src` 无问题（46 个源文件）、`pytest` **443 passed**（含 base-ref
既有测试零破坏）。

真实渲染证据（本机 LibreOffice 7.3.3.2 + pdftoppm，dpi=110，系统字体
`/usr/share/fonts/wps_symbol_fonts/msyh.ttc`；6 页证据稿：flow 3/5/4 步、matrix 4/5/6 条，
覆盖有/无结论带与带副标题场景）：

```bash
export TMPDIR=/home/10053917/rf024-tmp
/home/10053917/civenv-rf024/bin/pptforge validate \
  /home/10053917/rf024-evidence/rf024_grammar.yaml
/home/10053917/civenv-rf024/bin/pptforge build \
  /home/10053917/rf024-evidence/rf024_grammar.yaml \
  -o /home/10053917/rf024-evidence/rf024_grammar.pptx
mkdir -p /home/10053917/rf024-evidence/render
soffice --headless --convert-to pdf \
  --outdir /home/10053917/rf024-evidence/render \
  /home/10053917/rf024-evidence/rf024_grammar.pptx
pdftoppm -png -r 110 \
  /home/10053917/rf024-evidence/render/rf024_grammar.pdf \
  /home/10053917/rf024-evidence/render/slide
/home/10053917/civenv-rf024/bin/pptforge check-visual \
  /home/10053917/rf024-evidence/render/slide-*.png \
  --roles content,content,content,content,content,content
```

最小复现也可直接用新增测试用例（含 6 页真实渲染与 content 阈值断言）：

```bash
export TMPDIR=/home/10053917/rf024-tmp
PYTHONPATH=$PWD/src /home/10053917/civenv-rf024/bin/pytest \
  tests/test_skeleton_grammar_rf024.py -q
```

## 4. 视觉门指标与逐页回看

`check-visual` 按 content 角色阈值（墨迹 ≥15%、最大空白块 ≤28%）实测：

| 页 | 骨架/条数 | claim / subtitle | 墨迹 | 最大空白块 | 结果 |
| --- | --- | --- | --- | --- | --- |
| P1 | flow / 3 | 有 claim | **61.8%** | **12.4%** | 通过 |
| P2 | flow / 5 | 无 claim | **34.9%** | **20.7%** | 通过 |
| P3 | flow / 4 | 有 claim + subtitle | **57.4%** | **18.1%** | 通过 |
| P4 | matrix / 4（2×2） | 有 claim | **62.7%** | **11.0%** | 通过 |
| P5 | matrix / 5（2+2+1 通栏） | 无 claim | **53.0%** | **12.5%** | 通过 |
| P6 | matrix / 6（2×3） | 有 claim | **59.8%** | **11.0%** | 通过 |

逐页 PNG 人工回看结论：

- P1/P3：三步/四步流程卡横向等距，蓝色编号 1–4 与右箭头顺序清晰；标题/说明无溢出、无重叠；
  底部深色结论带与主体卡片留有间距，白色结论句可读；P3 副标题与主体不冲突。
- P2：五步无结论带版本在内容区垂直居中，5 张卡与 4 个箭头无挤压，窄卡内说明自动换行且未越界，
  页面四周留白均匀（最大空白块 20.7% 仍低于 28%）。
- P4：2×2 矩阵四卡等宽等距，左侧编号徽标与右侧名称/说明对齐，结论带完整；无空卡片或文字压边。
- P5：五条矩阵为 2+2+1 网格，第 5 张卡跨两列通栏，避免右下角空洞；各卡底色/间距/字号统一。
- P6：2×3 矩阵六卡三行对齐，长说明自动换行后仍在卡内，底行与结论带不重叠。
- 说明：LibreOffice→PDF→PNG 与 Microsoft PowerPoint 排版引擎存在细微差异，最终视觉审美仍保留
  人工确认位；本记录只声明本机真实渲染结果。

## 5. 回归与自动化覆盖

- 旧骨架回归：用 `origin/main`（7e20ea5）与当前分支分别构建 `examples/sample_spec.yaml`，两个
  PPTX 的 SHA-256 完全一致（`58a6f677f90be6a0ec0d7ac4ac9067f38377473809f7d97aa31ccd8621410b26`），
  证明旧 7 骨架默认输出字节不变；`pptforge verify examples/sample_spec.yaml` 仍通过（6 页视觉门
  指标与既有记录一致：P1 8.0%/45.9%、P2 3.7%/45.6%、P3 30.5%/17.1%、P4 2.7%/62.5%、
  P5 29.8%/18.1%、P6 4.1%/52.5%）。
- `tests/test_skeletons.py`：flow/matrix 各生成页过 `validate` + `run_gates`；容量范围 3–5/4–6
  全量通过；超容量、空条目、条目不足均抛 `ValueError`；注册表与 `models.SKELETONS` 一致。
- `tests/test_skeleton_grammar_rf024.py`：结构断言（flow 卡片 n/徽标 n/箭头 n-1；matrix 卡片 n/
  徽标 n/无箭头；5 条通栏卡；结论带与备注）、几何确定性、4:3 画布静态门、YAML 往返校验、
  6 页真实渲染 content 视觉门（无 soffice/pdftoppm 的 CI 环境只跳过渲染分支，静态门始终断言）。
- 未新增依赖；未修改 `docs/design/render-verification.md`（避免与 RF-023 冲突）。
