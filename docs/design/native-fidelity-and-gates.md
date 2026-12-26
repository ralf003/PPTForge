# 原生保真与门禁校准（AESTH-006）

- 日期：2026-12-26
- 分支：`agent/aesth006b-design-gates-20261226-0810`（stacked 在 Part 1 `agent/aesth006a-adapter-fidelity-20261226-0810` 之上）
- 基线：`origin/main` `c90735a7`（NATIVE-001 / AESTH-001..004 已合）
- 范围（Part 2）：`src/pptforge/design/{editability,critics,models,rules,__init__}.py`、`tests/test_aesth006_native_fidelity.py`、本文件；适配器契约/渲染/圆角/字体白名单的 Part 1 实现与验证见 `docs/design/native-adapter-fidelity.md`。不改 `cli.py` / `html_native.py` / 旧测试 / 依赖 / C0 / 私有资产。
- 证据口径：离线确定性测试 + 本地 NATIVE-001 B/C 原生稿与 blueprint JSON 验证；未在 Microsoft PowerPoint 桌面端人工复验。本文件保留原 AESTH-006 完整契约与联合验证记录，Part 2 重点为 design 门禁与 heuristic 校准。

## 1. 目标与结论

NATIVE-001 暴露的原生保真/门禁问题，本轮按“小范围、高确定性”收敛：

1. 蓝图与 SlideForge 适配器支持显式字体族、per-run 富文本样式、斜体与字符间距，旧默认仍为 Microsoft YaHei。
2. 字体门禁可配置白名单（`allowed_font_families`），默认仍要求 YaHei；支持实测字体族报告与脱敏，并提供 AESTH-004 设计来源 hook。
3. vendored `pptx_kit.add_box` 在 `radius <= 0` 时输出纯 `RECTANGLE`，不再以 `ROUNDED_RECTANGLE adj=0` 冒充直角。
4. GatePolicy / DesignProfile 增加显式阅读型 vs 投影型字号分档；默认投影型与旧阈值不变。
5. Heuristic 校准：toprail/kicker/全宽网格线/图表数据条不再误判 SLOP；深色满版页按深色墨迹分档；信息密集架构页按结构获得可被 profile 覆盖的密度阈值。

## 2. 契约变化

### 2.1 蓝图字体与富文本（向后兼容）

- 新增 `NativeTextRun`：`text` + 可选 `bold` / `italic` / `color` / `font_family` / `font_size_pt` / `char_spacing_pt`；`None` 表示继承块/形状样式。
- 扩展 `NativeTextBlock` 与 `NativeShape`：可选 `font_family`、`italic`、`runs[]`、`char_spacing_pt`。
- 扩展 `NativePageBlueprint`：`title_font_family` / `subtitle_font_family` / `title_italic` / `subtitle_italic`；`NativeTable.font_family`；`NativeDeckBlueprint.font_family`（作为未指定文本/备注的 deck 级默认，未设置则仍为 Microsoft YaHei）。
- 校验：字体名非空、不含任何 C0/DEL 控制字符（`ord(ch) < 0x20` 或 `0x7f`）且禁止首尾空白；`runs` 非空时 `"".join(run.text) == text`；run 字号遵循 13–200pt；字符间距 -20..200pt；旧 JSON 缺省字段解析为 `None/False/[]`，`to_dict`/`from_dict`/`to_json` roundtrip 一致。
- 适配器渲染：每个 run 写入 latin/ea/cs 三个 `typeface`（显式 family 优先，否则 block/shape/page/deck 默认，最后 Microsoft YaHei）；支持 `b`/`i`/颜色/字号与 OOXML `spc`（1/100 pt）；标题、副标题、文本框、形状文本、表格单元格与 notes 均覆盖。斜体仅在显式 `True` 或 run 显式覆盖时写 `i="1"`/`i="0"`，legacy 默认调用不写 italic 属性（保持旧 XML 兼容）。
- 语义门 `_run_font_ok` 改为校验“latin/ea/cs 三者均存在、彼此一致且与 run 声明一致”，不再把 YaHei 硬编码进语义门。

### 2.2 适配器报告与静态门分工

- `AdapterReport` 新增 `font_families[]`（实测并集，排序），保留旧 `font_family` 字段。
- 静态门与字体策略分工（无中文 prose 正则、无损交接）：适配器在独立副本上把 run typeface 规范化为静态门期望的 YaHei 后运行 `run_gates`，只保留非字体静态检查且任何残留静态问题仍直接阻断；字体族白名单完全由结构化 `GatePolicy.require_font_family` / `allowed_font_families` 对实测 `font_families` 裁决（默认仍为 Microsoft YaHei）。`_analyze_deck` 遍历 slide 文本框、NativeTable 单元格与 notes 全部 run，并在策略检查详情输出 `actual_families_by_source = {"slides", "tables", "notes"}`；`gate_results["static"]` 记录 `font_family_check="delegated_to_require_font_family"` 与 `font_probe_normalized_runs`。`_render_deck` 以 `try/finally` 覆盖初始设置后的全部路径，异常时也恢复调用前全局默认字体（原值空/缺失回退 YaHei）。语义门继续阻断缺失/不一致的 ea/cs 标签。
- 旧默认 YaHei 输出与旧测试不变；显式非 YaHei 蓝图需显式策略（例如 `GatePolicy(allowed_font_families=["Archivo", ...])`），默认策略仍会给出 `policy_failed`。

## 3. 字体策略（GatePolicy / editability / 设计来源）

- 适配器 `GatePolicy` 与设计 `GatePolicy` 新增：
  - `allowed_font_families`：白名单；非空时覆盖 `require_font_family` 的单一值（空列表回退旧行为）。
  - `font_size_mode`：`"projection"`（默认）| `"reading"`。
  - `reading_min_font_pt`：阅读型下限，默认 `9.0`。
- 默认行为：`require_font_family="Microsoft YaHei"` 且接受 YaHei 别名（微软雅黑/UI 等），`font_size_mode="projection"`、`min_font_pt=13.0`。
- 判定与报告：`require_font_family` 检查输出 `allowed_families`、`actual_families`、`fonts`、`violations`；缺失字体（无 latin/ea/cs）或任何不在白名单的字体仍是 violation。`EditabilityReport` 的 policy/checks/fonts 继续走路径脱敏（`<redacted-path>`），适配器报告在 `require_font_family` 中保留 `actual_families_by_source` 分容器证据。
- AESTH-004 hook（不强制改 CLI）：`design_source_allowed_font_families(source)` 与 `design_source_to_gate_policy(source, base_policy=None, **overrides)`，接收 `DesignSource` / `StylePack` / `TemplateTokens` / dict 或带 `allowed/body/display/mono` 属性的 fonts 对象；提炼 `tokens.fonts.allowed`（缺失时回退 body/display/mono）。优先级：`base_policy` < source 推导值 < 显式 `overrides`（caller 传入 `allowed_font_families` 永不被 source 覆盖）。当前内置 stylepack 的 `allowed` 仍是 YaHei 体系，hook 为后续模板/风格包显式字体预留了统一入口。
- `editability_from_adapter_report` 支持白名单、读数 `font_families` 列表/字符串（非空值优先；空列表/空串回退拆分 legacy 逗号拼接 `font_family`）与阅读型下限。

## 4. 阅读型 vs 投影型字号分档

场景口径：

- **投影型（默认）**：会议投屏/大屏；默认全稿下限 13pt、正文 18pt、标题 24pt。旧测试与默认配置不变。
- **阅读型（显式开启）**：设计稿/HTML 原生转写、20×11.25in 等等效大画布；13.5pt 对应 13.333in 画布的约 9pt，仍有可读性，不应按 19.5pt 投影等效下限误判。
- 有效阈值：`font_size_mode="reading"` 时使用 `reading_min_font_pt`；`projection` 时使用 `min_font_pt`。模式必须显式设置，不在默认路径做任何弱化；`to_dict`/`from_dict` roundtrip 保留两个字段，非法 mode 或非正数阈值显式报错。
- 适配器与设计 `GatePolicy` 均实现 `effective_min_font_pt()`；检查详情新增 `limit`（有效阈值）与 `mode`。
- `TypographyConstraints` 新增 `font_size_mode="projection"` 与 `reading_min_font_pt=9.0`，`effective_min_font_pt()` 供 heuristic 使用。结构回退路径与 PPTX 静态门过滤**统一**强制执行全局硬下限 `max(MIN_RUN_SIZE=13, effective_min_font_pt())`（`reading_min_font_pt < 13` 会被 clamp 到 13，不能借 reading 档突破全稿 13pt 硬下限）：9–12.9pt 在两条路径都会被 TYPO002 标记，≥13pt 通过；PPTX 路径的 TYPO002 从 `message`/`evidence`（含结构化 `min_size_pt=`）解析字号后与 clamp 后阈值比较。因此阅读档可把高于 13pt 的投影阈值放宽（如投影 18pt → 阅读 14pt），两条路径 verdict 一致。
- 适配器蓝图的构造校验仍保留 13pt 投影级下限（13.5pt 的 20in NATIVE 画布可直接通过）；本轮只开放门禁策略/评审 profile 的阅读型分档，未放宽蓝图构造下限。
- 可配置示例（自定义 profile JSON，不改内置 5 套默认 profile）：

```json
{
  "typography_constraints": {
    "allowed_fonts": ["Microsoft YaHei", "Archivo", "IBM Plex Sans"],
    "min_font_pt": 18,
    "min_body_pt": 18,
    "min_title_pt": 24,
    "max_font_families": 3,
    "font_size_mode": "reading",
    "reading_min_font_pt": 14.0
  }
}
```

## 5. 圆角修复

- vendored `pptx_kit.add_box`：`radius <= 0` 使用 `MSO_SHAPE.RECTANGLE`（不写 `avLst/adj`）；`radius > 0` 才使用 `ROUNDED_RECTANGLE` 并设置预设调整值。
- MIT `LICENSE` / `NOTICE` / provenance header 保留并补充变更记录（含 AESTH-006）。
- 结构抽取据此不再把 `radius=0` 形状标为圆角，避免 `SLOP004` 空圆角卡片假阳性；`radius>0` 旧行为保持。该修复会改变新生成 PPTX 的直角形状预设（`roundRect` → `rect`），为预期契约变化。

## 6. Heuristic 假阳性校准（不关闭真实检查）

- **标题定位 `_pick_title`**：依据画布高度按比例取标题带（20in 画布不再套用 13.333in 的 1.75in 硬阈值）；过滤顶部 10% 高度内 ≤18pt 的 toprail/kicker 页眉文本；先窄带后宽带，仍要求标题字号显著大于正文中位数，避免把巨大数字/年份当标题。
- **SLOP001**：标题下细线仍保留检测，但排除覆盖 ≥75% 画布宽度的全宽网格线/背景线；局部标题下装饰线仍 fail。
- **SLOP002**：增加结构判定：同一 x/宽度的多条对齐轨道条，或同一 y 行上叠放的进度/数据填充条，视为图表/台账数据条；顶部 12% 高度且 ≤35% 画布宽的 kicker 标记视为页眉 chrome；孤立单条装饰色条仍 fail。
- **VISUAL001/002 深色页**：结构上存在 ≥60% 画布面积且亮度 ≤90 的满版形状时认定深色满版页。仅对**结构识别的**深色页（且 `dark_full_bleed` 标志为 False）应用新放宽：若渲染门因多深色分层/面板导致背景占比不足而误报 `empty_page`，深色页墨迹 ≥5% 抑制 VISUAL001，并抑制留白告警；真实空深色页（墨迹 <5%/0%）仍 fail。既有 `dark_full_bleed=True` 路径保持原契约不变（低墨迹 + empty_page/excess_whitespace 仍报错）；浅色页阈值不变。
- **LAYOUT004 / DENSITY001 密度**：`LayoutConstraints` 新增 `diagram_min_primitives=4` 与 `diagram_density_multiplier=4.0`。非背景、非文本的 shape/line primitive 数达到阈值时，元素/字数上限乘以 multiplier；满版背景不计入 primitive。校准依据 NATIVE-001 B/C（单页最多 50 内容元素、881 字；consulting 16/420 不足以覆盖架构图页）。纯文本堆砌页（0 primitive）仍按原上限 fail；profile 设 `diagram_density_multiplier=1.0` 或提高 `diagram_min_primitives` 可收紧/关闭放宽；`LayoutConstraints.from_dict`/`to_dict` roundtrip 校验范围 1..10。
- **TYPO001 / TYPO002 的 profile 兼容**：heuristic 在 PPTX 路径按 profile `allowed_fonts` 过滤静态门旧 YaHei-only TYPO001，但抑制收窄到**具体 finding**：从 gate finding 的 `-> {fonts}` 后缀解析 offending font names（解析失败保留），仅当这些字体均为该页结构实测字体且都在允许清单内才抑制；空观测、混合/未知字体、以及 chart/graphic-frame/master/layout 等结构未提取容器的 risky 字体会保留 TYPO001。notes/table 等结构未完整覆盖的容器字体合规由 `evaluate_editability` / adapter policy 代理（`actual_families_by_source` 报告）。阅读型 profile 下 TYPO002 按 `message`/`evidence` 中的字号（含结构化 `min_size_pt=`）与 `max(MIN_RUN_SIZE, effective reading_min)` 比较过滤；默认 profile 仍保持 YaHei + 13pt + 正文 18pt。

## 7. 本地 NATIVE-001 验证证据（不提交私有内容）

使用本地 NATIVE-001 的 B/C 原生稿与渲染图、以及 blueprint JSON 的临时副本验证（未提交任何私有内容或资产）：

| 验证项 | 调整前（NATIVE_REPORT） | 调整后（AESTH-006） |
| --- | --- | --- |
| B heuristic（consulting，含渲染） | fail 64.0；LAYOUT004×13、DENSITY001×10，红线 LAYOUT004 | `needs_human` 100.0；findings 0，红线 0 |
| C heuristic（consulting，含渲染） | fail 45.2；SLOP001×5、SLOP002×1、VISUAL001×1、HIER002/003/004、LAYOUT004×14、DENSITY001×13，红线 4 类 | `needs_human` 98.6；仅 TYPO004 P9（正文最大 17.25pt < 18pt），红线 0；SLOP/VISUAL/HIER/LAYOUT/DENSITY 误报均消失 |
| C heuristic（自定义 reading profile：`font_size_mode=reading, min_body_pt=13, min_title_pt=20`） | — | `needs_human` 100.0；findings 0 |
| B blueprint 重建（临时设置 deck `font_family="Archivo"`，policy 允许 Archivo） | — | 14 页、669/669 native（100%）、实测字体 Archivo、`fonts_missing_ea_cs=0`、OOXML ok；静态门字体归一化探针通过（normalized runs=563，`font_family_check=delegated_to_require_font_family`）；preset 仅 rect×575/line×94（无 roundRect） |
| C blueprint 重建（同上） | — | 14 页、1317/1318 native（99.92%，1 张 raster 图片）、实测字体 Archivo、`fonts_missing_ea_cs=0`、OOXML ok；静态门字体归一化探针通过（normalized runs=591）；preset 仅 rect×1079/line×239（无 roundRect） |
| B/C 重建稿结构 heuristic（reading profile，`allowed_fonts=["Archivo"]`） | — | 两稿 findings 均为 0（无 SLOP/HIER/LAYOUT/DENSITY/TYPO 误报） |
| 显式字体/富文本/斜体/spc 回归 | — | 新测试验证 Archivo / IBM Plex Sans / IBM Plex Mono / Newsreader 写入 latin/ea/cs、`i="1"`、`b="1"`、`spc="50"/"150"`、notes 字体、表格字体与 OOXML 合法 |
| radius=0 回归 | 旧实现输出 ROUNDED_RECTANGLE adj=0 | `add_box(radius=0)` 输出 `RECTANGLE`/`rect` 且无 `avLst`；`radius>0` 输出 `roundRect` 带 adj 值；结构提取不误报空圆角卡片 |

## 8. 风险与边界

- 显式字体只写 OOXML 字体名，不打包字体文件；查看端缺字体时仍可能回退。适配器静态门旧的 YaHei-only 字体检查由策略接管，调用方需为显式字体提供 `allowed_font_families`（或设计来源 hook 生成的 policy）；默认策略仍拒绝非 YaHei。
- 阅读型字号的 `reading_min_font_pt` 独立于 `min_font_pt`，必须显式设置 `font_size_mode="reading"`；默认投影型与蓝图 13pt 构造下限不变，不存在静默弱化。
- 深色页启发式依赖结构中的满版深色形状（适配器生成的背景即满版形状）或调用方提供 `dark_full_bleed=True`；仅有主题背景色而无满版形状的第三方 PPTX 仍以渲染门结果为准（可能残留误报，需补结构或渲染特征）。
- 数据条判定基于对齐/叠放几何；孤立的真实装饰条仍会失败，但 ≥3 条对齐的非数据装饰条可能被误当作数据条。密度放宽依赖 ≥4 个非背景图元；纯装饰线条较多但内容过载的页面可能被放宽，可把 `diagram_density_multiplier` 设为 1.0 或提高 `diagram_min_primitives` 收紧。
- Heuristic 仍是确定性结构/渲染指标检查，不替代多模态逐页回看与人工最终视觉确认；深色页阈值 5% 来自 NATIVE-001 深色页最低 11.5% 墨迹的保守分档，后续真实语料需再标定。

## 9. 验证命令

```bash
pptforge doctor
python3 -m ruff check src tests
python3 -m mypy src
python3 -m pytest
pptforge build examples/sample_spec.yaml -o /tmp/check.pptx
```

干净 venv：`uv venv /home/10053917/civenv-aesth006` + `uv pip install -e '.[dev]'` 后在 Part 2 分支上运行 ruff / mypy / pytest 全绿：867 tests passed（Part 1 `tests/test_aesth006_adapter_fidelity.py` 16 tests + Part 2 `tests/test_aesth006_native_fidelity.py` 16 tests，合计 32 个 AESTH-006 新测试，覆盖原 #161 全部语义与评审回归；无 skip、无新增依赖）。
