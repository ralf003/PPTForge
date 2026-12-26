# 原生适配器保真与圆角修复（AESTH-006a）

- 日期：2026-12-26
- 分支：`agent/aesth006a-adapter-fidelity-20261226-0810`
- 基线：`origin/main` `c90735a7`（NATIVE-001 / AESTH-001..004 已合）
- 范围：`src/pptforge/adapters/**`、`tests/test_aesth006_adapter_fidelity.py`、本文件；不改 `design/editability.py` / `critics.py` / `models.py`（由 stacked Part 2 承接），不改 `cli.py` / `html_native.py` / 旧测试 / 依赖 / C0 / 私有资产。

## 1. 结论

NATIVE-001 暴露的原生字体/富文本/圆角保真问题在适配器层收敛：

1. 蓝图与 SlideForge 适配器支持显式字体族、per-run 富文本、斜体与字符间距；旧默认仍为 Microsoft YaHei。
2. 字体门禁支持可配置白名单（`allowed_font_families`），默认仍要求 YaHei；报告实测 `font_families` / `actual_families`。
3. vendored `add_box` 在 `radius <= 0` 时输出纯 `RECTANGLE`，不再以 `ROUNDED_RECTANGLE adj=0` 冒充直角。
4. GatePolicy 增加显式阅读型 vs 投影型字号字段；默认投影型与旧阈值不变，为 Part 2 的设计门禁/profile 提供契约基础。

## 2. 蓝图字体与富文本契约（向后兼容）

- 新增 `NativeTextRun`：`text` + 可选 `bold` / `italic` / `color` / `font_family` / `font_size_pt` / `char_spacing_pt`；`None` 表示继承块/形状样式。
- 扩展 `NativeTextBlock` 与 `NativeShape`：可选 `font_family`、`italic`、`runs[]`、`char_spacing_pt`。
- 扩展 `NativePageBlueprint`：`title_font_family` / `subtitle_font_family` / `title_italic` / `subtitle_italic`；`NativeTable.font_family`；`NativeDeckBlueprint.font_family`（作为未指定文本/备注的 deck 级默认，未设置则回退 Microsoft YaHei）。
- 校验：字体名非空、不含任何 C0/DEL 控制字符（`ord(ch) < 0x20` 或 `0x7f`）且禁止首尾空白；`runs` 非空时 `"".join(run.text) == text`；run 字号 13–200pt；字符间距 -20..200pt；旧 JSON 缺省字段解析为 `None/False/[]`，`to_dict` / `from_dict` / `to_json` roundtrip 一致。
- 适配器渲染：每个 run 写入 latin/ea/cs 三个 `typeface`（显式 family 优先，再按 shape/block/page/deck 默认，最后 Microsoft YaHei）；支持 `b` / `i` / 颜色 / 字号与 OOXML `spc`（1/100 pt）；覆盖标题、副标题、文本框、形状文本、表格单元格与 notes。斜体仅在显式 `True` 或 run 显式覆盖时写 `i="1"`/`i="0"`，legacy 默认调用不写 italic 属性（不再新增 `i="0"`，保持旧 XML 兼容）。
- 语义门 `_run_font_ok` 校验“latin/ea/cs 三者均存在、彼此一致且与 run 声明一致”，不再把 YaHei 硬编码进语义门。

## 3. 字体策略与报告（适配器层）

- 适配器 `GatePolicy` 新增：
  - `allowed_font_families`：白名单；非空时覆盖 `require_font_family` 单一值（空列表回退旧行为，接受 YaHei 别名）。
  - `font_size_mode`：`"projection"`（默认）| `"reading"`；`reading_min_font_pt` 默认 `9.0`；`effective_min_font_pt()` 返回有效下限。
- `AdapterReport` 新增 `font_families[]`（实测并集，排序），保留旧 `font_family` 字段。
- 静态门与字体策略分工（无中文 prose 正则、无损交接）：适配器在独立副本上把 run typeface 规范化为静态门期望的 YaHei 后运行 `run_gates`，只保留非字体静态检查（越界/溢出/重叠/对比度/字号）且任何残留静态问题仍直接阻断；字体族白名单完全由结构化 `GatePolicy.require_font_family` 对实测 `font_families` 裁决。`_analyze_deck` 遍历 slide 文本框、NativeTable 单元格与 notes 全部 run，并在 `GatePolicy` 检查详情输出 `actual_families_by_source = {"slides": [...], "tables": [...], "notes": [...]}`；`gate_results["static"]` 记录 `font_family_check="delegated_to_require_font_family"` 与 `font_probe_normalized_runs`。表格/备注中唯一的非法字体会被策略拒绝，合法白名单通过，非字体静态问题仍阻断。语义门继续阻断缺失/不一致的 ea/cs。默认策略仍为 YaHei；显式非 YaHei 蓝图需显式策略（如 `GatePolicy(allowed_font_families=["Archivo", ...])`），否则给出 `policy_failed`。
- 适配器 `min_font_pt` 检查详情新增 `limit`（有效阈值）与 `mode`；默认投影型 `min_font_pt=13.0` 不变。阅读型字号场景口径与 DesignProfile 配置见 stacked Part 2 文档 `docs/design/native-fidelity-and-gates.md`。
- `_render_deck` 以 `try/finally` 包裹设置全局默认字体后的全部渲染路径，无论成功或异常都恢复调用前默认字体（原值为空/缺失时回退 Microsoft YaHei），避免跨调用/跨测试状态泄漏。

## 4. 圆角修复

- vendored `pptx_kit.add_box`：`radius <= 0` 使用 `MSO_SHAPE.RECTANGLE`（不写 `avLst/adj`）；`radius > 0` 才使用 `ROUNDED_RECTANGLE` 并设置预设调整值。
- MIT `LICENSE` / `NOTICE` / provenance header 保留并补充变更记录（含 AESTH-006）。
- 新生成直角形状预设由 `roundRect` 变为 `rect`，为预期契约变化；`radius>0` 旧行为保持。

## 5. 验证证据

- 干净 venv `/home/10053917/civenv-aesth006`（`uv pip install -e '.[dev]'`）：`ruff` / `mypy` / `pytest` 全绿；`tests/test_aesth006_adapter_fidelity.py` 16 tests，无 skip。
- 显式字体/富文本回归：Archivo / IBM Plex Sans / IBM Plex Mono / Newsreader 写入 latin/ea/cs，斜体 `i="1"`、粗体 `b="1"`、字符间距 `spc="50"/"150"`、notes/表格字体与 OOXML 合法；默认蓝图仍全量 Microsoft YaHei 且无新增 italic 属性。
- 评审回归：渲染异常路径恢复全局默认字体（旧值/空值）；NativeTable 单元格与 notes 的非法/合法字体分别被策略拒绝/允许且按来源报告；非字体静态问题（对比度）仍阻断；字体名拒绝 C0/DEL 控制字符与首尾空白；`add_text` legacy 不写 italic、显式 `italic=True/False` 写 `i="1"/"0"`。
- radius=0 回归：`add_box(radius=0)` 输出 `RECTANGLE`/`rect` 无 `avLst`；`radius>0` 输出 `roundRect` 带 adj 值。
- 本地 NATIVE-001 B/C blueprint JSON 临时设置 deck `font_family="Archivo"` + 白名单策略重建（私有内容未提交）：
  - B：14 页、669/669 native（100%）、实测字体 Archivo、`fonts_missing_ea_cs=0`、OOXML ok、静态门字体条目 549 移交策略、preset 仅 rect×575/line×94（无 roundRect）。
  - C：14 页、1317/1318 native（99.92%，1 张原始 raster 图片）、实测字体 Archivo、`fonts_missing_ea_cs=0`、OOXML ok、静态门字体条目 577 移交策略、preset 仅 rect×1079/line×239（无 roundRect）。

## 6. 边界与风险（Part 1）

- 显式字体只写 OOXML 字体名，不打包字体；非 YaHei 需显式提供白名单策略，默认仍拒绝。
- 蓝图构造仍保留 13pt 投影级下限；阅读型分档仅在门禁策略层，默认投影型不变。
- Part 1 不包含 `design/editability.py` 的 `evaluate_editability` / adapter hook / DesignProfile / heuristic 校准；这些由 stacked Part 2 在 Part 1 之上补齐，合起来覆盖原 AESTH-006 功能与验证。

## 7. 验证命令

```bash
pptforge doctor
python3 -m ruff check src tests
python3 -m mypy src
python3 -m pytest
pptforge build examples/sample_spec.yaml -o /tmp/check.pptx
```
