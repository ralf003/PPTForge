# Refine v1 E2E 验收说明（RF-010）

- 测试：`tests/test_refine_e2e.py`（无 `skipif`；按渲染器可用性分支断言，避免 trusted tests 把 skipped 判失败）。
- 覆盖的黄金场景：
  1. **verbatim CLI 交付包**：`pptforge refine transform --out-dir` 产出 `optimized.pptx` / `report.json` / `content-map.json`；静态门（`run_gates`）与 OOXML 包门（`validate_pptx_package`）通过；theme/master/layout 继承；notes 迁移；unsupported 对象显式登记；源 sha256 不变。
  2. **模板优先与等比缩放**：16:9 源 → 4:3 模板，统一缩放 0.75 + 垂直居中偏移 0.9375in，theme 来自模板，图片宽高比保持。
  3. **溢出页拆页**：`plan_deck` 生成 split（目标页 [1,2]）→ `transform_deck` 输出 2 页且源文本全覆盖、notes 仅首页、无静默截断。
  4. **normalize 确认与保护**：`normalize_ir` 未确认时 `needs_confirmation`、确认后 `confirmed`；before/after 精确；IR 不被修改；数字 `12.5%`、中文引号片段、`protected_terms`（`AI  Agent`）原样保留。
  5. **真实渲染与视觉门**：`--preview` 用 soffice + pdftoppm 渲染 before/after PNG；after 页按 content 阈值（墨迹 ≥15%、最大空白块 ≤28%）通过 `run_visual_gates`；渲染器缺失时断言返回 2 且不写产物。
  6. **失败路径**：缺模板 / 单元素超容量（`needs_user`）返回 2，不产生半成品，源不变。
- 真实渲染边界：本机 LibreOffice 7.3.3.2 + CJK 字体（Noto/文泉驿/思源黑体，**无微软雅黑**，字形回退）；渲染视觉门不等同于 PowerPoint 最终确认。
- 已知未覆盖：
  - RF-009 `rewrite`（LLM，需依赖授权）。
  - `normalize` 结果的"确认后应用"尚未接入 `transform`（当前 `normalize_ir` 产出建议/确认报告）。
- 复现：
  ```bash
  uv venv /tmp/civenv && VIRTUAL_ENV=/tmp/civenv uv pip install -e '.[dev]'
  /tmp/civenv/bin/pytest -q tests/test_refine_e2e.py
  ```
