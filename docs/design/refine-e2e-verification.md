# Refine v1 E2E 验收说明（RF-010）

- 测试：`tests/test_refine_e2e.py`（无 `skipif`；按渲染器可用性分支断言，避免 trusted tests 把 skipped 判失败）。
- 覆盖的黄金场景：
  1. **verbatim CLI 交付包**：`pptforge refine transform --out-dir` 产出 `optimized.pptx` / `report.json` / `content-map.json`；静态门（`run_gates`）与 OOXML 包门（`validate_pptx_package`）通过；theme/master/layout 继承；notes 迁移；unsupported 对象显式登记；源 sha256 不变。
  2. **模板优先与等比缩放**：16:9 源 → 4:3 模板，统一缩放 0.75 + 垂直居中偏移 0.9375in，theme 来自模板，图片宽高比保持。
  3. (**已知缺口，不在本测试中断言**) 文本元素级超容量（ST005）的自动拆页：当前 `plan_deck` 对多元素溢出页会做元素级 split，`transform_deck` 会把元素分到两页，但**不拆分单个超长文本元素本身**，溢出仍在；本 e2e 不把该场景断言为"成功"，留待后续卡实现段/句级文本拆分（见 `docs/overnight/BLOCKED-refine.md` 已知缺口）。纯单元素超容量的 `needs_user` 契约由 `test_e2e_failure_paths_leave_no_partial_delivery` 覆盖。
  4. **normalize 确认与保护**：`normalize_ir` 未确认时 `needs_confirmation`、确认后 `confirmed`；before/after 精确；IR 不被修改；数字 `12.5%`、中文引号片段、`protected_terms`（`AI  Agent`）原样保留。
  5. **视觉门阈值（hermetic）**：用确定性合成 PNG 在 content 阈值（墨迹≥15%、最大空白块≤28%）下断言 `run_visual_gates` 通过，不依赖本机字体/LibreOffice 版本。
  5b. **真实渲染（非 hermetic 分支）**：`--preview` 若渲染成功（rc=0）断言 before/after 各 2 张 PNG 且有 2 页视觉分析；若渲染失败/缺失（rc=2）断言 stderr 含"错误"且不写任何交付物；不因 `which` 探测而假设成功。
  6. **失败路径**：缺模板 / 单元素超容量（`needs_user`）返回 2；断言输出目录无任何交付物（optimized.pptx/report.json/content-map.json/preview-*），stderr 含"需人工确认"/"仅单个内容元素超容量"，且 `plan_deck` 的 page.needs_user 记录该原因；源不变。
- 真实渲染边界：本机 LibreOffice 7.3.3.2 + CJK 字体（Noto/文泉驿/思源黑体，**无微软雅黑**，字形回退）；渲染视觉门不等同于 PowerPoint 最终确认。
- 已知未覆盖：
  - RF-009 `rewrite`（LLM，需依赖授权）。
  - `normalize` 结果的"确认后应用"尚未接入 `transform`（当前 `normalize_ir` 产出建议/确认报告）。
- 复现：
  ```bash
  uv venv /tmp/civenv && VIRTUAL_ENV=/tmp/civenv uv pip install -e '.[dev]'
  /tmp/civenv/bin/pytest -q tests/test_refine_e2e.py
  ```
