# PPTForge 解决方案与实现设计（双场景）

状态：v1 草案（2026-12-24）
关联：`docs/design/product/requirements.md`、`delivery-plan.md`

## 1. 总体架构：一条确定性底座，两条产品流水线

```
                      ┌────────────────────── 公共底座 ──────────────────────┐
输入（PPTX / 文档素材） │ Models(Deck/Page) → 确定性引擎(骨架/主题/渲染) → 门禁   │
                      │ （静态 ST*/OOXML/视觉 VS*）→ 渲染预览/回看 → 交付包/报告   │
                      └───────▲───────────────────────────────────▲──────────┘
                              │                                   │
                 ┌────────────┴────────────┐      ┌───────────────┴──────────────┐
                 │ A. Refine Optimize 流水线 │      │ B. Document→Deck 流水线       │
                 │ extract IR → diagnose    │      │ ingest → DocumentContent     │
                 │ → plan(preserve/optimize)│      │ → Director(DeckBrief)        │
                 │ → transform → verify     │      │ → Researcher(证据/保护字段)    │
                 └──────────────────────────┘      │ → Designer(骨架) → Engine →  │
                                                   │ Reviewer → verify → 交付包    │
                                                   └──────────────────────────────┘
```

设计原则（沿用并强化现有架构）：

- **语义与坐标分离**：模型只产出语义/骨架选择；坐标由 `engine/skeletons.py` 确定性推导。
- **确定性优先**：同一输入同输出；LLM 仅在受 schema 约束的规划/证据/设计层，离线 Replay 可回归。
- **不静默降级**：不支持对象、未知骨架、超容量无法安全处理、门禁失败全部显式报告/阻断。
- **原生可编辑 + 主题继承**：python-pptx 隔离在 RenderBackend；视觉常量来自 `theme.py`。
- **证据化交付**：每次交付有报告/映射/预览/可复现命令；失败路径不产出假成功产物。

## 2. 场景 A：Refine 优化已有 PPT

### 2.1 现状与改造点

当前 Refine v1：`extract`（IR）→ `diagnose` → `plan` → `transform`；`plan` 以保真（layout/preserve）为主，模板缺失才回退骨架；RF-019/RF-023 已补齐显式与 `p:style` AUTO_SHAPE 保真，RF-021/RF-023/RF-026 已提供 opt-in optimize（`--strategy optimize [--preserve-theme-shapes]`，默认仍 `preserve`），RF-022 提供 opt-in `--verify-quality`；原生表格/图表/图片内容页 optimize 仍待 RF-027（在途）。

### 2.2 保真完整（RF-019 / RF-020）

1. **IR 扩展**（`refine/ir.py` + `extract.py`）：
   - 支持形状：`AUTO_SHAPE`（`shape_type`/预设几何）、连接线/线条（起止点/箭头）、组合内子形状（已有 group 展开）；每元素保存 name、bbox、旋转、z-order、文本（含 runs）、填充（solid/无/渐变降级策略）、线条（color/width/dash）、圆角/调整值（若可稳定映射）、alt 文本。
   - 主题/母版/版式引用（已有 TemplateBase/模板 profile）；媒体与备注（已有）。
   - 不支持的复杂特性（SmartArt/OLE/3D/动画）保持 `kind=other` 显式 RD002，不静默丢。
2. **transform 重建**：`transform._place_element` 增加 `autoshape`/`line` 分支；坐标经 `_scaled_box` 跨画布缩放；颜色/字体走显式 token 或 theme scheme；文本形状复用 text 渲染；纯装饰形状按 z-order 放回。
3. **验证**：对 `sample.pptx`、真实手工坏稿重建，`preserved ≥ 99%`（AUTO_SHAPE 计入 preserved），真实渲染视觉门通过（`docs/design/render-verification.md` 重跑 §2/§3）。

### 2.3 优化/重设计（RF-021）

在 `refine/plan.py`/`transform.py` 增 **优化策略**（默认 `preserve`，`optimize` 为显式 opt-in；已由 RF-021/RF-023/RF-026 实现）：

- **输入**：`RefinePlan` 增加页级 `strategy: preserve|redesign`、`theme`/`layout`/`skeleton` 选择与理由；`PlanPage` 已有 layout/skeleton 字段可扩展。
- **诊断驱动选择**（确定性规则，可审计）：
  - 页面不存在可用布局、乱排/越界/重叠/小字/高空白/风格不一致 → `redesign`；
  - 内容结构匹配骨架语义（`track/stat/topology/table/chart/split/hero`）→ 选择骨架重排；用模板/主题 token 统一字体/色板/间距；
  - 内容不足/无结构元素 → 保留/重排最小干预，避免把优质原稿改坏。
- **语义保真约束**：
  - 数字/引号/专有术语保护（复用 `normalize`/`rewrite` 的保护 token 机制）；表格/图表数据不被改写；
  - 图片可重排裁剪（`hero/split` 需合法图片，缺失显式 needs_user）；
  - 备注迁移到新页 note；变更逐项写入 report（前后位置/版式/颜色/文本保护证据）。
- **不静默降级**：无法确定语义映射的复杂页显式 `needs_user` 或保持 `preserve`（记录理由），不强行套骨架。
- **CLI**：`pptforge refine plan/transform` 增 `--strategy preserve|optimize`（默认 `optimize` 由产品确认后切换；过渡期以兼容旧断言为准，新参数显式启用）。

### 2.4 交付级验证（RF-022）

- `transform` 交付前执行：静态门 `run_gates` → OOXML `validate_pptx_package` → 渲染预览（soffice/pdftoppm，若环境可用）→ 视觉门 `run_visual_gates`（按页 role）。
- 结果写入 `report.json`（`quality` 段：各门状态/指标/失败原因）；任一硬门失败：不写 `optimized.pptx` 或明确标记阻断（策略与 transform 一致：失败不产出假成功；staging + 回滚）。
- 渲染环境缺失：显式 `quality.render=unavailable`（不冒充通过）；报告与 CLI 提示“待渲染验证”。

## 3. 场景 B：文档素材 → 新 PPT

### 3.1 摄取层（GEN-001）

新增 `src/pptforge/io/ingest.py`（或 `connectors/ingest.py`）：

- `DocumentContent`（dataclass/Pydantic）：`source_path`、`sha256`、`format`、`sections[{title, paragraphs, tables, images, locator}]`、`metadata`、`warnings`。
- 解析器（优先标准库/已装工具，避免 C0 依赖）：
  - `md`/`txt`：标准库（标题层级、段落、代码/列表降级为段落；表格可按 Markdown 管道解析基础二维表）；
  - `docx`：zipfile + xml.etree 读 `word/document.xml`（段落/标题/表格/图片引用）；损坏/加密显式报错；
  - `pdf`：`pdftotext -layout`（poppler 已装）；若缺失给出安装提示/可降级错误；不引入新 Python 包；
  - 可选后续：`.pptx` 素材（复用 `refine.extract` IR）。
- 安全：文本长度/zip 大小/路径校验；提取的文本视为不可信输入（prompt sanitize，防间接注入）。

### 3.2 规划与证据层（GEN-002/003）

复用/扩展 `roles/`：
- `Director`：输入主题/topic + `DocumentContent` 摘要 → `DeckBrief`（已有 `roles/schemas.py`），扩展 `source_refs`/页型结构（cover/section/content/summary）与 `skeleton` 建议；离线 Replay 可注入。
- `Researcher`：从素材段落构建 `ClaimCard`（claim/support/evidence），产出 `ProvenanceMap`（claim→来源段落/定位、数字/引用保护、gap 列表）。
- 离线确定性 fallback：无 LLM 时可用规则抽取（标题/段落分组/表格/数字）生成基础 `DeckBrief`，保证可测试与可复现；live LLM 通过 `PPTFORGE_LLM_*`（已有 `roles/llm.py`）。
- `Designer`：按 `DeckPagePlan`/ResearchBrief 产 `Page`（骨架选择规则已有）；表格/图表从素材提取（数字表/类别序列）传入 `Page.table`/`Page.chart`；每页 `note` 写证据/来源/gap。

### 3.3 出片与验证（GEN-002/004/006）

- CLI：`pptforge plan --from <doc> [--out brief.json]`（冻结大纲）、`pptforge generate --from <doc> --out deck.pptx [--report ...] [--preview-dir ...]`；保留 `--topic` 兼容；Replay/离线优先。
- Engine 现有 `build` 链路复用（`Deck` → renderer → gates）；生成后：Reviewer（确定性 `RV*`）+ 静态门/OOXML + 渲染预览/视觉门（若环境可用；缺失显式标注）。
- 交付包：`deck.pptx`、`brief.json`（大纲/骨架）、`evidence.json`（来源/保护字段/gap）、`report.json`（门禁/覆盖/渲染指标）、预览（可选）。
- `inspect`/`mcp`：README 已声明但 origin/main 缺失；RF-016 先校正文档，后续按 WIP triage 决定移植（本地 stale main 有草稿 `cli.py`、`io/inspect.py`、`connectors/mcp.py`、`io/edit.py`，需在 origin/main 上重做/验证，不直接拷未审代码）。

## 4. 复用与依赖决策

- 复用：`engine/`（shapes/skeletons/renderer/fonts/theme_xml/verify/preview）、`gates/`（checks/ooxml/visual）、`roles/`（director/researcher/designer/reviewer/llm/pipeline/schemas）、`refine/`（IR/extract/ooxml/plan/transform/normalize/rewrite/text_split/template）、`cli.py`/`models.py`/`theme.py`。
- 依赖：保持标准库优先；docx 用 zip+xml、pdf 用已装 `pdftotext`、无新 Python 增量依赖；若后续需要 PDF 文本库/图标库/SVG 渲染，走 C0 审批（同步 `pyproject.toml` + 冷却期/CVE/license 检查）。
- C0 待授权批处理：CI 安装 fonts-noto-cjk、Open XML SDK schema 接线、CI workflow 修复（PR #121 已合并；workflow 迁移见 `docs/status.md`：#1297 期间旧 inline workflows 临时生效，#149 为 draft C0 未合并；字体/schema 仍 `blocked_root`）。

## 5. 测试与证据架构

- `tests/test_product_*` / 现有测试扩展：摄取解析、DeckBrief/证据、CLI 端到端（Replay）、Refine autoshape/optimize、门禁/错误路径。
- 黄金语料：`examples/product/`（md/txt/docx/pdf 素材、坏稿 pptx、模板）；真实渲染验证脚本化命令记录到 `docs/design/render-verification.md` 或 `docs/reviews/`。
- 指标看板：`docs/status.md`（真实性单一来源）+ `docs/design/product/metrics.md`（交付达标率/保真率/耗时/验收评分）。
