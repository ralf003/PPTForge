# Refine v1 架构方案与决策（R2 产出）

> RIPER-5：**R2 Innovate**（方案论证、红队与 ADR）。基于 [R1 调研](../research/README.md) 与用户已确认决策，冻结 Refine v1 方案，供 R3 拆解执行。  
> 不修改生产代码；本文件记录候选方案、评分/拒绝理由、红队风险与选定架构。

## 1. 已确认约束（来自用户）

- Refine 先行；v1 模式为**提取现有 PPTX 内容后重新生成优化稿**，源文件只读；
- 内容三档可配置：`verbatim`（默认）/`normalize`/`rewrite`；
- 视觉基座：用户传模板 → 用用户模板；未传 → 基于源 PPTX 主题/模板完善；
- 继承粒度：**主题 + 母版 + 版式整体继承**（theme1.xml + slideMaster + slideLayouts + 字体/配色/背景/占位符）；无法匹配时回退 PPTForge 骨架 + 同一主题 token 并报告；
- Refine v1 首期核心闭环：模板/母版/版式继承 + 只读诊断 + 版式/可读性修复 + 内容保真/覆盖/diff 报告 + 三档内容策略；
- 后置：多文件合并、截图/图片图表逆向提取、局部页/元素级编辑、讲稿/时长优化、原位保真编辑。

## 2. 候选方案对比（R2）

| 方案 | 描述 | 模板/母版/版式继承 | 内容保真与覆盖 | 可验证性/复杂度 | 结论 |
| --- | --- | --- | --- | --- | --- |
| **A 模板基底 + 提取重构（选定）** | 以模板（或源稿）`Presentation` 为基底，OOXML 清除旧页保留 theme/master/layout；抽取内容 IR；按模板版式/占位符优先匹配重排，无法匹配回退 PPTForge 骨架+同 token；生成新 PPTX + 覆盖/diff/模板报告 | 强：theme/master/layout/占位符整体保留 | 强：源元素→输出映射/覆盖报告；三档策略可控 | 中高：需薄 OOXML 层、版式匹配、内容映射，但可分层测试 | **选定** |
| B 新建 Presentation + 复制主题 token | 新建 PPTX，仅复制主题色/字体/背景 token 到默认主题，布局全部用 PPTForge 骨架 | 弱：母版/版式/占位符不保留 | 中：需自建覆盖映射 | 低：实现简单 | 拒绝：违反用户“主题+母版+版式整体继承”要求 |
| C 模板占位符克隆/替换 | 克隆模板/源稿页面，占位符内替换内容并局部调整；非占位符复杂页难处理 | 最强（接近原模板观感） | 中：非占位符对象易丢/错位 | 高：placeholder 语义/复杂布局/克隆页限制 | 拒绝（v1）：依赖模板库与复杂页面适配，首期风险高；列入后续评估 |
| D 原位保真编辑 | 直接在源页修改字号/位置/样式，不重建 | 强（保留所有原对象） | 最强（文本/对象改动最小） | 高：与“提取后重新生成优化稿”方向不一致；版式重排能力弱 | 拒绝（v1）：用户已选提取重构；后续可作为可选模式 |

**评分维度（R2 红队确认）**：用户效果、模板继承保真、内容保真/覆盖、可验证性、可维护/可扩展、开源复用/许可、风险/复杂度。方案 A 在满足用户确认的继承/保真/可验证核心上最优，风险可通过分层测试与回退机制控制。

## 3. 选定架构（ADR-Refine-0001）

### 3.1 数据流

```text
RefineRequest(source.pptx, template?.pptx/.potx, content_mode, goals)
   │
   ├─ Ingest(Source) ──► SourceDeck 结构清单 + checksum（源只读）
   ├─ Ingest(Template) ─► TemplateProfile(theme/master/layout/placeholders)
   │      无模板：TemplateProfile ← 源稿 theme/master/layout；失败回退 default theme + 标记
   │
   ├─ Extract ─────────► ContentIR（页/文本/run属性/表格/图表数据/图片媒体/notes/unknown）
   ├─ Diagnose ────────► RefineFindings（只读：结构/版式/字体/对比度/溢出/重叠/空白/不支持对象/结构重复）
   ├─ Plan ────────────► RefinePlan（页级映射/拆页/合并/骨架或模板版式/内容模式操作/需确认项）
   └─ Transform ───────► optimized.pptx（模板基底保留 theme/master/layout；新页原生可编辑）
            │             + content-map.json + before/after 预览
            └─ Verify ──► L0–L4 门禁 + 内容覆盖/差异 + 模板合规 + 报告（JSON/MD）+ 回滚指引
```

### 3.2 关键技术决策

1. **模板基底实现**：以 `Presentation(template_or_source)` 创建基底，使用薄 OOXML 适配器清空 `p:sldIdLst` 并清理对应关系（Spike 已验证 theme/master/11 layouts 保留；Open XML SDK 校验通过）；新页优先从模板 `slideLayouts` 创建并匹配占位符，无法匹配则使用 PPTForge 骨架 + 从模板 theme 提取的 token 渲染，并记录回退原因。
2. **渲染器改造边界**：保留现有 `Renderer` 作为默认新建渲染路径；新增模板渲染适配层（允许基于既有 `Presentation` 和主题 profile 添加页/样式），不改动现有仅构建新稿的行为；公共接口变更走 ADR/测试。
3. **内容 IR**：使用独立 `refine/` 包（`ir.py`/`ingest.py`/`diagnose.py`/`plan.py`/`transform.py`/`verify.py`/`report.py`），与既有生成 `models.Page` 兼容映射而非混用；IR 使用标准库 dataclass + 显式 `validate()`/JSON 序列化，**v1 核心不新增运行时依赖**（避免 C0/pyproject 阻塞）；LLM `rewrite` 的 Pydantic/Instructor 接入单独走 C0/root 审批或标准库 schema 适配。
4. **内容三档**：
   - `verbatim`：只做结构/骨架/版式重排、拆页；原文/原数据/notes 字符串不变；建立 `source element -> output element` 覆盖映射，禁止 `dropped`（装不下拆页，无法表达标 `needs_user`/`unsupported`）；
   - `normalize`：确定性规则修正 +可审阅 diff；每个文本变更记录 before/after/reason；需确认选项（`--confirm-diff`/plan 审批）；
   - `rewrite`：LLM 结构化改写（LLMBackend 协议，Replay 可测），必须保护数字/术语/引用、保留来源映射、逐项 diff 与人工确认，不能覆盖受保护字段；未确认不得标记完成交付。
5. **模板/源对象保真**：
   - 原生 table/chart 数据抽取后重建为原生可编辑对象；图片/媒体从包中提取并在允许时复用；
   - notes 迁移到新页 notes；
   - group 递归/展平并可报告；SmartArt/动画/切换/视频/OLE/图片型图表等迁移不了的对象进入 `unsupported` 清单；
   - 输出前必跑 Open XML SDK + 静态门 + 真实渲染视觉门 + before/after 对比。
6. **模板/依赖选型**：评估了 `pptx-templatex`/`autopptx`/`pptx-template`/`pptx-slide-copier`、`PptxGenJS`、`python-pptx`、Open XML SDK、LibreOffice/poppler、Pydantic/Instructor。v1 基于 `python-pptx` + 薄 OOXML（Spike 证据）实现模板基底/提取重构；模板占位符克隆、Instructor 等在后续按 R2/许可/需求评估后引入；不引入 GPL/AGPL 源码。

### 3.3 红队视角风险与缓解（与 R1 风险登记册对应）

- **不可迁移对象丢失**：所有不支持/失败项必须进入报告并阻止“无警告 verbatim 完成”；覆盖映射必须对比源元素总数；
- **模板版式匹配错位**：模板 layout 匹配采用显式策略（占位符类型/数量/布局名），匹配失败回退并报告，不硬套；
- **OOXML 操作损坏文件**：所有删除/新增/关系操作用合成夹具 + Open XML SDK + LibreOffice 渲染双重测试；不直接修改源文件；
- **rewrite 幻觉/擅改**：默认 verbatim；rewrite 保护数字/术语/引用并需要 diff/人工确认；无法验证时拒绝交付；
- **字体/渲染/CI**：缺 CJK 字体时不得把渲染结果当有效视觉证据；CI 字体安装在 C0 治理项跟踪；
- **上游 change-harness**：不修改其代码；只记录 #1200/#1201 的流程影响并保留证据；
- **范围膨胀**：v1 核心闭环外功能列入后续里程碑，不混入任务卡。

## 4. v1 验证口径（预注册）

- **内容覆盖**：verbatim 模式 `source content units mapped+preserved / total >= 100%`（不可映射必须 `needs_user/unsupported` 显式列出，不允许静默缺失）；normalize/rewrite 模式逐项 diff 与确认；
- **模板继承**：输出包含模板/源稿 theme/master/layout 部件与关键 token/mapping 报告；模板合规失败页=0 或均有显式回退原因；
- **质量门**：L0 ruff/mypy/pytest、L1 静态+OOXML、L2 SDK 0 errors、L3 真实渲染视觉门通过、L4 人工/多模态回看无异常；
- **可编辑性**：输出为原生可编辑对象（文本/表/图/图片），不是整页截图；原生对象/文本可编辑率统计进入报告；
- **可回滚**：源文件 checksum 不变；输出独立目录/文件；报告包含回滚方式。

## 5. 决策结论

选定 **方案 A（模板基底 + 提取重构）**，按 R3 任务队列推进；B/C/D 记录为拒绝/后续选项。后续如需模板占位符克隆或原位保真编辑，先补充 spike 与 ADR，不在 v1 范围偷偷扩张。
