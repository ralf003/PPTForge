# 开源项目与组件调研矩阵（R1）

> 原则：优先复用成熟组件/薄适配；不引入 GPL/AGPL 源码；所有外部工具/库记录许可、维护度、CVE/冷却期（R2 前完成核验）。  
> 许可证以仓库实际 LICENSE 为准；标记“待核验”的项目在依赖引入 ADR 前必须完成 SEC 核验。

| 能力 | 候选 | 许可（需核验项） | 可复用方式 | 结论/边界 |
| --- | --- | --- | --- | --- |
| PPTX 写入/读取核心 | `python-pptx` (https://github.com/scanny/python-pptx) | MIT | 主 Render + Refine 解析/编辑内核 | 采用；不重写基本 API；已知缺口（删页/克隆页/复杂对象）用薄 OOXML 层补 |
| PPTX 写入/图表/母版参考 | `PptxGenJS` (https://github.com/gitbrent/PptxGenJS) | MIT | 参考表格/图表/母版行为与回归；可选后端评估 | 不迁移主栈；不作为首期依赖 |
| 权威 OOXML Schema 校验 | Microsoft Open XML SDK (https://github.com/dotnet/Open-XML-SDK) + `ooxml-validate` | SDK MIT；CLI 包许可待核验 | 交付门 `validate_pptx_schema` 调用 CLI，快检模块保留 | 已实测 `ooxml-validate` v0.0.6 可用；CI 接入需 C0 |
| 渲染预览 | LibreOffice headless（已本地安装 7.3） + `pdftoppm`/`pypdfium2` | LibreOffice MPL-2.0；Poppler/PDFium 为外部工具许可需登记 | 真实 PPTX→PDF→PNG；视觉门与 before/after | 已实测本地渲染；CI 缺 CJK 字体导致豆腐块，需要 CI 环境修复（C0） |
| 图像处理/对比 | Pillow、ImageMagick、contact sheet、像素 diff | Pillow MIT-CMU；ImageMagick 许可需登记 | 图片校验、拼图审稿、前后对比 | 采用；仅作为工具/轻量图像处理 |
| 结构化 LLM 输出 | Pydantic v2 + `Instructor` (https://github.com/567-labs/instructor) | Pydantic MIT；Instructor MIT | schema 校验、错误反馈重试；替代自研重试循环 | 建议采用；新增依赖需 pyproject C0/root 审批 |
| 重试/退避 | `tenacity` | Apache-2.0 | 传输退避 | 已接入/可复用 |
| 模板/占位符/表格扩行/复制页 | `pptx-templatex`、`autopptx`、`pptx-template`、`pptx-slide-copier` | 多为 MIT/Apache，逐项待 SEC 核验 | 评估模板占位符/母版映射/复制页能力，封装模板适配器 | R1 需要 spike；优先 MIT/Apache；`python-pptx-text-replacer` 为 GPL-3.0，**不引入源码** |
| AI PPT 产品/架构参考 | `Presenton` (https://github.com/presenton/presenton) | Apache-2.0 | 借鉴 outline→schema→asset→export、模板来自 PPTX、provider 抽象、MCP 入口 | 参考架构/字段设计；不整套搬 Next.js/FastAPI |
| AI PPT 编辑器/导入导出参考 | `PPTist` (https://github.com/pipipi-pikachu/PPTist) | **AGPL-3.0** | 参考 AI_PPT_SCHEMA、编辑器/导入导出设计 | **不复制代码**，避免 AGPL 传染 |
| Markdown/主题/布局输入参考 | `Slidev` (MIT)、`Marp` (MIT) | MIT | 借鉴 Markdown/frontmatter/theme/layout 语言与设计规范 | 仅作为输入/设计参考；不以 Markdown 替代内部 IR |
| 文档转换外部工具 | Quarto / Pandoc | 外部工具（GPL 系需核验） | 后续文档输入可选；仅命令行调用不链接 | 首期不引入；先解决结构化/现有 PPTX 完善 |
| 模板/设计参考 | Slidev themes/Marp themes/Presenton templates/PPTist templates | 各自许可 | 设计语法/主题 token/骨架灵感 | 不直接拷贝受限模板资产；作为 DESIGN 调研参考 |

## 关键复用原则

1. **核心写入不重写**：python-pptx 作为主内核；仅在它缺失的“删页/克隆页/theme-master-layout 继承映射”上加薄 OOXML 适配，并为每项加测试。
2. **不重复造验证器**：快检只做安全/结构 fail-fast；权威 schema 交给 Open XML SDK。
3. **不自研重试/JSON 校验范式**：LLM 层优先 Pydantic + Instructor，并保留 LLMBackend 协议可替换。
4. **模板能力先评估后封装**：MIT/Apache 模板库先 spike；禁止使用 AGPL/GPL 代码；模板/母版用户资产需许可提醒。
5. **CI 环境与许可同优先级**：外部工具（LibreOffice/poppler/Open XML SDK）版本固定、安装/缓存策略与许可记录进入 R3 任务；不能运行时临时下载依赖。

## 尚待 R1 补充的证据

- `pptx-templatex`/`autopptx`/`pptx-template`/`pptx-slide-copier` 的许可证、最后维护时间、对现有 PPTX 的母版/布局/占位符支持度及 API 示例；
- `pypdfium2` 许可/体积/性能是否值得替换 `pdftoppm`；
- Instructor/Outlines 与当前 OpenAI-compatible backend 的接入成本及 CVE/依赖树；
- Open XML SDK/`ooxml-validate` 在 CI 固定安装（不含运行时联网下载）的具体方式。
