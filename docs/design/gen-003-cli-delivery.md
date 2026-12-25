# GEN-003：`plan` / `generate` CLI 与端到端交付包

状态：实现完成并完成本地验证（2026-12-25；GEN-003；已按首轮评审加固路径包含/目标类型/空目录清理/备份安全）
基线：`origin/main` `11bb1b9`（GEN-001 文档摄取、GEN-002 规划/证据已合入）
分支：`agent/gen003-cli-20261225-1440`

## 1. 目标与范围

为主 CLI 新增两条文档素材链路，全部离线（无新依赖、默认无网络调用）：

1. `pptforge plan --from <doc>`：摄取 md/txt/docx/pdf → 运行 GEN-002 `plan_document` → 输出可审阅 brief/evidence/report JSON；
2. `pptforge generate --from <doc> --out <dir>`：摄取 → 规划/证据 → 按冻结 `DeckBrief` 出原生可编辑 `deck.pptx` → 静态门 / OOXML 预检 / 真实渲染视觉门 → 原子提交交付包。

### 1.1 改动文件

- `src/pptforge/cli.py`：新增 `plan` / `generate` 子命令、参数校验、统一中文错误语义（`错误：...`，rc=2）、自定义 argparse 错误出口。
- `src/pptforge/generate/__init__.py`：薄接线导出。
- `src/pptforge/generate/pages.py`：`ResearchReport` + `DocumentContent` → `Deck` 语义对象（不写坐标；复用 Designer 的封面/分隔页与引擎骨架）。
- `src/pptforge/generate/delivery.py`：交付编排、Replay 加载、质量门调用、交付包打包、事务式 staging/回滚、PPTX zip 时间戳归一。
- `tests/test_gen003_cli.py`：56 个 GEN-003 回归用例（含 CLI/错误路径/门禁阻断/原子回滚/确定性/Replay/真实渲染条件路径/源包含与目标类型安全加固）。
- `docs/design/gen-003-cli-delivery.md`：本设计 + 验证证据。
- `README.md`：仅同步 `plan/generate` CLI 用法与能力状态。

### 1.2 明确未改

- 未改 `models.py` / `theme.py` / 骨架注册表 / `io/**` / `roles/**` / `gates/**` / `engine/**` / `refine/**`；
- 未改依赖（`pyproject.toml` 不变）、`.github/**`、`scripts/**`、`root/**`、`examples/**`、`docs/overnight/**`、`AGENTS.md`、`.kilo/**`；
- 未复制本地 stale main WIP 的 topic-only/LLM-only `cmd_plan` / `cmd_generate`；
- `docs/status.md` 本 PR 未改（按任务约定由主会话后续同步）。

## 2. CLI 契约

### 2.1 `pptforge plan --from <doc>`

| 选项 | 默认 | 说明 |
| --- | --- | --- |
| `--from DOC` | 必填 | 来源文档（md/txt/docx/pdf，只读） |
| `--out FILE` | 无 | 写冻结 brief JSON（`DeckBrief.to_dict()` schema） |
| `--report FILE` | 无 | 写完整规划/证据报告 JSON（`ResearchReport.to_dict()` schema：brief + cards + provenance + protected_fields + gaps + warnings + mode/backend/attempts） |
| `--topic TOPIC` | 素材推导 | 覆盖 Deck 标题主题 |
| `--audience TEXT` | `通用技术听众` | 目标受众（透传 planning，非空校验） |
| `--max-pages N` | `8` | 页数上限（含 cover/summary，至少 3） |
| `--protected-term TERM` | 无 | 受保护术语，可重复（透传 planning） |
| `--replay FILE` | 无 | 离线确定性 Replay JSON（见 §4.4）；不传则规则 fallback，不访问网络 |
| `--max-attempts N` | `3` | Replay/LLM 输出非法时最大尝试次数 |

- 省略 `--out` 与 `--report`：向 stdout 输出完整 `ResearchReport` JSON（含 brief/evidence/provenance），不夹杂日志；
- 指定文件输出时：先完成摄取与规划，再原子写文件（复用 `_write_outputs_atomically` 的 staging+备份+回滚）；成功输出 `plan 完成：N 页，M 张主张卡 -> ...`；
- `--out` / `--report` 不能指向源文档或目录，也不能彼此同路径；失败不产生/不覆盖文件；
- `plan` 不触发渲染，不依赖 soffice/pdftoppm。

### 2.2 `pptforge generate --from <doc> --out <dir>`

| 选项 | 默认 | 说明 |
| --- | --- | --- |
| `--from DOC` | 必填 | 来源文档（只读；不得位于 `--out`/`--preview-dir` 输出树内） |
| `--out DIR` | 必填 | 交付目录；可已存在（原子替换固定交付文件并保留其他用户文件）；不能是源文档的祖先目录或包含源文档（如 `--from report.md --out .` 会被拒绝，与 `--help` 及错误信息一致） |
| `--report FILE` | 无 | 额外写一份 `report.json` 副本（须在交付目录/preview 目录之外，与交付同事务提交/回滚） |
| `--preview` | 关 | 交付包内包含 `preview/slide-N.png` |
| `--preview-dir DIR` | 无 | 额外输出真实渲染 PNG 到独立目录（`soffice`→`pdftoppm`；与 `--out` 不能相同或互相包含；不能是源文档的祖先目录或包含源文档） |
| `--dpi N` | `110` | 预览 PNG 分辨率（正整数） |
| `--topic/--audience/--max-pages/--protected-term/--replay/--max-attempts` | 同 `plan` | 透传 GEN-002 规划/证据；默认规则 fallback，不自动调用 live LLM |

- 交付包固定命名：`deck.pptx`、`brief.json`、`evidence.json`、`report.json`；`--preview` 时增加 `preview/`；
- `--preview-dir` 为独立输出目录，重复运行会替换其 `slide-*.png` 并清理旧的多余 `slide-*.png`（保留无关文件）；
- 成功输出两行摘要：`generate 完成：N 页，交付包 -> <dir>` 与 `质量门通过：静态门/OOXML 预检/真实渲染视觉门`；有 `--preview-dir`/`--preview` 时再输出预览路径。

### 2.3 退出码与错误语义

- 成功：rc=0；
- 所有错误（参数解析失败、非法/缺失输入、空/损坏文档、规划/Replay 校验失败、生成失败、静态门/OOXML/视觉门失败、真实渲染不可用/失败/页数不一致、提交失败、输出写入失败）：rc=2，stderr 以 `错误：` 开头，不产生假交付/不覆盖已有交付；
- 参数解析错误统一由自定义 `ArgumentParser.error` 输出 `错误：参数错误：<详情>`；`--help` 输出完整选项清单并返回 0（程序化 `cli.main([...])` 也返回 0/2 而非泄漏 `SystemExit`）；
- 源文档全程只读（测试核对输入 sha256 不变）。

## 3. 输出 schema 与确定性

### 3.1 `plan` 输出

- `--out` / 交付包 `brief.json`：`DeckBrief.to_dict()`（JSON 键排序、缩进 2、末尾换行）：
  `title`、`audience`、`thesis`、`pages[]`（`topic`/`claim`/`page_role`/`skeleton`/`principles[]`/`source_refs[]`/`note`）、`source_path`、`source_sha256`、`generation_mode`、`warnings[]`；
- `--report` / stdout：`ResearchReport.to_dict()`：
  `schema_version`、`source_path`、`source_sha256`、`mode`（`rules`/`backend`）、`backend`、`attempts`、`brief`、`cards[]`（`claim`/`support`/`evidence[]`/`gap`/`source_refs[]`）、`provenance`（`entries[]`/`locator_map` 等）、`protected_fields[]`、`gaps[]`、`warnings[]`。

### 3.2 `generate` 交付包

| 文件 | schema / 内容 |
| --- | --- |
| `deck.pptx` | 原生可编辑 PPTX（`Renderer` 生成；每页含备注；zip 成员时间戳归一为 `1980-01-01 00:00:00`） |
| `brief.json` | 冻结 `DeckBrief.to_dict()`，同 `plan --out` |
| `evidence.json` | `schema_version=1`；`source_path`、`source_sha256`、`mode`、`backend`、`attempts`、`cards[]`、`provenance`、`protected_fields[]`、`gaps[]`、`warnings[]`（即 `ResearchReport` 去掉冗余 `brief`，brief 在 `brief.json`） |
| `report.json` | 交付报告，`schema_version=1`（字段见下） |
| `preview/slide-N.png` | 仅 `--preview`；`--preview-dir` 写到指定目录，同名文件 |

`report.json` 字段（全部确定性，无时间戳/随机量/临时 staging 路径）：

```json
{
  "schema_version": 1,
  "command": "generate",
  "status": "passed",
  "source": {"path": "<CLI 传入路径>", "sha256": "<源文档 sha256>", "format": "md|txt|docx|pdf"},
  "plan": {
    "mode": "rules|backend", "backend": "", "attempts": 1,
    "pages": 6, "content_pages": 4, "cards": 4,
    "protected_fields": 34, "gaps": 2, "warnings": []
  },
  "artifacts": {
    "deck": {"path": "deck.pptx", "sha256": "..."},
    "brief": {"path": "brief.json", "sha256": "..."},
    "evidence": {"path": "evidence.json", "sha256": "..."},
    "report": {"path": "report.json"},
    "preview": {"path": "preview", "files": ["slide-1.png"]}
  },
  "review": {
    "ok": true, "findings": [{"code": "RV004", "severity": "warning", "target": "P2 / items[0].desc", "message": "...", "fix": "..."}],
    "critical_count": 0, "warning_count": 11, "info_count": 0
  },
  "quality": {
    "ok": true,
    "static": {"status": "passed", "issues": []},
    "ooxml": {"status": "passed", "issues": []},
    "render": {"status": "passed", "toolchain": "LibreOffice→PDF→PNG", "dpi": 110, "pages": 6, "detail": "..."},
    "visual": {"status": "passed", "roles": ["cover", "content", "summary"], "pages": [{"page": 1, "role": "cover", "ink_ratio": 0.0574, "max_empty_ratio": 0.5002, "issues": []}], "issues": []},
    "blocking": []
  },
  "preview": {
    "rendered": true, "dpi": 110,
    "files": ["slide-1.png"],
    "delivery_dir": "preview|null",
    "external_dir": "<--preview-dir 传入路径|null>"
  }
}
```

- `artifacts.preview` 仅在 `--preview` 时非 null；`preview.files` 仅在保留了预览（`--preview` 或 `--preview-dir`）时列出 basename，否则 `[]`；
- `review.findings` 来自确定性 `Reviewer()`（无 LLM 语义评审），warning 不阻断但如实记录；
- 仅在全部硬门通过后才生成/提交 `report.json`，`status` 永远为实际通过状态；失败时没有交付包，不存在“假通过”报告。

### 3.3 确定性

- `brief.json`/`evidence.json`/`report.json`：`json.dumps(..., ensure_ascii=False, sort_keys=True, indent=2) + "\n"`；无时间戳、无随机量、无 staging 临时路径、无交付目录绝对路径；`report.json` 只含源路径（按传入值）与可选外部 preview 目录（按传入值）；
- `deck.pptx`：`Renderer` 输出内容确定性不变，交付前将 zip 成员 `date_time` 统一归一为 `1980-01-01 00:00:00`（否则 python-pptx 会把当前时间写进 zip header 导致跨秒不一致）；
- 同一命令重复运行：`deck.pptx`、`brief.json`、`evidence.json`、`report.json` 字节一致（自动化测试 + 真实渲染手动 `cmp` 均验证）；
- 边界：`--preview`/`--preview-dir` 的 PNG 字节取决于本机 LibreOffice/pdftoppm 版本；同机同参数可复现，跨版本不承诺 PNG 字节一致（JSON/PPTX 交付物仍确定）。

## 4. 实现架构与复用

```
ingest_document ─▶ plan_document(规则 fallback 或 ReplayBackend)
                    └─▶ DeckBrief(frozen) + ClaimCard[] + ProvenanceMap + protected_fields + gaps
                              │
                              ▼
                 generate.pages.build_deck_from_report（仅语义 Page：title/items/claim/table/note）
                              │  cover/section：复用 roles.designer.design_page
                              │  content：按冻结 skeleton；table 取源表；stat/track/topology 取逐字 evidence 要点
                              │  summary：按冻结目标压缩条目；完整主张/来源/证据进 note
                              ▼
                 Reviewer().review(deck)（确定性 RV*，critical 阻断，warning 入报告）
                              ▼
                 Renderer().save(deck, staging/deck.pptx) → zip 时间戳归一
                              ▼
                 run_gates(Presentation)  +  validate_pptx_package(pptx)
                              ▼
                 preview_pptx(pptx, temp_render_dir, dpi)  （soffice→pdftoppm）
                              ▼
                 run_visual_gates(pngs, roles)  （现有按页型分档阈值，未改阈值）
                              ▼
                 打包 brief/evidence/report + 可选 preview → 事务式原子提交（out/preview-dir/report-file）
```

### 4.1 页面生成策略（为什么需要薄适配）

GEN-002 规则 fallback 的 `ResearchReport` 是「每 content 页 1 张主张卡 + 逐字 evidence + 冻结 skeleton」，而现有 `designer.design_page` 对单卡只产出 1 个要点；直接套用会让内容页墨迹远低于视觉门 15% 下限（实测 2%–9%）。GEN-003 在**不改引擎/骨架/门禁阈值**的前提下做了确定性展示压缩（`generate/pages.py`，仅产出 Page 语义字段，无坐标）：

- `table` 骨架：从 `document.sections[].tables` 按 `plan.source_refs` 的 canonical `table#s.i@locator` 原样取行；找不到表格数据时抛出中文 `ValueError` 阻断（不静默降级）；
- `track` / `stat` / `topology`：从主张卡逐字 `evidence` 按句/条目/分句拆出 1–4（topology 至多 5）条图面要点；`stat` 取首个带量纲指标为数字、单位与基线→目标（`从 X 提升/缩短/降低至 Y` 取目标 Y）保留在标签/说明；截断时避开数字/引号/专有术语 token；数字不重排、不改写，只去掉显示空格；
- 来源引用、冻结说明、完整 evidence/gap、被图面省略的要点数全部写入 `page.note`（不静默丢失）；
- `summary`：条目用各 content 页主题 + 主张首句（过长截断）；content 页超过 5 页时省略 desc 以避开 summary 固定布局的行重叠；完整主张/论点链/来源进 note；
- 对文档素材通路无法凭空填数据的已知骨架（`hero/split/chart/flow/matrix`）显式拒绝并说明原因；content 页缺少主张卡、brief `source_sha256` 与文档不一致也直接阻断；
- 同时显式拒绝无 `source_refs` 等 GEN-002 已校验问题，保持“不静默降级”。

### 4.2 质量门与真实渲染

- 复用现有入口：`run_gates`（ST001–ST006 静态门）、`validate_pptx_package`（OOXML 包预检）、`preview_pptx`（真实 soffice→pdftoppm 渲染）、`run_visual_gates`（按页型分档视觉门，阈值不改）、`Reviewer`（确定性 RV*）；
- **渲染不可用契约**：`generate` 是“直接交付”命令，视觉门是必过硬门；`PreviewUnavailableError`（缺 soffice/pdftoppm、转换失败、渲染失败）被捕获为显式阻断：`错误：真实渲染预览不可用：...` / `错误：真实渲染预览失败：...`，rc=2，不产出交付包/预览目录/报告（不同于 `refine transform --verify-quality` 的非阻断 `quality.render=unavailable`，此处不标“已通过”）；
- 渲染页数与生成页数不一致同样阻断；静态门/OOXML 失败时在渲染前阻断（渲染工具缺失也不会被误报为通过）；
- `--preview-dir`/`--preview` 复用同一次真实渲染的 PNG，不额外重复渲染；报告记录 `preview.external_dir`/`delivery_dir`/`files` 与 `quality.visual.pages` 指标。

### 4.3 原子 staging 与回滚

泛化自 `refine transform` 的 `staging + 备份/回滚 + _commit_delivery` 模式（`generate/delivery.py`）：

1. 规划、页面构建、评审、渲染、静态/OOXML/视觉门全部在系统临时工作目录完成，**任何硬门失败都不会触碰 `--out`/`--preview-dir`/`--report`**；
2. **写入前路径/类型预检**：
   - 源文档不得等于或位于 `--out` / `--preview-dir` 输出树内（同时按词法绝对路径与 `resolve` 后的路径检查，覆盖相对路径、符号链接、非存在父目录），也不得与 `--report` 相同/互相包含；违反直接 rc=2，无任何目录/文件副作用；
   - `--out` / `--preview-dir` 必须是真实目录或不存在（拒绝符号链接/文件）；`--report` 必须是普通文件或不存在（拒绝目录/符号链接/非普通文件）；
   - 已存在的固定交付文件（`deck.pptx`/`brief.json`/`evidence.json`/`report.json`）和外部预览目标 `slide-N.png` 只允许是普通文件或不存在；若被目录/符号链接/非普通文件占用则拒绝，原内容保持不变；
   - `out/preview` 仅允许真实目录且只包含普通 `slide-*.png`，否则拒绝覆盖/清理，避免误删用户文件；`--report` 与 `--out`/`--preview-dir` 任意方向的重叠/祖先-子路径冲突在写入前拒绝；
   - 上述校验在任何输出父目录/staging 创建**之前**执行（并在渲染后、准备暂存前再校验一次）。
3. 全部通过后，把交付文件复制到目标同文件系统的隐藏 staging 目录，再事务式提交；
4. 目标不存在：staging 目录 `os.replace` 原子改名为目标目录（失败清理 staging 与本次创建的空父目录）；
5. 目标已存在：逐项把旧普通文件/受管预览目录移入隐藏备份目录，再把 staging 文件移入；失败按逆序删除已放置项并恢复备份，成功/完整回滚清理备份；`out` 上未涉及的旧用户文件保留；
6. **回滚不完整时备份保留（sticky）**：`_DirTarget._rollback_entries()` / `_FileTarget.rollback()` 只要出现清理或恢复失败，立即把实例 `keep_backup` 置为 True（不随后续列表清空丢失），错误信息附带真实存在的备份目录/文件路径；`_commit_transaction` 与外层 `generate_delivery` 的 `except` 统一只按 `keep_backup` 决定是否清理备份，绝不静默删除未能恢复的旧交付文件；完整回滚/成功路径仍清理全部 staging 与备份；
7. `--report` 安全备份使用同目录 `mkstemp` 生成唯一随机备份文件（O_EXCL；不拼 PID、绝不 `unlink` 预先存在的同名路径）；已有备份样式的文件/目录保持不变；目标为目录/符号链接在预检直接拒绝；
8. 多目标（`--out`、`--preview-dir`、`--report`）同一事务：任一目标失败（含准备阶段 `ValueError`/`OSError` 或提交阶段异常）统一逆序回滚已准备/已提交目标、清理 staging/备份与本次创建的空父目录（备份按上一条 sticky 规则保留）；不在目标目录内留下 `.staging-`/`.backup-` 残留；
9. `--preview` 关闭时重新运行会 prune 旧受管 `preview/`；`--preview-dir` 重新运行会 prune 旧的多余 `slide-*.png`；
10. 源文档只读；`--out`/`--preview-dir` 不能是源文档的祖先目录或包含源文档（如 `--from report.md --out .` 拒绝，`--help` 与本文档一致说明）；测试覆盖提交中途 `os.replace` 失败时旧 deck/report/png 保持不变（完整回滚清理备份）、部分恢复失败时外层清理后备份目录仍保留旧 deck/brief/evidence/report 且错误信息含真实备份路径、源文件位于输出树/相对路径/符号链接、`deck.pptx`/预览目标为目录、符号链接、`--report` 祖先路径、准备阶段异常清理、预存 PID 样式备份文件/目录不被删除；`content` 页 skeleton=None 默认 track 且 Page/Deck 校验与渲染通过。

### 4.4 Replay 离线路径

- 复用 `pptforge.refine.cli.load_replay` 的 JSON 契约，不另写一套解析：`{"responses": {"<prompt 子串>": "<完整模型输出字符串>"}, "default": ""}`；`plan`/`generate` 都支持 `--replay`；
- `plan_document(..., backend=ReplayBackend)` 走 Director/Researcher 结构化校验、受保护字段核对、尝试次数与 `attempts` 记录；测试用 `Director（导演）`/`Researcher（研究专家）` 响应文件复现 backend 模式、篡改数字重试失败、非法 JSON 拒绝；
- 不传 `--replay` 时 `backend=None`，GEN-002 规则 fallback，不读取 `PPTFORGE_LLM_*`、不发网络请求；`--max-attempts` 仅对 Replay/后端路径生效。

## 5. 错误路径契约（全部 rc=2、stderr `错误：...`、无残留/无覆盖）

| 场景 | 行为 |
| --- | --- |
| 缺 `--from`/`--out`、未知选项、非法整数参数等 | `错误：参数错误：...`，rc=2 |
| 源文件不存在 / 空文档 / 损坏 docx/pdf / 不支持格式 | 摄取异常转 `错误：...`，rc=2；不改已有输出/交付 |
| `--max-pages`/`--audience`/`--topic`/`--max-attempts` 非法、Replay 篡改/缺失/非法 JSON | 规划异常转 `错误：...`，rc=2；不写 `brief.json`/`report.json`/交付 |
| 源文档位于/等于 `--out`、`--preview-dir` 输出树内（`--out`/`--preview-dir` 是源文档的祖先目录或包含源文档，如 `--from report.md --out .`；含相对路径/符号链接/非存在父目录），或与 `--report` 重叠 | 写入前路径包含校验 `错误：源文档位于 --out 输出树内（--out 不能是源文档的祖先目录或包含源文档）...`，rc=2；无目录/文件副作用 |
| `--out` 已存在同名文件/符号链接、preview-dir 与 out 相同/互相包含、`--report` 在 out/preview 内、`--report` 为 out/preview 祖先路径 | 参数/路径校验 `错误：...`，rc=2；不创建父目录/staging |
| 已有 `deck.pptx`/`brief.json`/`evidence.json`/`report.json`/`preview`/`slide-N.png`/`--report` 目标为目录、符号链接或非普通文件，或受管 `preview/` 含非交付内容 | 写入前类型校验 `错误：...`，rc=2；原目录/文件完整不变、无 staging/backup 残留 |
| 准备/提交阶段出现 `ValueError`/`OSError`/异常（含 `--report` 暂存失败、`os.replace` 失败） | 统一回滚已准备/已提交目标并清理 staging/备份与本次创建的空父目录；完整回滚/成功后无备份残留，**回滚不完整时 sticky 保留备份目录/文件并在错误消息给出真实路径**；`错误：...`，rc=2 |
| 预先存在的 `.name.backup-<pid>` 样式文件/目录 | 不读取、不 `unlink`、不覆盖；成功/失败均保持原样 |
| 静态门 / OOXML 预检 / 视觉门失败 | `错误：静态门未通过：...` / `错误：OOXML 包预检未通过：...` / `错误：视觉门未通过：...`，rc=2；无交付/预览；已有交付不动 |
| 渲染工具缺失或转换失败、返回 PNG 页数不符、视觉门执行异常 | `错误：真实渲染预览不可用/失败/页数...`，rc=2；无交付/预览 |
| 页面生成失败（table 骨架缺源表、未知/不支持骨架、缺主张卡、sha 不一致、Reviewer critical） | 中文 `ValueError`/`DeliveryError` 转 `错误：...`，rc=2；无交付 |
| 交付提交失败（磁盘/权限/`os.replace` 异常） | 回滚已提交目标与已有文件，清理 staging/backup，`错误：交付原子提交失败：...`，rc=2 |
| 输出写入失败（plan 文件 / generate 临时目录 / 暂存准备） | `错误：...`，rc=2，不留下半截文件/目录 |
| 合法成功路径 | rc=0；仅写交付包/预览/报告副本；源文档 sha256 不变 |

## 6. 验证证据

### 6.1 干净 venv（2026-12-25）

```bash
uv venv <clean-venv>
VIRTUAL_ENV=<clean-venv> uv pip install -e '.[dev]'
<clean-venv>/bin/ruff check src tests     # All checks passed!
<clean-venv>/bin/mypy src                 # Success: no issues found in 51 source files
<clean-venv>/bin/pytest -o addopts= -q    # 594 passed, 1 warning
<clean-venv>/bin/pptforge doctor          # 环境就绪（Python 3.11.15 / python-pptx 1.0.2 / soffice / 微软雅黑）
```

新增 GEN-003 测试：61 个（原基线 533 → 594），覆盖 help 可发现性、参数/路径错误、缺文件/空/损坏文档、规划选项与 Replay、`--out/--report` 原子写与确定性、交付包 schema、真实渲染条件路径（无工具时验证阻断 rc=2）、静态/OOXML/视觉门失败、渲染不可用/失败/页数不一致、table 缺数据阻断、Reviewer critical 阻断、提交回滚、preview prune、`--preview` 内嵌、`--report` 副本、source 只读、多章节 summary 布局，以及首轮评审加固：源文档位于 out/preview 树/相对路径/symlink 拒绝、交付目标为目录/symlink/非普通文件拒绝且保留原内容、`--report` 祖先路径无残留父目录、准备阶段 `ValueError`/`OSError` 空目录清理、PID 样式既有备份文件/目录不被删除、`--report` 事务回滚恢复旧文件。

### 6.2 真实出片 + 视觉门 + 逐页回看

真实渲染环境：LibreOffice 7.3.3.2、pdftoppm 20.11.0；渲染为本地 LibreOffice 排版，与 Microsoft PowerPoint 可能不同（未做 PowerPoint 客户端验证）。

命令（素材 `examples/product/source_docs/ai_ops_market_report.md`，源 sha256 `07c4fdcb...695d3`）：

```bash
TMPDIR=<work-tmp> pptforge generate \
  --from examples/product/source_docs/ai_ops_market_report.md \
  --out <work>/ai_ops-delivery --preview-dir <work>/ai_ops-preview
```

结果：rc=0；6 页（cover + 4 content + summary）；`plan.mode=rules`；`cards=4`、`protected_fields=34`、`gaps=2`；`review.ok=true`（0 critical / 11 warning RV004，均如实写入 `report.json`）。

交付包（`ai_ops-delivery/`）：`deck.pptx`（51,405 B，sha256 `069d2484...b3ec10`）、`brief.json`（4,530 B，sha256 `fe025efe...c56b2`）、`evidence.json`（40,715 B，sha256 `23efc96a...95f8`）、`report.json`（5,580 B）；`ai_ops-preview/slide-1..6.png` 均真实渲染生成。

`report.json.quality`：

- `static`: passed，issues `[]`；
- `ooxml`: passed，issues `[]`；
- `render`: passed，`LibreOffice→PDF→PNG`，110dpi，6 页；
- `visual`: passed，逐页指标：

| 页 | 页型 | 墨迹覆盖率 | 最大空白块 | 门禁 |
| --- | --- | --- | --- | --- |
| P1 | cover | 5.74% | 50.02% | 通过（设计性留白分档 2%/72%） |
| P2 | content（stat） | 29.26% | 24.76% | 通过 |
| P3 | content（stat） | 31.68% | 24.76% | 通过 |
| P4 | content（table） | 51.37% | 13.44% | 通过 |
| P5 | content（stat） | 29.99% | 23.47% | 通过 |
| P6 | summary | 11.64% | 23.97% | 通过（深底页） |

逐页多模态回看（实际打开 6 张 PNG）：

- P1 封面：深底、标题+青色竖条，无溢出/重叠，大留白为封面设计意图；
- P2 市场概况（stat）：4 组数字+标签+单位 + 底部结论带，文本在框内，无重叠；
- P3 客户痛点（stat）：4 组「180 条 / 47 分钟 / 27% / 35%」+ 对应痛点标签与说明，无溢出/重叠；
- P4 竞争格局（table）：原生表格 5 行×4 列，表头深色、隔行浅色，底部结论带，无截断/重叠；
- P5 机会与建议（stat）：50% / 40% / 80% / 6 周四组要点 + 结论带，无溢出/重叠；个别说明截断以省略号结尾（完整文本在页面备注/证据）；
- P6 总结：深底 4 条主题+主张摘要，无溢出/重叠；摘要句尾省略号属展示压缩，完整主张在 brief/evidence/notes。

已知排版观察：本地 LibreOffice 在少数字符串上会在 CJK 词中间换行/产生省略号；静态门与视觉门均通过，未出现框外溢出、元素重叠或异常空白块；PowerPoint 客户端排版尚未验证（不冒充已验）。

确定性复验：同一命令重复运行（含 `--preview-dir` 同路径），`deck.pptx`/`brief.json`/`evidence.json`/`report.json` 四个文件 `cmp` 全部字节一致（zip 成员时间戳归一已生效）。

其他现有素材真实渲染回归（最终代码，同环境）：

| 素材 | 格式 | 输出页数 | 静态/OOXML/视觉门 | content 最小墨迹 | content 最大空白块 |
| --- | --- | --- | --- | --- | --- |
| `quarterly_review_2026Q3.docx` | docx | 6 | 全部通过 | 25.35% | 27.78% |
| `data_governance_policy_note.pdf` | pdf | 6 | 全部通过 | 26.10% | 25.28% |
| `manufacturing_upgrade_brief.txt` | txt | 7 | 全部通过 | 24.51% | 26.91% |

（`data_governance_policy_note.pdf` 的正文为英文，track/stat 文本按词边界截断；`quarterly_review_2026Q3.docx` 的表格页来自源 docx 原生表格行，未改写。）

### 6.3 自动化验证命令（可重跑）

```bash
# 干净 venv（任务要求；<clean-venv> 为任意临时路径）
uv venv <clean-venv>
VIRTUAL_ENV=<clean-venv> uv pip install -e '.[dev]'
<clean-venv>/bin/ruff check src tests
<clean-venv>/bin/mypy src
<clean-venv>/bin/pytest -o addopts= -q

# 帮助与错误语义
<clean-venv>/bin/pptforge plan --help
<clean-venv>/bin/pptforge generate --help
```

## 7. 已知边界与后续

- `generate` 的视觉门是硬门：无 soffice/pdftoppm 的环境一律 rc=2 阻断（不产出“未验证”交付包）；如后续需要允许无渲染环境产出，应另立契约/卡片，而不是默认为通过；
- 文档素材通路只支持 GEN-002 规则会选择的 `track/stat/topology/table` 内容骨架；`hero/split/chart/flow/matrix` 需要图片/图表等专用数据，当前显式拒绝（Replay 给出这些骨架时也会阻断），后续 GEN-004 可扩展模板/品牌与专用素材；
- 展示压缩是确定性启发式（句/分句/指标提取、单位与基线→目标识别、受保护 token 边界截断），不等价于语义摘要；完整 evidence/source_refs/notes 保留在备注与 `evidence.json`。live LLM 端到端语义质量评测仍属 GEN-005；
- 中文/英文混排的换行与省略号在 LibreOffice 与 PowerPoint 间可能有差异；本轮只验证了 LibreOffice 7.3.3.2 + 逐页多模态回看，未做 PowerPoint 客户端与 live LLM 验证；
- Golden B 正式验收（多语料、人工评分、视觉美学最终确认）尚未完成；`docs/status.md` 由主会话在 GEN-003 合并后同步；
- 渲染 PNG 字节依赖本机 LibreOffice/pdftoppm 版本；交付物 JSON/PPTX 已做时间戳归一与确定性测试。
