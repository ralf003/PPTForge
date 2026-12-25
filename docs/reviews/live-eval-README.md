# GEN-005 live LLM 端点评测（`examples/product/live_eval/`）

本说明位于 `docs/reviews/live-eval-README.md`，提供 GEN-005 的可复现 live LLM 端点评测入口与评测记录。入口默认**不访问网络**：
只有在运行时显式提供 `PPTFORGE_LLM_*` 环境变量才会创建 live 后端；凭据缺失时输出
`blocked_external` 并以 rc=3 退出，不伪造结果。

## 1. 安全与产物约束

- **密钥绝不入库/落盘/打印**：凭据只在运行时从本地 wrapper
  `~/.config/pptforge/load_llm_env.sh` 读取；脚本不打印/写入 API key、原始 LLM 响应；
  错误与 summary 会按密钥值、URL userinfo、敏感 query（`key`/`token`/`secret`/`password` 等
  常见参数名，大小写不敏感）、`Authorization`/`Proxy-Authorization`/`X-Api-Key` 等完整头部值
  （含 Basic/Digest/Token/多 token、JSON/单引号 repr）、Bearer/API key 形态脱敏；endpoint 展示
  会去掉 userinfo/query 并正确规范化 IPv6 `[host]:port`。`--source` 在 summary/report 中只记录
  `_display_source` 的相对路径或文件名，不写内部绝对路径。
- **仅用于合成/脱敏语料**：默认素材是仓库内 `examples/product/source_docs/` 的 4 份合成素材
  （md/txt/docx/pdf）。summary 会记录模型产出的结构化摘要（brief/cards/gaps 截断片段），
  不要把 `--source` 指向私有/敏感素材。
- **输出只写 `--out-dir`**：默认写入 `summary.json` 与 `report.md`，建议指向仓库外临时目录
  （如 `<work-tmp>/live-eval-<date>`）；PPTX/PNG/原始报告等临时产物不入库。
- **测试离线**：`tests/test_gen005_live_eval.py` 只使用假 backend/本地 Replay 与 fake preview，
  不访问网络、不读取真实凭据，不含 skip/skipif。

## 2. 环境准备

```bash
uv venv <clean-venv>
VIRTUAL_ENV=<clean-venv> uv pip install -e '.[dev]'
<clean-venv>/bin/pptforge doctor
```

- 渲染链路需要 `soffice` 与 `pdftoppm`（视觉门吃真实渲染 PNG）。
- 若运行环境的 Python 默认 CA 信任链不完整（例如隔离/自编译 Python 或处于需要额外
  CA 的网络环境），可能先遇到 `SSLCertVerificationError`；按本机环境在**运行时**设置
  `SSL_CERT_FILE=<local-ca-bundle>`（不要写入仓库，也不要打印/提交环境变量值），
  不需要也不应改仓库配置。

## 3. 评测命令

```bash
# 只在当前 shell 运行时加载凭据；不要 echo env / 打印 key
source ~/.config/pptforge/load_llm_env.sh

# 若本机 Python 需要额外 CA bundle（按本地环境设置，不写入仓库）：
export SSL_CERT_FILE=<local-ca-bundle>

# 生产提示词 live 端到端评测（4 份默认素材；plan + generate）
<clean-venv>/bin/python examples/product/live_eval/run_live_eval.py \
  --out-dir <work-tmp>/live-eval-2026-12-25

# 可选：只跑 plan（不执行 generate 出片/门禁）
<clean-venv>/bin/python examples/product/live_eval/run_live_eval.py \
  --out-dir <work-tmp>/live-eval-plan-only --no-generate

# 可选诊断实验（非生产提示词）：仅在 Director prompt 追加“文档通路支持的骨架”约束，
# 用于验证骨架不匹配是否为 live generate 的唯一阻断；报告必须明确标注为诊断结果。
<clean-venv>/bin/python examples/product/live_eval/run_live_eval.py \
  --out-dir <work-tmp>/live-eval-diagnostic \
  --diagnostic-constrain-skeletons

# 可选离线规则 fallback 控制组（不读凭据、不访问网络；仅用于对照门禁/真实渲染链路）
for f in examples/product/source_docs/ai_ops_market_report.md \
         examples/product/source_docs/manufacturing_upgrade_brief.txt \
         examples/product/source_docs/quarterly_review_2026Q3.docx \
         examples/product/source_docs/data_governance_policy_note.pdf; do
  stem=$(basename "$f"); stem=${stem%.*}
  <clean-venv>/bin/pptforge generate --from "$f" \
    --out "<work-tmp>/rules-baseline/$stem" --preview
done
```


可选参数：`--source` 可重复指定素材；`--max-attempts`（默认 3）；`--timeout`（默认 60s）；
`--dpi`（默认 110）；`--baseline-commit` 覆盖记录的基线 commit；`--markdown-out` 指定报告草稿路径。

## 4. 输出与判定

`summary.json`（schema_version=1、kind=`gen005_live_eval`）包含：

- `status`：`completed`（全部素材 plan+generate 通过且交付包 schema 校验通过）、
  `completed_with_failures`（live 已执行但有失败）、`blocked_external`（全部调用为 transport 错误）、
  `plan_only_completed`（`--no-generate` 且全部素材 plan 通过，generate 标记 skipped、
  打印 `generate=skipped (plan-only)`、rc=0）、`plan_only_completed_with_failures`
  （`--no-generate` 且有 plan 失败）；凭据缺失时脚本不启动，stderr 输出 `blocked_external`，rc=3。
- 退出码语义：`0` = `completed` / `plan_only_completed`；`1` = `completed_with_failures` /
  `plan_only_completed_with_failures`；`2` = 参数/配置错误或未预期异常；`3` =
  `blocked_external`（凭据缺失或全部 live 调用均为 transport 错误）。summary 顶层记录
  `exit_code` 并与实际进程退出码一致，Markdown 与完成行同步展示。
- 顶层 `baseline_commit`、`started_at`/`finished_at`、`status`、`exit_code`、`endpoint`
  （去掉 userinfo/query，规范化 IPv6）、`model`、`prompt_variant`、`credentials`
  （`configured`/`api_key_present`/`env_present` 按实际运行时 `PPTFORGE_LLM_*` 环境或显式运行时
  凭据状态计算；离线/未配置为 false，真实运行按实际 env 状态；只记录布尔值与变量名，不记录值）、
  环境（Python/pptforge/渲染工具链/max_attempts/dpi）、`aggregate`。
- `results[]`：每份素材的 `source`（相对路径、格式、sha256、bytes）、`plan`、`generate`；
  交付目录按输入序号 + stem + sha256 前缀确定性唯一命名（`NN-<stem>-<sha8>-delivery`），
  重复/同 stem 输入互不覆盖：
  - `calls`：按 `director`/`researcher` 统计调用数、`attempts_seen`、`json_ok_calls`、
    `json_failed_calls`、`transport_error_calls`、`validation_feedback_seen`、`schema_retried`、
    逐次调用元数据（attempt、json_ok、validation_feedback、耗时；**不含原始响应**）；
  - `plan`：`status`/`rc`、`mode`、`backend_reported`、`attempts_reported`（当前实现仅 Researcher
    尝试数）、`schema`（report/brief/provenance validate 与 JSON 可序列化）、brief/cards/
    provenance/protected_fields/gaps 摘要、`stage_status`、失败时 `failed_stage`/`error`；
  - `generate`：`status`/`rc`、`plan`/`quality`/`review`/`preview`、交付包 schema/hash 校验
    （`checks.all_passed`）、视觉门逐页指标、失败时 `error`/`failed_stage`/`delivery_dir_exists`。
- 本目录的 `live-eval-2026-12-25.md` 是 2026-12-25 实测报告（生产提示词 + 诊断实验 +
  规则 fallback 控制组 + 多模态回看 + 失败/边界/建议）。

## 5. 自动化测试

```bash
<clean-venv>/bin/python -m pytest tests/test_gen005_live_eval.py -q
```

覆盖：凭据缺失显式 `blocked_external`（不创建输出/不连网）、密钥/端点/URL userinfo/
敏感 query（`key`/`token`/`secret` 大小写不敏感）/Authorization/Proxy-Authorization/X-Api-Key
全头脱敏（Basic/Digest/Token/多 token/JSON/repr）、IPv6 endpoint 与畸形端口降级、source 路径
命令脱敏、凭据元数据按实际 env 计算、plan-only 状态与失败退出码语义、同 stem 唯一交付目录、
假 backend 非法 JSON/schema 失败重试与耗尽闭合、诊断包装器只改 Director prompt、离线全链路
summary 生成/解析/报告渲染、已提交文档/示例脱敏不变量、脚本 `ruff check` 子进程校验（使用
fake preview 与本地 Replay，不连真实网络）。
