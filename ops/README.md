# ops — 运维脚本

仓库一次性运维操作的可执行脚本。脚本只做声明式配置，凭据由运行环境提供，禁止把密钥写入仓库。

## branch-protection.sh

只读校验 `main` 的仓库 ruleset `change-harness-gate` 是否与 `root/ruleset.json` 一致（漂移则非零退出）；**不修改任何 GitHub 配置**。

按 change-harness 轻量布局：

- `main` 由 repository ruleset `change-harness-gate` 保护（不再使用 classic branch protection）；required checks 与 `change-harness.yaml` 的 `required_checks` 同源：`quality (3.11)`、`quality (3.12)`、`quality (3.13)`、`base-ref / base-ref trusted tests`、`change-harness/verdict`；strict required checks。
- 禁止 force push、删除分支与非线历史；`bypass_actors` 为空，admin 同样受规则约束。
- `render-preview` 不设为 required：apt 安装 LibreOffice 的环境抖动不阻断合并（非阻断不等于视觉可放行）。
- 技术正确性由质量硬门 + change-harness 评审委员会裁决（`required_approving_review_count = 0`）；人只保留意图/授权与最终视觉确认。
- C0 变更（`policies/consumer.policy.json` 的 `c0` 路径 + 默认 C0）须 root 审批：root 用 `ch root upload-approval` 生成签名 pair，再 `workflow_dispatch` `change-harness-verdict.yml` 上传；verdict workflow 解析并验签 `root-approval` artifact，缺失则无法合并。

执行（只读凭据，二选一）：

```bash
gh auth login            # 方式一：gh 登录态
export GITHUB_TOKEN=<read PAT>   # 方式二：令牌
./ops/branch-protection.sh
```

## verify.sh（本地一键全套验收）

`scripts/verify.sh` 在本地跑与 CI 同款的完整链路，作为交付前自检；任一步失败立即非零退出并指明失败步骤，末尾打印通过/失败与总耗时。

用法：

```bash
bash scripts/verify.sh                # 全量：静态检查 + 测试 + 渲染 + 视觉门
bash scripts/verify.sh --skip-visual  # 跳过 soffice / pdftoppm / check-visual
```

解释器优先使用仓库内 `.venv/bin/python`，其次 `python3` / `python`；脚本启动时会打印实际使用的解释器与版本。

### 与 CI 的对应关系

| verify.sh 步骤 | 对应 CI job |
|---|---|
| doctor 环境自检 | 本地前置自检（quality job 未单列 doctor） |
| ruff check src tests | quality · Ruff |
| mypy src | quality · Mypy |
| pytest | quality · Pytest |
| build 生成 PPTX | quality · 渲染示例并跑质量门；render-preview · build |
| soffice 转 PDF | render-preview · 安装LibreOffice并渲染逐页回看 |
| pdftoppm 逐页出图 | render-preview · 安装LibreOffice并渲染逐页回看 |
| check-visual 视觉门 | render-preview · 视觉门：check-visual 逐页回看 |

### `--skip-visual` 的边界

- 仅跳过 soffice 转 PDF、pdftoppm 出图、check-visual 视觉门三段；doctor / ruff / mypy / pytest / build 照跑。
- 适用场景：没有 LibreOffice / poppler-utils 的环境做静态链路自检。
- 跳过视觉门不等于视觉合格：视觉门必须吃渲染后的 PNG，不能从 PPTX 结构估算（见 AGENTS 3.2）。交付前必须在装有 soffice 的环境跑一次全量 `bash scripts/verify.sh`。
