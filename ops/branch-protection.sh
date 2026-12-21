#!/usr/bin/env bash
# 只读校验 main 的仓库 ruleset 是否与 root/ruleset.json 一致；漂移则非零退出。
#
# 设计（change-harness 轻量布局）：
# - main 由 repository ruleset `change-harness-gate` 保护（不是 classic branch protection）；
# - required checks 与 change-harness.yaml 的 required_checks 同源：
#   quality (3.11/3.12/3.13)、base-ref / base-ref trusted tests、change-harness/verdict；
# - C0 变更的 root 审批由 verdict workflow 校验签名的 root-approval artifact
#   （root 用 `ch root upload-approval` 生成 pair 后 workflow_dispatch 上传），不是独立 check。
#
# 本脚本不修改任何配置。需要只读凭据：gh 登录态（gh auth login）或 GITHUB_TOKEN。
set -euo pipefail

ROOT_DIR="$(cd "$(dirname "${BASH_SOURCE[0]}")/.." && pwd)"
EXPECTED="$ROOT_DIR/root/ruleset.json"
OWNER="${OWNER:-ralf003}"
REPO="${REPO:-PPTForge}"

if ! command -v python3 >/dev/null 2>&1; then
  echo "错误：需要 python3 解析 ruleset JSON" >&2
  exit 2
fi

LIVE="$(mktemp)"
trap 'rm -f "$LIVE"' EXIT

if command -v gh >/dev/null 2>&1 && gh auth status >/dev/null 2>&1; then
  NAME="$(python3 -c 'import json,sys; print(json.load(open(sys.argv[1], encoding="utf-8"))["name"])' "$EXPECTED")"
  ID="$(gh api "repos/$OWNER/$REPO/rulesets" --jq ".[] | select(.name == \"$NAME\") | .id" | head -n1)"
  if [ -z "$ID" ]; then
    echo "漂移：未找到名为 '$NAME' 的 ruleset" >&2
    exit 1
  fi
  gh api "repos/$OWNER/$REPO/rulesets/$ID" > "$LIVE"
elif [[ -n "${GITHUB_TOKEN:-}" ]]; then
  NAME="$(python3 -c 'import json,sys; print(json.load(open(sys.argv[1], encoding="utf-8"))["name"])' "$EXPECTED")"
  ID="$(curl -fsSL \
    -H "Authorization: Bearer $GITHUB_TOKEN" \
    -H "Accept: application/vnd.github+json" \
    -H "X-GitHub-Api-Version: 2022-11-28" \
    "https://api.github.com/repos/$OWNER/$REPO/rulesets" \
    | python3 -c 'import json,sys; name=sys.argv[1]; print(next((str(r["id"]) for r in json.load(sys.stdin) if r.get("name") == name), ""))' "$NAME")"
  if [ -z "$ID" ]; then
    echo "漂移：未找到名为 '$NAME' 的 ruleset" >&2
    exit 1
  fi
  curl -fsSL \
    -H "Authorization: Bearer $GITHUB_TOKEN" \
    -H "Accept: application/vnd.github+json" \
    -H "X-GitHub-Api-Version: 2022-11-28" \
    "https://api.github.com/repos/$OWNER/$REPO/rulesets/$ID" > "$LIVE"
else
  echo "错误：未检测到 gh 登录态或 GITHUB_TOKEN，无法读取 live ruleset。" >&2
  exit 1
fi

python3 - "$EXPECTED" "$LIVE" <<'PY'
import json
import sys


def load(path):
    with open(path, encoding="utf-8") as handle:
        return json.load(handle)


def summary(doc):
    checks = []
    for rule in doc.get("rules", []):
        if rule.get("type") == "required_status_checks":
            params = rule.get("parameters", {})
            for item in params.get("required_status_checks", []):
                checks.append(item.get("context"))
    return {
        "name": doc.get("name"),
        "target": doc.get("target"),
        "enforcement": doc.get("enforcement"),
        "refs": sorted((doc.get("conditions", {}).get("ref_name", {}).get("include") or [])),
        "rule_types": sorted(rule.get("type", "") for rule in doc.get("rules", [])),
        "required_checks": sorted(checks),
        "strict": any(
            rule.get("type") == "required_status_checks"
            and rule.get("parameters", {}).get("strict_required_status_checks_policy") is True
            for rule in doc.get("rules", [])
        ),
        "bypass_actors": len(doc.get("bypass_actors") or []),
    }


expected = summary(load(sys.argv[1]))
live = summary(load(sys.argv[2]))
problems = [
    f"{key}: expected={expected[key]!r} live={live[key]!r}"
    for key in expected
    if expected[key] != live[key]
]
if problems:
    print("漂移：live ruleset 与 root/ruleset.json 不一致：", file=sys.stderr)
    for item in problems:
        print(f" - {item}", file=sys.stderr)
    sys.exit(1)
print("OK：live ruleset 与 root/ruleset.json 一致")
PY
