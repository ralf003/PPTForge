"""Refine CLI 入口：RF-003 `diagnose`、RF-005 `plan`（主 CLI 接入在 RF-007）。

用法：
    python -m pptforge.refine.cli diagnose <source.pptx>
        [--report report.json] [--markdown report.md] [--page-limit N]
    python -m pptforge.refine.cli plan <source.pptx>
        [--template template.pptx] [--content-mode verbatim|normalize|rewrite]
        [--page-limit N] [--out plan.json]

退出码：0 成功产出；2 输入或环境不可用（缺文件/坏 PPTX/非法参数）；
命令只读不改源文件，发现项不作为进程失败（由报告与后续门禁裁决）。
"""

from __future__ import annotations

import argparse
import sys
from collections.abc import Sequence

from pptforge.refine.diagnose import diagnose_file
from pptforge.refine.plan import CONTENT_MODES, plan_deck, write_plan_json
from pptforge.refine.report import write_json_report, write_markdown_report


def _build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        prog="pptforge-refine",
        description="PPTForge Refine 子命令（diagnose / plan）",
    )
    sub = parser.add_subparsers(dest="command", required=True)
    diag = sub.add_parser("diagnose", help="只读诊断现有 PPTX，输出 JSON/Markdown 报告")
    diag.add_argument("source", help="源 PPTX 路径（只读）")
    diag.add_argument("--report", dest="json_report", help="写入 JSON 报告的路径")
    diag.add_argument("--markdown", dest="markdown_report", help="写入 Markdown 报告的路径")
    diag.add_argument(
        "--page-limit",
        type=int,
        default=None,
        help="页数目标上限（超过则报 RD005）",
    )
    plan = sub.add_parser("plan", help="生成可审阅改造计划（JSON，只读）")
    plan.add_argument("source", help="源 PPTX 路径（只读）")
    plan.add_argument("--template", help="目标模板 PPTX 路径（可选，优先于源主题）")
    plan.add_argument(
        "--content-mode",
        choices=CONTENT_MODES,
        default="verbatim",
        help="内容模式（默认 verbatim）",
    )
    plan.add_argument(
        "--page-limit",
        type=int,
        default=None,
        help="页数目标上限（超过则在计划里登记 needs_user）",
    )
    plan.add_argument(
        "--out",
        dest="plan_out",
        default=None,
        help="写入计划 JSON 的路径（省略则打印到 stdout）",
    )
    return parser


def _run_diagnose(args: argparse.Namespace) -> int:
    try:
        report = diagnose_file(args.source, page_limit=args.page_limit)
    except (FileNotFoundError, ValueError) as exc:
        print(f"错误：{exc}", file=sys.stderr)
        return 2
    wrote = False
    try:
        if args.json_report:
            write_json_report(report, args.json_report)
            wrote = True
        if args.markdown_report:
            write_markdown_report(report, args.markdown_report)
            wrote = True
    except OSError as exc:
        print(f"错误：写入报告失败：{exc}", file=sys.stderr)
        return 2
    if not wrote:
        print(report.to_json())
    else:
        summary = report.counts()
        print(
            f"diagnose 完成：{report.slide_count} 页，{summary['total']} 条发现"
            f"（critical {summary['critical']} / warning {summary['warning']} / "
            f"info {summary['info']}）"
        )
    return 0


def _run_plan(args: argparse.Namespace) -> int:
    try:
        plan = plan_deck(
            args.source,
            template=args.template,
            content_mode=args.content_mode,
            page_limit=args.page_limit,
        )
    except (FileNotFoundError, ValueError) as exc:
        print(f"错误：{exc}", file=sys.stderr)
        return 2
    if args.plan_out:
        try:
            write_plan_json(plan, args.plan_out)
        except OSError as exc:
            print(f"错误：写入计划失败：{exc}", file=sys.stderr)
            return 2
        print(
            f"plan 完成：{len(plan.pages)} 页计划，"
            f"unsupported {len(plan.unsupported)}，needs_user {len(plan.needs_user)}"
        )
    else:
        print(plan.to_json())
    return 0


def main(argv: Sequence[str] | None = None) -> int:
    parser = _build_parser()
    try:
        args = parser.parse_args(list(argv) if argv is not None else None)
    except SystemExit as exc:
        return int(exc.code) if isinstance(exc.code, int) else 2
    if args.command == "diagnose":
        return _run_diagnose(args)
    if args.command == "plan":
        return _run_plan(args)
    parser.error(f"不支持的命令：{args.command}")
    return 2


if __name__ == "__main__":
    raise SystemExit(main())
