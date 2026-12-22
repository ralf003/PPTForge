"""Refine CLI 入口：`diagnose` / `plan` / `transform`（主 CLI 接入在 RF-007）。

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
from pathlib import Path

from pptforge.refine.diagnose import diagnose_file
from pptforge.refine.plan import CONTENT_MODES, plan_deck, write_plan_json
from pptforge.refine.report import write_json_report, write_markdown_report
from pptforge.refine.transform import transform_deck, write_transform_report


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
    transform = sub.add_parser(
        "transform", help="按计划把源 PPTX 重建为新的原生可编辑 PPTX（verbatim 核心）"
    )
    transform.add_argument("source", help="源 PPTX 路径（只读）")
    transform.add_argument("--out", dest="transform_out", required=True, help="输出 PPTX 路径")
    transform.add_argument("--template", help="目标模板 PPTX 路径（可选，优先于源主题）")
    transform.add_argument(
        "--content-mode",
        choices=CONTENT_MODES,
        default="verbatim",
        help="内容模式（transform v1 仅支持 verbatim）",
    )
    transform.add_argument(
        "--page-limit",
        type=int,
        default=None,
        help=(
            "页数目标上限（软提示：超限仅写入计划 needs_user 提示，"
            "不阻断 transform；硬阻断项为单元素超容量拆页）"
        ),
    )
    transform.add_argument(
        "--report",
        dest="transform_report",
        default=None,
        help="写入 transform 覆盖报告 JSON 的路径（可选）",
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


def _same_path(first: Path, second: Path) -> bool:
    if first.resolve() == second.resolve():
        return True
    try:
        return first.samefile(second)
    except OSError:
        return False


def _run_transform(args: argparse.Namespace) -> int:
    if args.transform_report:
        report_path = Path(args.transform_report)
        if report_path.suffix.lower() != ".json":
            print("错误：--report 路径必须以 .json 结尾", file=sys.stderr)
            return 2
        protected_paths = [Path(args.source), Path(args.transform_out)]
        if args.template:
            protected_paths.append(Path(args.template))
        if any(_same_path(report_path, protected) for protected in protected_paths):
            print(
                "错误：--report 路径不能与源/模板/输出文件相同",
                file=sys.stderr,
            )
            return 2
    try:
        plan = plan_deck(
            args.source,
            template=args.template,
            content_mode=args.content_mode,
            page_limit=args.page_limit,
        )
        report = transform_deck(
            args.source,
            args.transform_out,
            template=args.template,
            plan=plan,
            content_mode=args.content_mode,
        )
    except Exception as exc:
        print(f"错误：{exc}", file=sys.stderr)
        return 2
    if args.transform_report:
        try:
            write_transform_report(report, args.transform_report)
        except (OSError, ValueError) as exc:
            print(f"错误：写入 transform 报告失败：{exc}", file=sys.stderr)
            return 2
    print(
        f"transform 完成：{report.slides_written} 页，"
        f"preserved {report.coverage.get('preserved', 0)}/{report.coverage.get('total', 0)}，"
        f"unsupported {len(report.unsupported)}，output {report.output_path}"
    )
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
    if args.command == "transform":
        return _run_transform(args)
    parser.error(f"不支持的命令：{args.command}")
    return 2


if __name__ == "__main__":
    raise SystemExit(main())
