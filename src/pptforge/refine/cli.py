"""Refine CLI 入口：RF-003 提供 `diagnose`（主 CLI 接入在 RF-007）。

用法：
    python -m pptforge.refine.cli diagnose <source.pptx>
        [--report report.json] [--markdown report.md] [--page-limit N]

退出码：0 成功产出报告；2 输入或环境不可用（缺文件/坏 PPTX/非法参数），
诊断本身只读不改文件，发现项不作为进程失败（由报告与后续门禁裁决）。
"""

from __future__ import annotations

import argparse
import sys
from collections.abc import Sequence

from pptforge.refine.diagnose import diagnose_file
from pptforge.refine.report import write_json_report, write_markdown_report


def _build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        prog="pptforge-refine",
        description="PPTForge Refine 子命令（RF-003: diagnose）",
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
    return parser


def main(argv: Sequence[str] | None = None) -> int:
    parser = _build_parser()
    try:
        args = parser.parse_args(list(argv) if argv is not None else None)
    except SystemExit as exc:
        return int(exc.code) if isinstance(exc.code, int) else 2
    if args.command != "diagnose":
        parser.error(f"不支持的命令：{args.command}")
        return 2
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


if __name__ == "__main__":
    raise SystemExit(main())
