"""Refine CLI 入口：`diagnose` / `plan` / `transform` / `normalize` / `rewrite`
（主 CLI 接入在 RF-007；normalize/rewrite 报告子命令见 RF-011）。

用法：
    python -m pptforge.refine.cli diagnose <source.pptx>
        [--report report.json] [--markdown report.md] [--page-limit N]
    python -m pptforge.refine.cli plan <source.pptx>
        [--template template.pptx] [--content-mode verbatim|normalize|rewrite]
        [--page-limit N] [--out plan.json]
    python -m pptforge.refine.cli transform <source.pptx> --out out.pptx
        [--template template.pptx] [--content-mode verbatim|normalize]
        [--normalize-report report.json] [--page-limit N] [--report report.json]
    python -m pptforge.refine.cli normalize <source.pptx>
        [--rules r1,r2] [--protected-term TERM ...] [--confirm] [--out report.json]
    python -m pptforge.refine.cli rewrite <source.pptx>
        [--replay replay.json] [--max-attempts N] [--protected-term TERM ...]
        [--confirm] [--out report.json]

退出码：0 成功产出；2 输入或环境不可用（缺文件/坏 PPTX/非法参数/rewrite 未完成）；
命令只读不改源文件，发现项不作为进程失败（由报告与后续门禁裁决）；
rewrite 的 blocked_external/failed 视为失败闭合（返回 2 且不写 --out 报告）。
"""

from __future__ import annotations

import argparse
import json
import os
import sys
import tempfile
from collections.abc import Sequence
from pathlib import Path

from pptforge.refine.diagnose import diagnose_file
from pptforge.refine.extract import extract_deck
from pptforge.refine.normalize import (
    DEFAULT_RULES,
    NormalizeReport,
    TextChangeRecord,
    normalize_ir,
)
from pptforge.refine.plan import CONTENT_MODES, plan_deck, write_plan_json
from pptforge.refine.report import write_json_report, write_markdown_report
from pptforge.refine.rewrite import rewrite_ir
from pptforge.refine.transform import transform_deck, write_transform_report
from pptforge.roles.llm import ReplayBackend


def _build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        prog="pptforge-refine",
        description="PPTForge Refine 子命令（diagnose / plan / transform / normalize / rewrite）",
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
    diag.add_argument(
        "--preserve-theme-shapes",
        action="store_true",
        help="opt-in：按原生对象解析 p:style 主题形状（默认旧行为报告 unsupported）",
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
    plan.add_argument(
        "--split-overflow-text",
        dest="split_overflow_text",
        action="store_true",
        help="单元素超容量文本按段/句自动拆页（opt-in；默认走 needs_user 人工确认）",
    )
    plan.add_argument(
        "--strategy",
        choices=("preserve", "optimize"),
        default="preserve",
        help="优化策略：preserve 保真重建（默认）；optimize 按骨架/卡片布局重排",
    )
    plan.add_argument(
        "--preserve-theme-shapes",
        action="store_true",
        help=(
            "opt-in：原生保留 p:style 主题形状并启用卡片/多栏安全布局优化"
            "（默认保持旧行为与旧测试契约）"
        ),
    )
    transform = sub.add_parser(
        "transform",
        help="按计划把源 PPTX 重建为新的原生可编辑 PPTX（verbatim / 已确认 normalize）",
    )
    transform.add_argument("source", help="源 PPTX 路径（只读）")
    transform.add_argument("--out", dest="transform_out", required=True, help="输出 PPTX 路径")
    transform.add_argument("--template", help="目标模板 PPTX 路径（可选，优先于源主题）")
    transform.add_argument(
        "--content-mode",
        choices=CONTENT_MODES,
        default="verbatim",
        help="内容模式（verbatim；normalize 需配合 --normalize-report）",
    )
    transform.add_argument(
        "--normalize-report",
        dest="normalize_report",
        default=None,
        help="已确认的 normalize 报告 JSON（仅配合 --content-mode normalize）",
    )
    transform.add_argument(
        "--protected-term",
        dest="protected_terms",
        action="append",
        default=[],
        help="normalize 报告必须包含的受保护术语（可重复；仅 --content-mode normalize）",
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
    transform.add_argument(
        "--split-overflow-text",
        dest="split_overflow_text",
        action="store_true",
        help="单元素超容量文本按段/句自动拆页（opt-in；默认走 needs_user 人工确认）",
    )
    transform.add_argument(
        "--strategy",
        choices=("preserve", "optimize"),
        default="preserve",
        help="优化策略：preserve 保真重建（默认）；optimize 按骨架/卡片布局重排",
    )
    transform.add_argument(
        "--preserve-theme-shapes",
        action="store_true",
        help=(
            "opt-in：原生保留 p:style 主题形状并启用卡片/多栏安全布局优化"
            "（默认保持旧行为与旧测试契约）"
        ),
    )
    transform.add_argument(
        "--verify-quality",
        action="store_true",
        help=(
            "交付级质量门：静态门/OOXML/真实渲染视觉门写入报告 quality 段；"
            "硬门失败阻断交付（退出码 2），渲染工具缺失显式标注 unavailable"
        ),
    )
    normalize = sub.add_parser(
        "normalize", help="只读生成确定性规范化建议报告（未确认不落地）"
    )
    normalize.add_argument("source", help="源 PPTX 路径（只读）")
    normalize.add_argument(
        "--rules",
        default=",".join(DEFAULT_RULES),
        help="逗号分隔的规范化规则（默认全部：" + ", ".join(DEFAULT_RULES) + "）",
    )
    normalize.add_argument(
        "--protected-term",
        dest="protected_terms",
        action="append",
        default=[],
        help="受保护术语（可重复；处理时原样保留）",
    )
    normalize.add_argument(
        "--confirm",
        action="store_true",
        help="标记建议为已确认（仅影响报告 status，不改源文件）",
    )
    normalize.add_argument(
        "--out",
        dest="report_out",
        default=None,
        help="写入报告 JSON 的路径（省略则打印到 stdout）",
    )
    rewrite = sub.add_parser(
        "rewrite", help="只读生成结构化改写建议报告（需 LLM 后端或 --replay）"
    )
    rewrite.add_argument("source", help="源 PPTX 路径（只读）")
    rewrite.add_argument(
        "--protected-term",
        dest="protected_terms",
        action="append",
        default=[],
        help="受保护术语（可重复；数字/引用自动保护）",
    )
    rewrite.add_argument(
        "--confirm",
        action="store_true",
        help="标记建议为已确认（仅影响报告 status，不改源文件）",
    )
    rewrite.add_argument(
        "--max-attempts",
        type=int,
        default=2,
        help="输出非法/后端异常时的最大尝试次数（默认 2）",
    )
    rewrite.add_argument(
        "--replay",
        default=None,
        help='Replay JSON 文件（离线确定性回放，格式 {"responses": {...}, "default": ""}）',
    )
    rewrite.add_argument(
        "--out",
        dest="report_out",
        default=None,
        help="写入报告 JSON 的路径（省略则打印到 stdout）",
    )
    return parser


def _run_diagnose(args: argparse.Namespace) -> int:
    try:
        if getattr(args, "preserve_theme_shapes", False):
            from pptforge.refine.diagnose import diagnose_ir
            from pptforge.refine.extract import (
                extract_deck as extract_deck_opt_in,
            )

            report = diagnose_ir(
                extract_deck_opt_in(args.source, preserve_theme_shapes=True),
                page_limit=args.page_limit,
            )
        else:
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
            strategy=args.strategy,
            preserve_theme_shapes=args.preserve_theme_shapes,
            page_limit=args.page_limit,
            split_text=args.split_overflow_text,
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


def parse_rules(raw: str) -> tuple[str, ...]:
    rules = tuple(item.strip() for item in raw.split(",") if item.strip())
    if not rules:
        raise ValueError("--rules 至少要指定一个规范化规则")
    return rules


def _validate_out_path(raw: str | None, source: str) -> Path | None:
    if not raw:
        return None
    path = Path(raw)
    if path.suffix.lower() != ".json":
        raise ValueError("--out 路径必须以 .json 结尾")
    if _same_path(path, Path(source)):
        raise ValueError("--out 路径不能与源文件相同（源文件只读）")
    return path


def _atomic_write_json(path: Path, content: str) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    fd, tmp_name = tempfile.mkstemp(
        prefix=f".{path.name}.", suffix=".tmp", dir=str(path.parent)
    )
    try:
        with os.fdopen(fd, "w", encoding="utf-8") as handle:
            handle.write(content)
            handle.flush()
            os.fsync(handle.fileno())
        os.replace(tmp_name, path)
    except BaseException:
        try:
            os.unlink(tmp_name)
        except OSError:
            pass
        raise


def load_replay(raw_path: str | Path) -> ReplayBackend:
    path = Path(raw_path)
    if not path.is_file():
        raise FileNotFoundError(f"Replay 文件不存在：{path}")
    try:
        data = json.loads(path.read_text(encoding="utf-8"))
    except json.JSONDecodeError as exc:
        raise ValueError(f"Replay 文件不是合法 JSON：{exc}") from exc
    if not isinstance(data, dict):
        raise ValueError('Replay 文件必须是 JSON 对象：{"responses": {...}, "default": ""}')
    unknown = sorted(set(data) - {"responses", "default"})
    if unknown:
        raise ValueError(f"Replay 文件含未知字段：{', '.join(unknown)}")
    responses = data.get("responses", {})
    default = data.get("default", "")
    if not isinstance(responses, dict) or not all(
        isinstance(key, str) and isinstance(value, str)
        for key, value in responses.items()
    ):
        raise ValueError("Replay 文件 responses 必须是字符串到字符串的对象")
    if not isinstance(default, str):
        raise ValueError("Replay 文件 default 必须是字符串")
    return ReplayBackend(responses=dict(responses), default=default)


def load_normalize_report(raw_path: str | Path) -> NormalizeReport:
    path = Path(raw_path)
    if not path.is_file():
        raise FileNotFoundError(f"normalize 报告不存在：{path}")
    try:
        data = json.loads(path.read_text(encoding="utf-8"))
    except json.JSONDecodeError as exc:
        raise ValueError(f"normalize 报告不是合法 JSON：{exc}") from exc
    if not isinstance(data, dict):
        raise ValueError("normalize 报告必须是 JSON 对象")
    expected = {
        "schema_version",
        "source_path",
        "source_sha256",
        "confirmed",
        "status",
        "protected_terms",
        "changes",
    }
    unknown = sorted(set(data) - expected)
    if unknown:
        raise ValueError(f"normalize 报告含未知字段：{', '.join(unknown)}")
    missing = sorted((expected - {"source_path"}) - set(data))
    if missing:
        raise ValueError(f"normalize 报告缺少字段：{', '.join(missing)}")
    schema_version = data["schema_version"]
    if not isinstance(schema_version, int) or isinstance(schema_version, bool):
        raise ValueError("normalize 报告字段 schema_version 必须是整数")
    source_path = data.get("source_path", "")
    if not isinstance(source_path, str):
        raise ValueError("normalize 报告字段 source_path 必须是字符串")
    source_sha256 = data["source_sha256"]
    if not isinstance(source_sha256, str):
        raise ValueError("normalize 报告字段 source_sha256 必须是字符串")
    confirmed = data["confirmed"]
    if not isinstance(confirmed, bool):
        raise ValueError("normalize 报告字段 confirmed 必须是布尔值")
    status = data["status"]
    if not isinstance(status, str):
        raise ValueError("normalize 报告字段 status 必须是字符串")
    protected_terms = data["protected_terms"]
    if not isinstance(protected_terms, list) or not all(
        isinstance(term, str) for term in protected_terms
    ):
        raise ValueError("normalize 报告字段 protected_terms 必须是字符串数组")
    raw_changes = data["changes"]
    if not isinstance(raw_changes, list):
        raise ValueError("normalize 报告字段 changes 必须是数组")
    changes: list[TextChangeRecord] = []
    change_keys = {"page", "element_id", "target", "before", "after", "rules", "confirmed"}
    for idx, item in enumerate(raw_changes):
        if not isinstance(item, dict):
            raise ValueError(f"normalize 报告 changes[{idx}] 必须是对象")
        unknown_change = sorted(set(item) - change_keys)
        if unknown_change:
            raise ValueError(
                f"normalize 报告 changes[{idx}] 含未知字段：{', '.join(unknown_change)}"
            )
        missing_change = sorted(change_keys - set(item))
        if missing_change:
            raise ValueError(
                f"normalize 报告 changes[{idx}] 缺少字段：{', '.join(missing_change)}"
            )
        page = item["page"]
        if page is not None and (not isinstance(page, int) or isinstance(page, bool)):
            raise ValueError(f"normalize 报告 changes[{idx}].page 必须是整数或 null")
        element_id = item["element_id"]
        if element_id is not None and not isinstance(element_id, str):
            raise ValueError(
                f"normalize 报告 changes[{idx}].element_id 必须是字符串或 null"
            )
        target = item["target"]
        before = item["before"]
        after = item["after"]
        if (
            not isinstance(target, str)
            or not isinstance(before, str)
            or not isinstance(after, str)
        ):
            raise ValueError(
                f"normalize 报告 changes[{idx}] 的 target/before/after 必须是字符串"
            )
        rules = item["rules"]
        if not isinstance(rules, list) or not all(isinstance(rule, str) for rule in rules):
            raise ValueError(f"normalize 报告 changes[{idx}].rules 必须是字符串数组")
        change_confirmed = item["confirmed"]
        if not isinstance(change_confirmed, bool):
            raise ValueError(f"normalize 报告 changes[{idx}].confirmed 必须是布尔值")
        changes.append(
            TextChangeRecord(
                page=page,
                element_id=element_id,
                target=target,
                before=before,
                after=after,
                rules=list(rules),
                confirmed=change_confirmed,
            )
        )
    return NormalizeReport(
        schema_version=schema_version,
        source_path=source_path,
        source_sha256=source_sha256,
        confirmed=confirmed,
        status=status,
        protected_terms=list(protected_terms),
        changes=changes,
    )


def run_normalize(args: argparse.Namespace) -> int:
    try:
        rules = parse_rules(args.rules)
        out_path = _validate_out_path(args.report_out, args.source)
        ir = extract_deck(args.source)
        report = normalize_ir(
            ir,
            protected_terms=args.protected_terms,
            confirm=args.confirm,
            rules=rules,
        )
    except (FileNotFoundError, ValueError) as exc:
        print(f"错误：{exc}", file=sys.stderr)
        return 2
    if out_path is not None:
        try:
            _atomic_write_json(out_path, report.to_json() + "\n")
        except OSError as exc:
            print(f"错误：写入 normalize 报告失败：{exc}", file=sys.stderr)
            return 2
        print(
            f"normalize 完成：status={report.status}，changes {len(report.changes)}，"
            f"output {out_path}"
        )
    else:
        print(report.to_json())
    return 0


def run_rewrite(args: argparse.Namespace) -> int:
    try:
        out_path = _validate_out_path(args.report_out, args.source)
        backend = load_replay(args.replay) if args.replay else None
        ir = extract_deck(args.source)
        report = rewrite_ir(
            ir,
            backend=backend,
            confirm=args.confirm,
            protected_terms=args.protected_terms,
            max_attempts=args.max_attempts,
        )
    except (FileNotFoundError, ValueError) as exc:
        print(f"错误：{exc}", file=sys.stderr)
        return 2
    if report.status in ("blocked_external", "failed"):
        reason = "；".join(report.errors) or report.status
        print(f"错误：rewrite 未完成（{report.status}）：{reason}", file=sys.stderr)
        return 2
    if out_path is not None:
        try:
            _atomic_write_json(out_path, report.to_json() + "\n")
        except OSError as exc:
            print(f"错误：写入 rewrite 报告失败：{exc}", file=sys.stderr)
            return 2
        print(
            f"rewrite 完成：status={report.status}，changes {len(report.changes)}，"
            f"backend={report.backend}，output {out_path}"
        )
    else:
        print(report.to_json())
    return 0


def _run_transform(args: argparse.Namespace) -> int:
    if args.normalize_report and args.content_mode != "normalize":
        print(
            "错误：--normalize-report 仅用于 --content-mode normalize",
            file=sys.stderr,
        )
        return 2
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
        normalize_report = (
            load_normalize_report(args.normalize_report)
            if args.normalize_report
            else None
        )
        plan = plan_deck(
            args.source,
            template=args.template,
            content_mode=args.content_mode,
            strategy=args.strategy,
            preserve_theme_shapes=args.preserve_theme_shapes,
            page_limit=args.page_limit,
            split_text=args.split_overflow_text,
        )
        report = transform_deck(
            args.source,
            args.transform_out,
            template=args.template,
            plan=plan,
            content_mode=args.content_mode,
            normalize_report=normalize_report,
            required_protected_terms=args.protected_terms,
            split_text=args.split_overflow_text,
            strategy=args.strategy,
            preserve_theme_shapes=args.preserve_theme_shapes,
            verify_quality=args.verify_quality,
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
    coverage = report.coverage
    degraded = coverage.get("degraded", 0)
    degraded_part = f"degraded {degraded}，" if degraded else ""
    print(
        f"transform 完成：{report.slides_written} 页，"
        f"preserved {coverage.get('preserved', 0)}/{coverage.get('total', 0)}，"
        f"{degraded_part}unsupported {len(report.unsupported)}，output {report.output_path}"
    )
    if args.verify_quality and report.quality is not None:
        if report.quality.get("render") == "unavailable":
            print("提示：渲染环境不可用，视觉门未执行（待渲染验证）")
        else:
            print("交付质量门通过：静态门/OOXML/视觉门")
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
    if args.command == "normalize":
        return run_normalize(args)
    if args.command == "rewrite":
        return run_rewrite(args)
    parser.error(f"不支持的命令：{args.command}")
    return 2


if __name__ == "__main__":
    raise SystemExit(main())
