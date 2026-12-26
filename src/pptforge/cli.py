"""命令行入口：doctor 环境自检、build 渲染、validate 校验。"""

from __future__ import annotations

import argparse
import importlib.metadata
import json
import math
import os
import re
import shutil
import sys
import tempfile
from collections.abc import Sequence
from pathlib import Path
from typing import Any, NoReturn

from pptforge import __version__
from pptforge.engine.preview import PreviewUnavailableError
from pptforge.engine.renderer import Renderer
from pptforge.engine.verify import verify_deck
from pptforge.gates.ooxml_schema import SchemaValidatorUnavailable
from pptforge.models import Deck
from pptforge.roles.reviewer import Reviewer
from pptforge.theme import FONT_FAMILY


class _ArgumentParser(argparse.ArgumentParser):
    """参数错误统一输出中文 `错误：` 前缀并返回 rc=2。"""

    def error(self, message: str) -> NoReturn:
        self.exit(2, f"错误：参数错误：{message}\n")


def _check(name: str, ok: bool, detail: str, critical: bool = True) -> tuple[bool, str]:
    mark = "OK " if ok else ("!! " if critical else "WARN")
    return bool(critical and not ok), f"[{mark}] {name}: {detail}"


def cmd_doctor() -> int:
    rows: list[tuple[bool, str]] = []

    rows.append(
        _check(
            "Python",
            sys.version_info >= (3, 11),
            f"{sys.version.split()[0]}（需要 >=3.11）",
        )
    )

    for pkg in ("python-pptx", "PyYAML"):
        try:
            rows.append(_check(pkg, True, importlib.metadata.version(pkg)))
        except importlib.metadata.PackageNotFoundError:
            rows.append(_check(pkg, False, "未安装"))

    soffice = shutil.which("soffice")
    rows.append(
        _check(
            "LibreOffice/soffice",
            soffice is not None,
            soffice or "未找到（渲染回看需要，可选）",
            critical=False,
        )
    )

    # 字体：检查本地是否有微软雅黑；无则说明 Windows 端正常、本地回退（预期内，仅警告）
    fc_match = shutil.which("fc-match")
    font_local = False
    if fc_match:
        import subprocess

        out = subprocess.run(
            ["fc-match", FONT_FAMILY], capture_output=True, text=True
        ).stdout
        font_local = FONT_FAMILY.replace(" ", "") in out.replace(" ", "") or "msyh" in out
    rows.append(
        _check(
            f"字体 {FONT_FAMILY}",
            font_local,
            "本地可用"
            if font_local
            else "本地未安装，PPTX 内已写字体名，Windows 端正常显示，本地渲染回退",
            critical=False,
        )
    )

    has_failure = any(row[0] for row in rows)
    print(f"PPTForge v{__version__} doctor")
    for _failed, line in rows:
        print(line)
    print("结果：" + ("环境就绪" if not has_failure else "存在关键缺失项，请按提示处理"))
    return 1 if has_failure else 0


def cmd_build(spec: Path, output: Path) -> int:
    deck = Deck.load(spec)
    problems = deck.validate()
    if problems:
        print("Spec 校验失败：")
        for p in problems:
            print(" - " + p)
        return 2
    out = Renderer().save(deck, output)
    print(f"已生成 {len(deck.pages)} 页：{out.resolve()}")
    return 0



def cmd_verify(
    spec: Path,
    output: Path,
    *,
    dpi: int = 110,
    preview_dir: Path | None = None,
    schema: bool = False,
    require_schema: bool = False,
    report_path: Path | None = None,
) -> int:
    """可执行交付验证：静态/OOXML 预检 → 渲染预览 → 视觉门 → 可选 SDK 校验。"""
    try:
        deck = Deck.load(spec)
    except (OSError, ValueError, KeyError) as exc:
        print(f"无法加载 spec：{spec}：{exc}")
        return 2
    problems = deck.validate()
    if problems:
        print("Spec 校验失败：")
        for p in problems:
            print(" - " + p)
        return 2
    try:
        result = verify_deck(
            deck,
            output,
            preview_dir=preview_dir,
            dpi=dpi,
            run_schema=schema or require_schema,
            require_schema=require_schema,
        )
    except PreviewUnavailableError as exc:
        print(f"无法执行视觉验证：{exc}")
        return 2
    except SchemaValidatorUnavailable as exc:
        print(f"无法执行 schema 校验：{exc}")
        return 2

    for page in result.visual_report.pages:
        print(
            f"P{page.page} 墨迹 {page.ink_ratio:.1%} / 最大空白块 {page.max_empty_ratio:.1%}"
        )
    if not result.gate_report.ok:
        print("静态/OOXML 预检未通过：")
        for issue in result.gate_report.issues:
            print(" - " + issue)
    if not result.visual_report.ok:
        print("视觉门未通过：")
        for issue in result.visual_report.issues:
            print(" - " + issue)
    if result.schema_status == "passed":
        print("Open XML SDK schema 校验通过")
    elif result.schema_status in ("failed", "error"):
        print(f"Open XML SDK schema 校验未通过（{result.schema_status}）：")
        for issue in (result.schema_report.issues if result.schema_report else []):
            print(" - " + issue)
    elif result.schema_status == "unavailable":
        for note in result.notes:
            print("提示：" + note)

    if report_path is not None:
        report_path.parent.mkdir(parents=True, exist_ok=True)
        report_path.write_text(
            json.dumps(result.summary(dpi), ensure_ascii=False, indent=2) + "\n",
            encoding="utf-8",
        )
    if result.ok:
        print(f"交付验证通过：{result.pptx.resolve()}（{len(result.pngs)} 页）")
        return 0
    return 1


def cmd_validate(spec: Path) -> int:
    deck = Deck.load(spec)
    problems = deck.validate()
    if problems:
        print("发现问题：")
        for p in problems:
            print(" - " + p)
        return 2
    print(f"Spec 合法：{len(deck.pages)} 页")
    return 0


def cmd_review(spec: Path, as_json: bool) -> int:
    """跑评审委员会；有 critical 时 exit 1。"""
    deck = Deck.load(spec)
    verdict = Reviewer().review(deck)
    if as_json:
        payload = {
            "ok": verdict.ok,
            "findings": [
                {
                    "code": f.code,
                    "severity": f.severity,
                    "target": f.target,
                    "message": f.message,
                    "fix": f.fix,
                }
                for f in verdict.findings
            ],
        }
        print(json.dumps(payload, ensure_ascii=False, indent=2))
    else:
        print(verdict.format())
        if verdict.ok:
            print("结果：评审通过")
        else:
            print(f"结果：{len(verdict.criticals)} 条 critical，未通过")
    return 0 if verdict.ok else 1


def _close_output_paths(
    deck_path: Path,
    report_path: Path | None,
    markdown_path: Path | None,
) -> None:
    """校验报告/标记输出路径（不能是目录/符号链接/源 PPTX/彼此同路径）。"""
    for option, path in (("--report", report_path), ("--markdown", markdown_path)):
        if path is None:
            continue
        if path.is_symlink():
            raise ValueError(f"{option} 不能是符号链接：{path}")
        if path.exists() and path.is_dir():
            raise ValueError(f"{option} 必须是文件路径，不能是目录：{path}")
        if path.resolve() == deck_path.resolve():
            raise ValueError(f"{option} 不能与源 PPTX 路径相同（源文件只读）：{path}")
    if (
        report_path is not None
        and markdown_path is not None
        and report_path.resolve() == markdown_path.resolve()
    ):
        raise ValueError("--report 与 --markdown 不能指向同一路径")


def _relative_or_name(target: Path, base_dir: Path | None) -> str:
    if base_dir is None:
        return target.name
    try:
        return target.resolve().relative_to(base_dir.resolve()).as_posix()
    except ValueError:
        return target.name


def _cmd_design_review(args: argparse.Namespace) -> int:
    from pptforge.design import (
        CriticError,
        DesignInputError,
        DesignValidationError,
        GatePolicy,
        HeuristicCritic,
        ProfileNotFoundError,
        ReplayError,
        ReplayVisualCritic,
        VisualCritic,
        VLMVisualCritic,
        attach_review_appendix,
        evaluate_editability,
        load_profile,
        render_critique_markdown,
        render_deck,
        review_deck,
        validate_dpi,
    )
    from pptforge.design.validation import redact_report_text

    deck_path = Path(args.spec)
    report_path = Path(args.report) if args.report is not None else None
    markdown_path = Path(args.markdown) if args.markdown is not None else None
    temp_render_dir: Path | None = None
    critic: VisualCritic
    render_result: Any = None
    try:
        raw_dpi: Any = getattr(args, "dpi", "110")
        if isinstance(raw_dpi, bool):
            raise ValueError("参数错误：DPI 必须是 72..300 的整数")
        if isinstance(raw_dpi, int):
            dpi_value = raw_dpi
        elif isinstance(raw_dpi, str) and re.fullmatch(
            r"[+-]?\d+", raw_dpi.strip()
        ):
            dpi_value = int(raw_dpi.strip())
        else:
            raise ValueError("参数错误：DPI 必须是 72..300 的整数")
        try:
            validate_dpi(dpi_value)
        except DesignInputError as exc:
            raise ValueError(f"参数错误：{exc}") from exc
        args.dpi = dpi_value
        raw_ratio: Any = getattr(args, "min_native_ratio", None)
        min_native_ratio_value: float | None = None
        if raw_ratio is not None:
            if isinstance(raw_ratio, bool) or not isinstance(
                raw_ratio, (str, int, float)
            ):
                raise ValueError(
                    "参数错误：--min-native-ratio 必须是 0..1 的有限数值"
                )
            try:
                ratio_value = float(raw_ratio)
            except (TypeError, ValueError) as exc:
                raise ValueError(
                    "参数错误：--min-native-ratio 必须是 0..1 的有限数值"
                ) from exc
            if not math.isfinite(ratio_value) or not 0.0 <= ratio_value <= 1.0:
                raise ValueError(
                    "参数错误：--min-native-ratio 必须是 0..1 的有限数值"
                )
            min_native_ratio_value = ratio_value
        args.min_native_ratio = min_native_ratio_value
        if not deck_path.is_file():
            raise DesignInputError("PPTX 文件不存在", code="pptx_missing")
        _close_output_paths(deck_path, report_path, markdown_path)
        if args.no_render and args.render_dir is not None:
            raise ValueError("--render-dir 与 --no-render 不能同时使用")
        try:
            profile = load_profile(args.profile)
        except ProfileNotFoundError as exc:
            raise ValueError(str(exc)) from exc
        if args.replay is not None and args.critic != "replay":
            raise ValueError("--replay 仅用于 --critic replay")
        if args.critic == "replay":
            if args.replay is None:
                raise ValueError("--critic replay 需要 --replay <json>")
            try:
                critic = ReplayVisualCritic.from_file(args.replay)
            except (ReplayError, CriticError, OSError, ValueError) as exc:
                raise ValueError(f"无法加载 replay 响应：{redact_report_text(str(exc))}") from exc
        elif args.critic == "vlm":
            if args.no_render:
                raise ValueError("--critic vlm 需要逐页渲染 PNG，不能与 --no-render 同时使用")
            try:
                critic = VLMVisualCritic.from_env()
            except CriticError as exc:
                raise DesignInputError(f"VLM 视觉评审不可用：{exc}", code="vlm_error") from exc
        else:
            critic = HeuristicCritic()

        policy_overrides: dict[str, Any] = {}
        if args.native_mode:
            policy_overrides.update(
                min_native_object_ratio=0.85,
                require_notes=True,
            )
        if min_native_ratio_value is not None:
            policy_overrides["min_native_object_ratio"] = min_native_ratio_value
        if args.require_notes:
            policy_overrides["require_notes"] = True
        try:
            policy = GatePolicy(**policy_overrides)
        except (DesignValidationError, ValueError) as exc:
            raise ValueError(f"语义门策略非法：{exc}") from exc
        gate_required = bool(
            args.require_editable
            or min_native_ratio_value is not None
            or args.require_notes
            or args.native_mode
        )

        renders: list[Path] | None = None
        persisted_render = False
        do_render = (not args.no_render) and (
            args.critic != "replay" or args.render_dir is not None
        )
        if do_render:
            if args.render_dir is not None:
                render_dir = Path(args.render_dir)
                persisted_render = True
            else:
                render_dir = Path(tempfile.mkdtemp(prefix="pptforge-review-render-"))
                temp_render_dir = render_dir
            render_result = render_deck(deck_path, render_dir, dpi=args.dpi)
            renders = list(render_result.pngs)

        review = review_deck(
            deck_path,
            renders=renders,
            profile=profile,
            critic=critic,
        )
        editability = evaluate_editability(deck_path, policy=policy)

        report_base = report_path.parent if report_path is not None else None
        if not do_render or render_result is None:
            render_info: dict[str, object] = {
                "rendered": False,
                "dpi": args.dpi,
                "pages": [],
                "files": [],
                "contact_sheet": None,
                "persisted": False,
            }
        else:
            render_info = {
                "rendered": True,
                "dpi": render_result.dpi,
                "pages": list(render_result.pages),
                "files": (
                    [
                        _relative_or_name(path, report_base)
                        for path in render_result.pngs
                    ]
                    if persisted_render
                    else []
                ),
                "contact_sheet": (
                    _relative_or_name(render_result.contact_sheet, report_base)
                    if persisted_render and render_result.contact_sheet is not None
                    else None
                ),
                "persisted": persisted_render,
            }
        appendix: dict[str, object] = {
            "critic": args.critic,
            "editability": editability.to_dict(),
            "render": render_info,
            "semantic_gate": {
                "required": gate_required,
                "ok": editability.ok,
                "issues": list(editability.issues),
            },
        }
        force_fail_reasons: list[str] = []
        if gate_required and not editability.ok:
            force_fail_reasons.append(
                "可编辑语义门未通过：" + "；".join(editability.issues[:3])
            )
        final_review = attach_review_appendix(
            review, appendix, force_fail_reasons=force_fail_reasons
        )

        contact_display: str | None = None
        if (
            persisted_render
            and render_result is not None
            and render_result.contact_sheet is not None
        ):
            contact_display = _relative_or_name(
                render_result.contact_sheet,
                markdown_path.parent if markdown_path is not None else None,
            )
        markdown_text = render_critique_markdown(
            final_review, contact_sheet_path=contact_display
        )

        outputs: list[tuple[Path, str]] = []
        if report_path is not None:
            outputs.append((report_path, final_review.to_json() + "\n"))
        if markdown_path is not None:
            outputs.append((markdown_path, markdown_text))
        if outputs:
            try:
                _write_outputs_atomically(outputs)
            except OSError as exc:
                raise DesignInputError(
                    f"写入报告失败：{redact_report_text(str(exc))}",
                    code="output_error",
                ) from exc

        if args.json:
            print(final_review.to_json())
        else:
            print(
                f"设计评审：verdict={final_review.verdict} "
                f"profile={final_review.profile_id} "
                f"总分={final_review.total_score:.2f} "
                f"置信度={final_review.confidence:.2f} "
                f"findings={len(final_review.findings)}"
            )
            gate_label = "阻断" if gate_required else "提示"
            print(
                f"可编辑语义门（{gate_label}）："
                + ("通过" if editability.ok else "未通过")
                + f"，原生对象比例 {editability.native_object_ratio:.2%}"
            )
            for issue in editability.issues:
                print(f" - {issue}")
            if outputs:
                print(
                    "报告已写入："
                    + "、".join(str(path) for path, _ in outputs)
                )
        return 0 if final_review.verdict == "pass" else 2
    except PreviewUnavailableError as exc:
        print(f"错误：{redact_report_text(str(exc))}", file=sys.stderr)
        return 2
    except (
        DesignInputError,
        DesignValidationError,
        CriticError,
        ValueError,
        TypeError,
    ) as exc:
        print(f"错误：{redact_report_text(str(exc))}", file=sys.stderr)
        return 2
    except Exception as exc:  # 兜底：任何异常都显式失败，避免留下假报告
        print(f"错误：设计评审失败：{redact_report_text(str(exc))}", file=sys.stderr)
        return 2
    finally:
        if temp_render_dir is not None:
            shutil.rmtree(temp_render_dir, ignore_errors=True)


def cmd_check_visual(
    pngs: Sequence[Path],
    min_ink: float | None,
    max_empty: float | None,
    roles: Sequence[str] | None = None,
) -> int:
    """对渲染后的逐页 PNG 跑视觉门：空页与大片留白。"""
    from pptforge.gates.visual import run_visual_gates

    missing = [p for p in pngs if not p.exists()]
    if missing:
        print("找不到渲染图：")
        for p in missing:
            print(" - " + str(p))
        return 2

    # 不显式给阈值时按页型分档：封面与分隔页的留白是设计，内容页的留白是缺陷
    report = run_visual_gates(pngs, roles=roles, min_ink=min_ink, max_empty=max_empty)
    for page in report.pages:
        print(
            f"P{page.page} 墨迹 {page.ink_ratio:.1%} / 最大空白块 {page.max_empty_ratio:.1%}"
        )
    if report.ok:
        print(f"视觉门通过：{len(report.pages)} 页")
        return 0
    print("视觉门未通过：")
    for issue in report.issues:
        print(" - " + issue)
    return 1



def _write_outputs_atomically(outputs: Sequence[tuple[Path, str]]) -> None:
    staged: list[tuple[Path, Path]] = []
    try:
        for target, content in outputs:
            target.parent.mkdir(parents=True, exist_ok=True)
            fd, tmp_name = tempfile.mkstemp(
                prefix=f".{target.name}.", suffix=".tmp", dir=str(target.parent)
            )
            with os.fdopen(fd, "w", encoding="utf-8") as handle:
                handle.write(content)
                handle.flush()
                os.fsync(handle.fileno())
            os.chmod(tmp_name, 0o644)
            staged.append((target, Path(tmp_name)))
        backups: list[tuple[Path, Path]] = []
        placed: list[Path] = []
        try:
            for target, tmp_path in staged:
                if target.exists():
                    bak = target.with_name(f".{target.name}.bak-{os.getpid()}")
                    os.replace(target, bak)
                    backups.append((target, bak))
                os.replace(tmp_path, target)
                placed.append(target)
        except OSError:
            for target in reversed(placed):
                try:
                    target.unlink()
                except OSError:
                    pass
            for target, bak in reversed(backups):
                try:
                    os.replace(bak, target)
                except OSError:
                    pass
            raise
        else:
            for _target, bak in backups:
                try:
                    bak.unlink()
                except OSError:
                    pass
    finally:
        for _target, tmp_path in staged:
            try:
                if tmp_path.exists():
                    tmp_path.unlink()
            except OSError:
                pass


def _refine_diagnose(args: argparse.Namespace) -> int:
    from pptforge.refine.diagnose import diagnose_file, diagnose_ir
    from pptforge.refine.extract import extract_deck
    from pptforge.refine.report import render_markdown

    try:
        if getattr(args, "preserve_theme_shapes", False):
            report = diagnose_ir(
                extract_deck(args.source, preserve_theme_shapes=True),
                page_limit=args.page_limit,
            )
        else:
            report = diagnose_file(args.source, page_limit=args.page_limit)
    except (FileNotFoundError, ValueError) as exc:
        print(f"错误：{exc}", file=sys.stderr)
        return 2
    wrote = False
    try:
        outputs: list[tuple[Path, str]] = []
        if args.report:
            outputs.append((Path(args.report), report.to_json() + "\n"))
        if args.markdown:
            outputs.append((Path(args.markdown), render_markdown(report)))
        if outputs:
            _write_outputs_atomically(outputs)
            wrote = True
    except OSError as exc:
        print(f"错误：写入报告失败：{exc}", file=sys.stderr)
        return 2
    if not wrote:
        print(report.to_json())
    else:
        print(f"refine diagnose 完成：{report.slide_count} 页，{len(report.findings)} 条发现")
    return 0


def _refine_plan(args: argparse.Namespace) -> int:
    from pptforge.refine.plan import plan_deck, write_plan_json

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
    if args.out:
        try:
            write_plan_json(plan, args.out)
        except OSError as exc:
            print(f"错误：写入计划失败：{exc}", file=sys.stderr)
            return 2
        print(f"refine plan 完成：{len(plan.pages)} 页计划 -> {args.out}")
    else:
        print(plan.to_json())
    return 0


def _refine_normalize(args: argparse.Namespace) -> int:
    from pptforge.refine.cli import run_normalize

    return run_normalize(args)


def _refine_rewrite(args: argparse.Namespace) -> int:
    from pptforge.refine.cli import run_rewrite

    return run_rewrite(args)


def _commit_delivery(
    staging: Path,
    out_dir: Path,
    files: Sequence[str],
    dirs: Sequence[str],
    prune: Sequence[str] = (),
) -> None:
    backup = Path(tempfile.mkdtemp(prefix=".refine-backup-", dir=str(out_dir)))
    backed: list[tuple[Path, Path]] = []
    placed: list[Path] = []
    keep_backup = False
    try:
        for name in tuple(files) + tuple(dirs):
            target = out_dir / name
            if target.exists():
                bak = backup / name
                os.replace(target, bak)
                backed.append((target, bak))
            os.replace(staging / name, target)
            placed.append(target)
        for name in prune:
            target = out_dir / name
            if target.exists():
                bak = backup / name
                os.replace(target, bak)
                backed.append((target, bak))
    except OSError as commit_exc:
        problems: list[str] = []
        for target in reversed(placed):
            try:
                if target.is_dir():
                    shutil.rmtree(target)
                elif target.exists():
                    target.unlink()
            except OSError as exc:
                problems.append(f"清理 {target} 失败：{exc}")
        for target, bak in reversed(backed):
            try:
                os.replace(bak, target)
            except OSError as exc:
                problems.append(f"恢复 {target} 失败：{exc}")
        if problems:
            keep_backup = True
            raise OSError(
                f"交付提交失败（{commit_exc}）且回滚不完整，备份保留在 {backup}："
                + "；".join(problems)
            ) from commit_exc
        raise
    finally:
        if not keep_backup:
            shutil.rmtree(backup, ignore_errors=True)


def _refine_transform(args: argparse.Namespace) -> int:
    from pptforge.refine.plan import plan_deck
    from pptforge.refine.transform import transform_deck, write_transform_report

    if args.normalize_report and args.content_mode != "normalize":
        print(
            "错误：--normalize-report 仅用于 --content-mode normalize",
            file=sys.stderr,
        )
        return 2
    if args.content_mode == "normalize" and not args.normalize_report:
        print(
            "错误：transform v1 仅支持 verbatim 模式（normalize 需显式传入"
            " --normalize-report）",
            file=sys.stderr,
        )
        return 2
    if args.content_mode == "rewrite":
        print(
            "错误：transform v1 仅支持 verbatim 模式（rewrite 由后续卡片实现）",
            file=sys.stderr,
        )
        return 2
    normalize_report = None
    if args.normalize_report:
        from pptforge.refine.cli import load_normalize_report

        try:
            normalize_report = load_normalize_report(args.normalize_report)
        except (FileNotFoundError, ValueError) as exc:
            print(f"错误：{exc}", file=sys.stderr)
            return 2
    if args.preview and (
        shutil.which("soffice") is None or shutil.which("pdftoppm") is None
    ):
        print(
            "错误：未找到 soffice/pdftoppm，无法执行 --preview（渲染环境不可用）",
            file=sys.stderr,
        )
        return 2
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
    out_dir = Path(args.out_dir)
    try:
        out_dir.mkdir(parents=True, exist_ok=True)
    except OSError as exc:
        print(f"错误：无法创建交付目录：{exc}", file=sys.stderr)
        return 2
    try:
        staging = Path(tempfile.mkdtemp(prefix=".refine-", dir=str(out_dir)))
    except OSError as exc:
        print(f"错误：无法创建交付暂存目录：{exc}", file=sys.stderr)
        return 2
    try:
        optimized = staging / "optimized.pptx"
        report = transform_deck(
            args.source,
            optimized,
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
        write_transform_report(report, staging / "report.json")
        content_map = {
            "schema_version": report.schema_version,
            "source_sha256": report.source_sha256,
            "coverage": report.coverage,
            "mappings": [mapping.to_dict() for mapping in report.mappings],
        }
        (staging / "content-map.json").write_text(
            json.dumps(content_map, ensure_ascii=False, indent=2) + "\n",
            encoding="utf-8",
        )
        if args.preview:
            from pptforge.engine.preview import preview_pptx

            try:
                preview_pptx(args.source, staging / "preview-before")
                preview_pptx(optimized, staging / "preview-after")
            except Exception as exc:
                print(f"错误：预览渲染失败：{exc}", file=sys.stderr)
                return 2
        delivery_dirs = ("preview-before", "preview-after") if args.preview else ()
        prune_dirs = () if args.preview else ("preview-before", "preview-after")
        _commit_delivery(
            staging,
            out_dir,
            ("optimized.pptx", "report.json", "content-map.json"),
            delivery_dirs,
            prune_dirs,
        )
    except (FileNotFoundError, ValueError, OSError) as exc:
        print(f"错误：{exc}", file=sys.stderr)
        return 2
    finally:
        shutil.rmtree(staging, ignore_errors=True)
    degraded = report.coverage.get("degraded", 0)
    degraded_part = f"（degraded {degraded}）" if degraded else ""
    print(
        f"refine transform 完成：{report.slides_written} 页，"
        f"preserved {report.coverage.get('preserved', 0)}/{report.coverage.get('total', 0)}"
        f"{degraded_part} -> {out_dir}"
    )
    if args.verify_quality and report.quality is not None:
        if report.quality.get("render") == "unavailable":
            print("提示：渲染环境不可用，视觉门未执行（待渲染验证）")
        else:
            print("交付质量门通过：静态门/OOXML/视觉门")
    return 0


def cmd_refine(args: argparse.Namespace) -> int:
    if args.refine_command == "diagnose":
        return _refine_diagnose(args)
    if args.refine_command == "plan":
        return _refine_plan(args)
    if args.refine_command == "transform":
        return _refine_transform(args)
    if args.refine_command == "normalize":
        return _refine_normalize(args)
    if args.refine_command == "rewrite":
        return _refine_rewrite(args)
    return 2

def _cmd_plan(args: argparse.Namespace) -> int:
    from pptforge.generate.delivery import (
        brief_json_text,
        ingest_and_plan,
        load_optional_backend,
        plan_report_json_text,
    )

    try:
        source = Path(args.source)
        out_path = Path(args.out) if args.out is not None else None
        report_path = Path(args.report) if args.report is not None else None
        for option, path in (("--out", out_path), ("--report", report_path)):
            if path is None:
                continue
            if path.exists() and path.is_dir():
                raise ValueError(f"{option} 必须是文件路径，不能是目录：{path}")
            if path.resolve() == source.resolve():
                raise ValueError(
                    f"{option} 不能与源文档路径相同（源文件只读）：{path}"
                )
        if (
            out_path is not None
            and report_path is not None
            and out_path.resolve() == report_path.resolve()
        ):
            raise ValueError("--out 与 --report 不能指向同一路径")
        backend = load_optional_backend(args.replay)
        _, report = ingest_and_plan(
            source,
            topic=args.topic,
            audience=args.audience,
            max_pages=args.max_pages,
            protected_terms=args.protected_terms,
            backend=backend,
            max_attempts=args.max_attempts,
        )
        outputs: list[tuple[Path, str]] = []
        if out_path is not None:
            outputs.append((out_path, brief_json_text(report)))
        if report_path is not None:
            outputs.append((report_path, plan_report_json_text(report)))
        if outputs:
            _write_outputs_atomically(outputs)
            destinations = "、".join(str(path) for path, _ in outputs)
            brief = report.brief
            page_count = len(brief.pages) if brief is not None else 0
            print(
                f"plan 完成：{page_count} 页，{len(report.cards)} 张主张卡 -> {destinations}"
            )
        else:
            print(plan_report_json_text(report), end="")
    except Exception as exc:
        print(f"错误：{exc}", file=sys.stderr)
        return 2
    return 0


def _cmd_generate(args: argparse.Namespace) -> int:
    from pptforge.generate.delivery import generate_delivery, load_optional_backend

    try:
        backend = load_optional_backend(args.replay)
        result = generate_delivery(
            args.source,
            args.out_dir,
            topic=args.topic,
            audience=args.audience,
            max_pages=args.max_pages,
            protected_terms=args.protected_terms,
            backend=backend,
            max_attempts=args.max_attempts,
            preview=args.preview,
            preview_dir=args.preview_dir,
            report_file=args.report,
            dpi=args.dpi,
            template=args.template,
        )
    except Exception as exc:
        print(f"错误：{exc}", file=sys.stderr)
        return 2
    print(f"generate 完成：{result.page_count} 页，交付包 -> {result.out_dir}")
    print("质量门通过：静态门/OOXML 预检/真实渲染视觉门")
    if result.template is not None:
        canvas = result.template["canvas"]
        theme_info = result.template["theme"]
        layout_info = result.template["layout"]
        inherited = "是" if layout_info["inherited"] else "否"
        print(
            f"模板：{result.template['path']}（{canvas['aspect']}，"
            f"主题={theme_info['palette_source']}，版式继承={inherited}）"
        )
    if result.preview_dir is not None:
        print(f"预览 PNG -> {result.preview_dir}")
    elif args.preview:
        print(f"预览 PNG -> {result.out_dir / 'preview'}")
    return 0


def _cmd_design_html_to_pptx(args: argparse.Namespace) -> int:
    from pptforge.design import html_native
    from pptforge.design.validation import redact_report_text

    page_selector = (
        html_native.DEFAULT_PAGE_SELECTOR
        if args.page_selector is None
        else args.page_selector
    )
    try:
        result = html_native.convert_html_to_native(
            args.source,
            args.out,
            canvas=args.canvas,
            title=args.title,
            author=args.author,
            page_selector=page_selector,
            raster_selectors=args.raster_selector or (),
            raster_pages=args.raster_pages or None,
            raster_scale=args.raster_scale,
            extractor=args.extractor,
            asset_roots=args.asset_root or (),
        )
    except (html_native.HtmlToNativeError, ValueError, OSError) as exc:
        print(f"错误：{redact_report_text(str(exc))}", file=sys.stderr)
        return 2
    except Exception as exc:
        print(
            f"错误：HTML 转原生 PPTX 失败：{redact_report_text(str(exc))}",
            file=sys.stderr,
        )
        return 2
    report = result.report
    totals = report.get("totals", {})
    pages = totals.get("pages", 0) if isinstance(totals, dict) else 0
    native_ratio = float(report.get("native_ratio", 0.0))
    text_editable = bool(report.get("text_editable", False))
    image_layers = report.get("image_layers", [])
    layers = len(image_layers) if isinstance(image_layers, list) else 0
    print(
        f"HTML 转原生 PPTX 完成：{pages} 页，原生对象比例 "
        f"{native_ratio * 100:.1f}%，文本可编辑={'是' if text_editable else '否'}，"
        f"图片层 {layers} 个 -> {result.pptx_path}"
    )
    if result.conversion_report_path is not None:
        print(f"转换报告 -> {result.conversion_report_path}")
    return 0


def _cmd_redesign(args: argparse.Namespace) -> int:
    from pptforge.design.redesign import RedesignError, redesign_source
    from pptforge.design.validation import redact_report_text

    if args.out is None:
        print("错误：参数错误：缺少必填参数 --out DIR", file=sys.stderr)
        return 2
    if not str(args.out).strip():
        print("错误：参数错误：--out DIR 不能为空", file=sys.stderr)
        return 2
    try:
        dpi_value = int(str(args.dpi).strip())
    except (TypeError, ValueError):
        print(
            "错误：参数错误：--dpi 必须为 72..300 的整数"
            f"（收到 {redact_report_text(str(args.dpi))}）",
            file=sys.stderr,
        )
        return 2
    try:
        result = redesign_source(
            args.source,
            args.out,
            style_id=args.style,
            template_path=args.template,
            canvas=args.canvas,
            preview=args.preview,
            profile=args.profile,
            dpi=dpi_value,
            report_path=args.report,
        )
    except (RedesignError, ValueError, OSError, PreviewUnavailableError) as exc:
        print(f"错误：{redact_report_text(str(exc))}", file=sys.stderr)
        return 2
    except Exception as exc:
        print(
            f"错误：重设计失败：{redact_report_text(str(exc))}",
            file=sys.stderr,
        )
        return 2
    report = result.report
    quality = report.get("quality")
    if (
        not isinstance(quality, dict)
        or quality.get("ok") is not True
        or report.get("status") != "passed"
    ):
        print("错误：质量门未通过（quality.ok/status 非通过状态）", file=sys.stderr)
        return 2
    visual = report.get("preview", {}).get("visual", {})
    if args.preview and visual.get("ok") is not True:
        print("错误：渲染视觉门未通过（quality.visual 非通过状态）", file=sys.stderr)
        return 2
    if args.json:
        print(json.dumps(result.summary(), ensure_ascii=False, sort_keys=True, indent=2))
        return 0
    design = report.get("design", {})
    outline_info = report.get("outline", {})
    review_info = report.get("review", {})
    print(
        f"重设计完成：{outline_info.get('slides', 0)} 页，"
        f"风格={design.get('render_style')}（origin={design.get('origin')}，"
        f"profile={design.get('profile_id')}），交付包 -> {result.out_dir}"
    )
    passed_gates = "静态门/OOXML/语义/策略/可编辑语义门"
    if args.preview:
        passed_gates += "/渲染视觉门"
    print(f"质量门通过：{passed_gates}")
    verdict = review_info.get("verdict")
    if verdict == "needs_human":
        print(
            f"设计评审：verdict={verdict}（离线 heuristic 不覆盖纯视觉审美，需人工签收），"
            f"总分={review_info.get('total_score')}"
        )
    else:
        print(
            f"设计评审：verdict={verdict}，总分={review_info.get('total_score')}，"
            f"findings={review_info.get('findings', 0)}"
        )
    if args.preview:
        print("渲染视觉门通过")
        print(f"预览 PNG -> {result.preview_dir}")
        if result.contact_sheet is not None:
            print(f"Contact sheet -> {result.contact_sheet}")
    else:
        print("提示：未使用 --preview，未生成预览 PNG/contact sheet，视觉门未执行")
    if result.warnings:
        summary = report.get("warnings_summary", {})
        unsupported = summary.get("unsupported", {}) if isinstance(summary, dict) else {}
        parts: list[str] = []
        if isinstance(unsupported, dict) and unsupported.get("total"):
            reason_bits = ", ".join(
                f"{key}={value}"
                for key, value in (unsupported.get("by_reason") or {}).items()
            )
            unsupported_text = f"未映射源元素 {unsupported.get('total')}"
            if reason_bits:
                unsupported_text += f"（{reason_bits}）"
            parts.append(unsupported_text)
        conv_count = summary.get("conversion_warning_count", 0) if isinstance(summary, dict) else 0
        visual_count = summary.get("visual_issue_count", 0) if isinstance(summary, dict) else 0
        if conv_count:
            parts.append(f"转换提示 {conv_count}")
        if visual_count:
            parts.append(f"视觉问题 {visual_count}")
        detail = "；".join(parts) if parts else "分类见 report.json"
        print(f"提示：{len(result.warnings)} 条 warning（{detail}；详见 report.json）")
    limitations = report.get("limitations", [])
    if isinstance(limitations, list) and limitations:
        print("限制：")
        for item in limitations:
            print(f" - {item}")
    if args.report is not None:
        print(f"报告副本 -> {args.report}")
    return 0


def build_parser() -> argparse.ArgumentParser:
    parser = _ArgumentParser(prog="pptforge", description="声明式工程化 PPT 工具链")
    sub = parser.add_subparsers(dest="command", required=True)

    sub.add_parser("doctor", help="环境自检")

    p_build = sub.add_parser("build", help="从 spec 渲染 PPTX")
    p_build.add_argument("spec", type=Path, help="YAML spec 文件")
    p_build.add_argument("-o", "--output", type=Path, required=True, help="输出 PPTX 路径")

    p_verify = sub.add_parser(
        "verify", help="交付验证：静态/OOXML 预检 + 渲染预览 + 视觉门 + 可选 SDK 校验"
    )
    p_verify.add_argument("spec", type=Path, help="YAML spec 文件")
    p_verify.add_argument("-o", "--output", type=Path, required=True, help="输出 PPTX 路径")
    p_verify.add_argument("--dpi", type=int, default=110, help="预览 PNG 分辨率（默认 110）")
    p_verify.add_argument("--preview-dir", type=Path, default=None, help="预览中间产物目录")
    p_verify.add_argument(
        "--schema",
        action="store_true",
        help="若校验器可用则运行 Open XML SDK 校验",
    )
    p_verify.add_argument(
        "--require-schema",
        action="store_true",
        help="强制要求 Open XML SDK 校验器；不可用时返回 2",
    )
    p_verify.add_argument("--report", type=Path, default=None, help="输出 JSON 验证报告路径")

    p_val = sub.add_parser("validate", help="仅校验 spec")
    p_val.add_argument("spec", type=Path, help="YAML spec 文件")

    p_rev = sub.add_parser(
        "review",
        help="评审：YAML spec 跑评审委员会；PPTX 跑设计评审（design review）",
        description=(
            "YAML spec 走原评审委员会（rc=0/1）；PPTX 走 AESTH 设计评审："
            "可选真实渲染、heuristic/replay/vlm 视觉评审与可编辑语义门。"
            "默认离线（heuristic + 渲染），仅 --critic vlm 读取 VLM 环境变量并发网络请求；"
            "PPTX 评审 pass=0，其余（fail/needs_human/错误）=2。"
        ),
    )
    p_rev.add_argument("spec", type=Path, help="YAML spec 文件或 PPTX 路径")
    p_rev.add_argument(
        "--json",
        action="store_true",
        help="以 JSON 输出（PPTX 为 DeckDesignReview JSON，含可选 appendix）",
    )
    p_rev.add_argument(
        "--profile",
        default="consulting",
        metavar="editorial|consulting|swiss|technical|executive",
        help="内置 design profile（默认 consulting；未知 profile 报错 rc=2）",
    )
    p_rev.add_argument(
        "--critic",
        choices=("heuristic", "replay", "vlm"),
        default="heuristic",
        help="视觉评审器：heuristic（默认离线）/ replay（需 --replay）/ vlm（需环境变量）",
    )
    p_rev.add_argument(
        "--replay",
        type=Path,
        default=None,
        metavar="JSON",
        help='离线 Replay 响应 JSON（仅 --critic replay；格式见 AESTH-001 文档）',
    )
    p_rev.add_argument(
        "--render-dir",
        type=Path,
        default=None,
        metavar="DIR",
        help="保留真实渲染逐页 PNG 与 contact-sheet.png 的目录（默认临时目录并清理）",
    )
    p_rev.add_argument(
        "--no-render",
        action="store_true",
        help="跳过渲染（仅结构/Replay 评审；--critic vlm 不适用）",
    )
    p_rev.add_argument(
        "--dpi",
        type=str,
        default="110",
        metavar="DPI",
        help="渲染 DPI（默认 110；常用 150；在命令入口统一校验 72..300 整数）",
    )
    p_rev.add_argument(
        "--report",
        type=Path,
        default=None,
        metavar="JSON",
        help="写入 design-review.json 报告路径（原子写，失败不覆盖）",
    )
    p_rev.add_argument(
        "--markdown",
        type=Path,
        default=None,
        metavar="MD",
        help="写入 critique.md 报告路径（含相对化 contact sheet 路径）",
    )
    p_rev.add_argument(
        "--require-editable",
        action="store_true",
        help="启用可编辑语义门为阻断门（未通过强制 verdict=fail，rc=2）",
    )
    p_rev.add_argument(
        "--min-native-ratio",
        type=str,
        default=None,
        metavar="RATIO",
        help="可编辑语义门原生对象比例下限（0..1；默认 0.80；指定即启用阻断；入口统一校验）",
    )
    p_rev.add_argument(
        "--require-notes",
        action="store_true",
        help="可编辑语义门要求逐页非空备注（启用阻断）",
    )
    p_rev.add_argument(
        "--native-mode",
        action="store_true",
        help="native 交付场景预设：原生比例 0.85 + 要求逐页 notes（启用阻断）",
    )

    p_vis = sub.add_parser(
        "check-visual", help="对渲染后的逐页 PNG 跑视觉门（空页与大片留白）"
    )
    p_vis.add_argument("pngs", type=Path, nargs="+", help="逐页渲染图（按页序）")
    p_vis.add_argument("--min-ink", type=float, default=None, help="非背景像素占比下限")
    p_vis.add_argument("--max-empty", type=float, default=None, help="单一空白块面积上限")
    p_vis.add_argument(
        "--roles",
        default=None,
        help="按页序给页型，逗号分隔（cover,section,content,summary），用于分档阈值",
    )

    from pptforge.roles.planning import DEFAULT_MAX_PAGES

    def _add_planning_options(p: argparse.ArgumentParser) -> None:
        p.add_argument(
            "--from",
            dest="source",
            type=Path,
            required=True,
            metavar="DOC",
            help="来源文档（md/txt/docx/pdf，只读；不得位于 --out/--preview-dir 输出树内）",
        )
        p.add_argument(
            "--topic", default=None, help="覆盖 Deck 标题主题（默认从素材识别）"
        )
        p.add_argument(
            "--audience", default="通用技术听众", help="目标受众（默认 通用技术听众）"
        )
        p.add_argument(
            "--max-pages",
            type=int,
            default=DEFAULT_MAX_PAGES,
            help=f"页数上限（含 cover/summary，至少 3，默认 {DEFAULT_MAX_PAGES}）",
        )
        p.add_argument(
            "--protected-term",
            dest="protected_terms",
            action="append",
            default=[],
            help="受保护术语（可重复；数字/引用自动保护）",
        )
        p.add_argument(
            "--replay",
            type=Path,
            default=None,
            help='Replay JSON（离线确定性回放，格式 {"responses": {...}, "default": ""}）',
        )
        p.add_argument(
            "--max-attempts",
            type=int,
            default=3,
            help="Replay/LLM 输出非法时的最大尝试次数（默认 3）",
        )

    p_plan = sub.add_parser(
        "plan",
        help="从文档素材生成可审阅的大纲与证据规划 JSON（离线规则 fallback 或 --replay）",
        description=(
            "摄取 md/txt/docx/pdf 素材并运行 GEN-002 规划+证据；无 --replay 时走确定性"
            "规则 fallback，不访问网络。省略 --out/--report 时向 stdout 输出完整规划报告。"
        ),
    )
    _add_planning_options(p_plan)
    p_plan.add_argument(
        "--out",
        type=Path,
        default=None,
        metavar="FILE",
        help="写入冻结 brief JSON（DeckBrief schema）",
    )
    p_plan.add_argument(
        "--report",
        type=Path,
        default=None,
        metavar="FILE",
        help="写入完整规划/证据报告 JSON（含 brief/cards/provenance/protected_fields/gaps）",
    )

    p_gen = sub.add_parser(
        "generate",
        help="从文档素材端到端生成原生可编辑 PPTX 交付包（门禁 + 渲染视觉门 + 原子提交）",
        description=(
            "摄取 → 规划/证据 → 骨架出片 → 静态门/OOXML 预检/真实渲染视觉门 → 原子交付"
            " deck.pptx/brief.json/evidence.json/report.json；失败 rc=2 且不留残留产物。"
        ),
    )
    _add_planning_options(p_gen)
    p_gen.add_argument(
        "--out",
        dest="out_dir",
        type=Path,
        required=True,
        metavar="DIR",
        help=(
            "交付目录（原子提交；失败不覆盖已有交付；不能是源文档的祖先目录或包含源文档）"
        ),
    )
    p_gen.add_argument(
        "--report",
        type=Path,
        default=None,
        metavar="FILE",
        help="额外写出 report.json 的独立文件路径（须位于交付目录外）",
    )
    p_gen.add_argument(
        "--preview",
        action="store_true",
        help="在交付包内包含 preview/ 逐页渲染 PNG",
    )
    p_gen.add_argument(
        "--preview-dir",
        type=Path,
        default=None,
        metavar="DIR",
        help=(
            "额外输出真实渲染预览 PNG 到独立目录（soffice→pdftoppm；"
            "不能是源文档的祖先目录或包含源文档）"
        ),
    )
    p_gen.add_argument(
        "--dpi", type=int, default=110, help="预览 PNG 分辨率（默认 110）"
    )
    p_gen.add_argument(
        "--template",
        type=Path,
        default=None,
        metavar="PPTX",
        help=(
            "用户 PPTX 模板（只读；主题色/字体策略/画布/母版版式优先级最高，"
            "不安全或不可读时 rc=2；不能位于 --out/--preview-dir 输出树内）"
        ),
    )

    p_refine = sub.add_parser(
        "refine",
        help="现有 PPTX 的 Refine：diagnose / plan / transform / normalize / rewrite",
    )
    refine_sub = p_refine.add_subparsers(dest="refine_command", required=True)

    r_diag = refine_sub.add_parser("diagnose", help="只读诊断现有 PPTX")
    r_diag.add_argument("source", type=Path, help="源 PPTX 路径（只读）")
    r_diag.add_argument("--report", type=Path, default=None, help="写入 JSON 诊断报告")
    r_diag.add_argument("--markdown", type=Path, default=None, help="写入 Markdown 诊断报告")
    r_diag.add_argument("--page-limit", type=int, default=None, help="页数目标上限")
    r_diag.add_argument(
        "--preserve-theme-shapes",
        action="store_true",
        help="opt-in：按原生对象解析 p:style 主题形状（默认旧行为报告 unsupported）",
    )

    r_plan = refine_sub.add_parser("plan", help="生成可审阅改造计划（JSON）")
    r_plan.add_argument("source", type=Path, help="源 PPTX 路径（只读）")
    r_plan.add_argument("--template", type=Path, default=None, help="目标模板 PPTX（可选）")
    r_plan.add_argument(
        "--content-mode",
        choices=("verbatim", "normalize", "rewrite"),
        default="verbatim",
        help="内容模式（默认 verbatim）",
    )
    r_plan.add_argument("--page-limit", type=int, default=None, help="页数目标上限")
    r_plan.add_argument("--out", type=Path, default=None, help="写入计划 JSON 路径")
    r_plan.add_argument(
        "--split-overflow-text",
        action="store_true",
        help="单元素超容量文本按段/句自动拆页（opt-in；默认 needs_user 人工确认）",
    )
    r_plan.add_argument(
        "--strategy",
        choices=("preserve", "optimize"),
        default="preserve",
        help="优化策略：preserve 保真重建（默认）；optimize 按骨架/卡片布局重排",
    )
    r_plan.add_argument(
        "--preserve-theme-shapes",
        action="store_true",
        help=(
            "opt-in：原生保留 p:style 主题形状并启用卡片/多栏安全布局优化"
            "（默认保持旧行为与旧测试契约）"
        ),
    )

    r_tr = refine_sub.add_parser("transform", help="按计划重建新 PPTX 并写交付包")
    r_tr.add_argument("source", type=Path, help="源 PPTX 路径（只读）")
    r_tr.add_argument("--out-dir", type=Path, required=True, help="交付目录")
    r_tr.add_argument("--template", type=Path, default=None, help="目标模板 PPTX（可选）")
    r_tr.add_argument(
        "--content-mode",
        choices=("verbatim", "normalize", "rewrite"),
        default="verbatim",
        help="内容模式（verbatim；normalize 需配合 --normalize-report）",
    )
    r_tr.add_argument(
        "--normalize-report",
        type=Path,
        default=None,
        help="已确认的 normalize 报告 JSON（仅配合 --content-mode normalize）",
    )
    r_tr.add_argument(
        "--protected-term",
        dest="protected_terms",
        action="append",
        default=[],
        help="normalize 报告必须包含的受保护术语（可重复）",
    )
    r_tr.add_argument(
        "--split-overflow-text",
        action="store_true",
        help="单元素超容量文本按段/句自动拆页（opt-in）",
    )
    r_tr.add_argument(
        "--strategy",
        choices=("preserve", "optimize"),
        default="preserve",
        help="优化策略：preserve 保真重建（默认）；optimize 按骨架/卡片布局重排",
    )
    r_tr.add_argument(
        "--preserve-theme-shapes",
        action="store_true",
        help=(
            "opt-in：原生保留 p:style 主题形状并启用卡片/多栏安全布局优化"
            "（默认保持旧行为与旧测试契约）"
        ),
    )
    r_tr.add_argument("--page-limit", type=int, default=None, help="页数目标上限")
    r_tr.add_argument(
        "--preview",
        action="store_true",
        help="渲染 before/after 预览 PNG（需要 soffice/pdftoppm）",
    )
    r_tr.add_argument(
        "--verify-quality",
        action="store_true",
        help=(
            "交付级质量门：静态门/OOXML/真实渲染视觉门写入 report.json.quality；"
            "硬门失败阻断交付（退出码 2），渲染工具缺失显式标注 unavailable"
        ),
    )

    from pptforge.refine.normalize import DEFAULT_RULES

    r_norm = refine_sub.add_parser(
        "normalize", help="只读生成确定性规范化建议报告（未确认不落地）"
    )
    r_norm.add_argument("source", type=Path, help="源 PPTX 路径（只读）")
    r_norm.add_argument(
        "--rules",
        default=",".join(DEFAULT_RULES),
        help="逗号分隔的规范化规则（默认全部：" + ", ".join(DEFAULT_RULES) + "）",
    )
    r_norm.add_argument(
        "--protected-term",
        dest="protected_terms",
        action="append",
        default=[],
        help="受保护术语（可重复；处理时原样保留）",
    )
    r_norm.add_argument(
        "--confirm",
        action="store_true",
        help="标记建议为已确认（仅影响报告 status，不改源文件）",
    )
    r_norm.add_argument(
        "--out", dest="report_out", type=Path, default=None, help="写入报告 JSON 路径"
    )

    r_rew = refine_sub.add_parser(
        "rewrite", help="只读生成结构化改写建议报告（需 LLM 后端或 --replay）"
    )
    r_rew.add_argument("source", type=Path, help="源 PPTX 路径（只读）")
    r_rew.add_argument(
        "--protected-term",
        dest="protected_terms",
        action="append",
        default=[],
        help="受保护术语（可重复；数字/引用自动保护）",
    )
    r_rew.add_argument(
        "--confirm",
        action="store_true",
        help="标记建议为已确认（仅影响报告 status，不改源文件）",
    )
    r_rew.add_argument(
        "--max-attempts",
        type=int,
        default=2,
        help="输出非法/后端异常时的最大尝试次数（默认 2）",
    )
    r_rew.add_argument(
        "--replay",
        type=Path,
        default=None,
        help='Replay JSON 文件（格式 {"responses": {...}, "default": ""}）',
    )
    r_rew.add_argument(
        "--out", dest="report_out", type=Path, default=None, help="写入报告 JSON 路径"
    )

    p_design = sub.add_parser("design", help="设计能力：HTML deck → 原生可编辑 PPTX")
    design_sub = p_design.add_subparsers(dest="design_command", required=True)
    p_htp = design_sub.add_parser(
        "html-to-pptx",
        help="HTML deck / DOM snapshot / NativeDeckBlueprint → 原生可编辑 PPTX",
    )
    p_htp.add_argument(
        "source",
        type=Path,
        help="输入 .html/.htm、DOM snapshot JSON 或 NativeDeckBlueprint JSON",
    )
    p_htp.add_argument(
        "--out",
        required=True,
        type=Path,
        help="输出目录（完整产物包）或 .pptx 文件路径（原子写、不覆盖已有产物）",
    )
    p_htp.add_argument(
        "--canvas",
        default=None,
        help=(
            "画布：standard（默认标准 13.333×7.5in）/ wide（20×11.25in）/ WxH；"
            "NativeDeckBlueprint 输入默认保留原画布"
        ),
    )
    p_htp.add_argument("--title", default=None, help="覆盖 deck 标题")
    p_htp.add_argument("--author", default=None, help="覆盖作者")
    p_htp.add_argument(
        "--page-selector",
        default=None,
        help="HTML 页面元素选择器（默认 .slide，仅实时提取）",
    )
    p_htp.add_argument(
        "--raster-selector",
        action="append",
        default=[],
        help="需栅格化为高 DPI 透明 PNG 的 SVG/插画选择器（可重复）",
    )
    p_htp.add_argument(
        "--raster-pages",
        default="",
        help="栅格化页码（1-based，逗号分隔；留空表示全部页）",
    )
    p_htp.add_argument(
        "--raster-scale",
        type=float,
        default=2.0,
        help="栅格化倍率（默认 2）",
    )
    p_htp.add_argument(
        "--extractor",
        default=None,
        help="外部 DOM 提取器命令或 .py 脚本路径（默认自动发现 Playwright+Chrome）",
    )
    p_htp.add_argument(
        "--asset-root",
        action="append",
        default=[],
        help="额外允许读取的本地资源根目录（可重复；默认仅允许输入 HTML 所在目录）",
    )
    p_redesign = sub.add_parser(
        "redesign",
        help=(
            "端到端重设计：旧 PPT/文档 → DeckOutline → 3 风格 HTML/原生 PPTX "
            "→ 评审/门禁交付包"
        ),
        description=(
            "输入 .pptx/.md/.txt/.docx/.pdf（只读），自动抽取为 STYLE-002 DeckOutline，"
            "按 用户模板 > 显式风格 > 源稿品牌 > 内置预设 解析设计来源，"
            "离线 snapshot 转原生可编辑 PPTX，并产出 HTML/outline/design-review/"
            "editable-map/report 交付包；默认画布 wide（20×11.25in）。"
            "未知 style/profile/参数、输入非法或硬门失败 rc=2（stderr 以「错误：」开头，"
            "不产生/不覆盖交付）。"
        ),
    )
    p_redesign.add_argument(
        "source",
        type=Path,
        help="源文件：.pptx 或 .md/.txt/.docx/.pdf（只读）",
    )
    p_redesign.add_argument(
        "--out",
        default=None,
        metavar="DIR",
        help="交付目录（必填；原子提交；替换受管交付文件并保留无关文件；失败不覆盖已有交付）",
    )
    p_redesign.add_argument(
        "--style",
        default=None,
        metavar="editorial|swiss|technical",
        help="内置风格（默认自动解析：源稿品牌/模板优先；无显式风格时渲染回退 swiss）",
    )
    p_redesign.add_argument(
        "--template",
        type=Path,
        default=None,
        metavar="PPTX",
        help=(
            "用户 PPTX 模板（只读；最高优先级解析 provenance；当前 STYLE-002 仅支持"
            "内置风格 tokens，未注入模板母版/主题的边界写入 report limitations，"
            "不假装已套用）"
        ),
    )
    p_redesign.add_argument(
        "--canvas",
        default="wide",
        metavar="standard|wide",
        help=(
            "PPTX 画布：standard=13.333×7.5in / wide=20×11.25in"
            "（默认 wide，与已验 wide 口径一致）"
        ),
    )
    p_redesign.add_argument(
        "--preview",
        action="store_true",
        help="真实渲染逐页 PNG + contact sheet（需要 soffice/pdftoppm；缺失显式报错 rc=2）",
    )
    p_redesign.add_argument(
        "--dpi",
        default="110",
        metavar="N",
        help="--preview 渲染 DPI（72..300，默认 110；非法值由命令校验并返回 rc=2）",
    )
    p_redesign.add_argument(
        "--profile",
        default=None,
        metavar="editorial|consulting|swiss|technical|executive",
        help="覆盖评审 profile（默认按 design source/stylepack 映射；未知 profile 报错 rc=2）",
    )
    p_redesign.add_argument(
        "--report",
        type=Path,
        default=None,
        metavar="FILE",
        help="额外写出 report.json 副本（须在交付目录外；与交付同事务提交/回滚）",
    )
    p_redesign.add_argument(
        "--json",
        action="store_true",
        help="stdout 输出纯 JSON 摘要（不含源正文/内部路径；失败时 stdout 为空）",
    )
    return parser


def main(argv: list[str] | None = None) -> int:
    parser = build_parser()
    try:
        args = parser.parse_args(argv)
    except SystemExit as exc:
        code = exc.code
        if code is None:
            return 0
        return code if isinstance(code, int) else 2
    if args.command == "doctor":
        return cmd_doctor()
    if args.command == "build":
        return cmd_build(args.spec, args.output)
    if args.command == "verify":
        return cmd_verify(
            args.spec,
            args.output,
            dpi=args.dpi,
            preview_dir=args.preview_dir,
            schema=args.schema,
            require_schema=args.require_schema,
            report_path=args.report,
        )
    if args.command == "validate":
        return cmd_validate(args.spec)
    if args.command == "review":
        if args.spec.suffix.lower() == ".pptx":
            return _cmd_design_review(args)
        return cmd_review(args.spec, args.json)
    if args.command == "check-visual":
        roles = args.roles.split(",") if args.roles else None
        return cmd_check_visual(args.pngs, args.min_ink, args.max_empty, roles)
    if args.command == "plan":
        return _cmd_plan(args)
    if args.command == "generate":
        return _cmd_generate(args)
    if args.command == "refine":
        return cmd_refine(args)
    if args.command == "design":
        if args.design_command == "html-to-pptx":
            return _cmd_design_html_to_pptx(args)
        return 2
    if args.command == "redesign":
        return _cmd_redesign(args)
    return 1


if __name__ == "__main__":
    raise SystemExit(main())
