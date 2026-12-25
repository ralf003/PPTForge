"""GEN-003 端到端交付：摄取 → 规划/证据 → 出片 → 门禁 → 原子提交。

交付包固定命名：``deck.pptx``、``brief.json``、``evidence.json``、``report.json``
与可选 ``preview/slide-N.png``。默认无 backend 走 GEN-002 规则 fallback，
不访问网络；显式 ``--replay`` 才走 ReplayBackend。所有门禁（静态门、OOXML
预检、真实渲染视觉门）在 staging 中执行，任一失败或渲染不可用都显式阻断
（抛出错误、CLI rc=2），不会留下部分交付或覆盖已有交付。
"""

from __future__ import annotations

import hashlib
import json
import os
import shutil
import tempfile
import zipfile
from collections.abc import Sequence
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any

from pptx import Presentation

from pptforge.engine.preview import PreviewUnavailableError, preview_pptx
from pptforge.engine.renderer import Renderer
from pptforge.gates.checks import run_gates
from pptforge.gates.ooxml import validate_pptx_package
from pptforge.gates.visual import VisualReport, run_visual_gates
from pptforge.generate.pages import build_deck_from_report
from pptforge.io.ingest import DocumentContent, ingest_document
from pptforge.roles.llm import LLMBackend
from pptforge.roles.planning import (
    DEFAULT_MAX_PAGES,
    plan_document,
)
from pptforge.roles.reviewer import Reviewer, Verdict
from pptforge.roles.schemas import ResearchReport

DEFAULT_AUDIENCE = "通用技术听众"
DELIVERY_SCHEMA_VERSION = 1
DELIVERY_FILES = ("deck.pptx", "brief.json", "evidence.json", "report.json")
PREVIEW_SUBDIR = "preview"
DEFAULT_DPI = 110


class DeliveryError(ValueError):
    """交付阻断错误：CLI 以 rc=2 退出且不产出/覆盖任何交付产物。"""


@dataclass
class DeliveryResult:
    out_dir: Path
    report_path: Path
    report: dict[str, Any]
    page_count: int
    mode: str
    backend: str
    preview_dir: Path | None = None
    report_file: Path | None = None


def load_replay_backend(replay_path: str | Path) -> LLMBackend:
    """复用 refine 的 Replay JSON 契约（{"responses": {...}, "default": ""}）。"""
    from pptforge.refine.cli import load_replay

    return load_replay(replay_path)


def load_optional_backend(replay_path: str | Path | None) -> LLMBackend | None:
    if replay_path is None:
        return None
    return load_replay_backend(replay_path)


def ingest_and_plan(
    source: str | Path,
    *,
    topic: str | None = None,
    audience: str = DEFAULT_AUDIENCE,
    max_pages: int = DEFAULT_MAX_PAGES,
    protected_terms: Sequence[str] = (),
    backend: LLMBackend | None = None,
    max_attempts: int = 3,
) -> tuple[DocumentContent, ResearchReport]:
    document = ingest_document(source)
    report = plan_document(
        document,
        topic=topic,
        audience=audience,
        max_pages=max_pages,
        backend=backend,
        max_attempts=max_attempts,
        protected_terms=protected_terms,
    )
    return document, report


def brief_json_text(report: ResearchReport) -> str:
    if report.brief is None:
        raise DeliveryError("研究产物缺少冻结大纲 brief")
    return json.dumps(
        report.brief.to_dict(), ensure_ascii=False, sort_keys=True, indent=2
    ) + "\n"


def plan_report_json_text(report: ResearchReport) -> str:
    return json.dumps(
        report.to_dict(), ensure_ascii=False, sort_keys=True, indent=2
    ) + "\n"


def evidence_payload(report: ResearchReport) -> dict[str, Any]:
    return {
        "schema_version": report.schema_version,
        "source_path": report.source_path,
        "source_sha256": report.source_sha256,
        "mode": report.mode,
        "backend": report.backend,
        "attempts": report.attempts,
        "cards": [card.to_dict() for card in report.cards],
        "provenance": report.provenance.to_dict(),
        "protected_fields": [item.to_dict() for item in report.protected_fields],
        "gaps": [gap.to_dict() for gap in report.gaps],
        "warnings": list(report.warnings),
    }


def _json_text(payload: Any) -> str:
    return json.dumps(payload, ensure_ascii=False, sort_keys=True, indent=2) + "\n"


def _normalize_pptx_zip(path: Path) -> None:
    """把 PPTX zip 成员时间戳归一为固定值，保证重复生成字节一致。"""
    tmp_path = path.with_name(f".{path.name}.normalized")
    try:
        with zipfile.ZipFile(path, "r") as source, zipfile.ZipFile(
            tmp_path, "w"
        ) as target:
            for info in source.infolist():
                fixed = zipfile.ZipInfo(
                    filename=info.filename, date_time=(1980, 1, 1, 0, 0, 0)
                )
                fixed.compress_type = info.compress_type
                fixed.create_system = 0
                fixed.external_attr = 0o644 << 16
                fixed.internal_attr = 0
                fixed.comment = info.comment
                target.writestr(fixed, source.read(info.filename))
        os.replace(tmp_path, path)
    except BaseException:
        if tmp_path.exists():
            tmp_path.unlink()
        raise


def _sha256_file(path: Path) -> str:
    digest = hashlib.sha256()
    with path.open("rb") as handle:
        for chunk in iter(lambda: handle.read(1024 * 1024), b""):
            digest.update(chunk)
    return digest.hexdigest()


def _review_payload(verdict: Verdict) -> dict[str, Any]:
    findings = [
        {
            "code": finding.code,
            "severity": finding.severity,
            "target": finding.target,
            "message": finding.message,
            "fix": finding.fix,
        }
        for finding in verdict.findings
    ]
    return {
        "ok": verdict.ok,
        "findings": findings,
        "critical_count": sum(1 for f in verdict.findings if f.severity == "critical"),
        "warning_count": sum(1 for f in verdict.findings if f.severity == "warning"),
        "info_count": sum(1 for f in verdict.findings if f.severity == "info"),
    }


def _visual_payload(
    visual_report: VisualReport, roles: Sequence[str]
) -> dict[str, Any]:
    pages = []
    for idx, page in enumerate(visual_report.pages):
        role = roles[idx] if idx < len(roles) else "content"
        pages.append(
            {
                "page": page.page,
                "role": role,
                "ink_ratio": round(page.ink_ratio, 4),
                "max_empty_ratio": round(page.max_empty_ratio, 4),
                "issues": list(page.issues),
            }
        )
    return {
        "status": "passed" if visual_report.ok else "failed",
        "roles": list(roles),
        "pages": pages,
        "issues": list(visual_report.issues),
    }


def _validate_output_location(
    *,
    source: Path,
    out_dir: Path,
    preview_dir: Path | None,
    report_file: Path | None,
) -> None:
    if out_dir.exists() and not out_dir.is_dir():
        raise ValueError(f"--out 必须是交付目录，但已存在同名文件：{out_dir}")
    resolved_out = out_dir.resolve()
    resolved_source = source.resolve()
    if resolved_out == resolved_source:
        raise ValueError("--out 不能与源文档路径相同（源文件只读）")
    if preview_dir is not None:
        if preview_dir.exists() and not preview_dir.is_dir():
            raise ValueError(
                f"--preview-dir 必须是目录，但已存在同名文件：{preview_dir}"
            )
        resolved_preview = preview_dir.resolve()
        if resolved_preview == resolved_source:
            raise ValueError("--preview-dir 不能与源文档路径相同（源文件只读）")
        if (
            resolved_preview == resolved_out
            or resolved_preview.is_relative_to(resolved_out)
            or resolved_out.is_relative_to(resolved_preview)
        ):
            raise ValueError(
                "--preview-dir 不能与 --out 相同或互相包含，请使用独立目录"
            )
    if report_file is not None:
        if report_file.exists() and report_file.is_dir():
            raise ValueError(f"--report 必须是文件路径，不能是目录：{report_file}")
        resolved_report = report_file.resolve()
        if resolved_report == resolved_source:
            raise ValueError("--report 不能与源文档路径相同（源文件只读）")
        if resolved_report == resolved_out or resolved_report.is_relative_to(
            resolved_out
        ):
            raise ValueError(
                "--report 必须位于 --out 交付目录之外（交付包内已有 report.json）"
            )
        if preview_dir is not None:
            resolved_preview = preview_dir.resolve()
            if resolved_report == resolved_preview or resolved_report.is_relative_to(
                resolved_preview
            ):
                raise ValueError("--report 不能位于 --preview-dir 目录内")


def _ensure_parents(path: Path) -> list[Path]:
    created: list[Path] = []
    missing: list[Path] = []
    cursor = path
    while not cursor.exists():
        missing.append(cursor)
        if cursor.parent == cursor:
            break
        cursor = cursor.parent
    path.mkdir(parents=True, exist_ok=True)
    created.extend(missing)
    return created


def _cleanup_created_dirs(created: Sequence[Path]) -> None:
    for directory in created:
        try:
            directory.rmdir()
        except OSError:
            pass


@dataclass
class _DirTarget:
    target: Path
    staging: Path
    entries: list[str]
    prune: list[str] = field(default_factory=list)
    backup: Path | None = None
    existed: bool = False
    committed: bool = False
    placed: list[str] = field(default_factory=list)
    backed: list[str] = field(default_factory=list)
    keep_backup: bool = False

    def commit(self) -> None:
        if not self.existed:
            os.replace(self.staging, self.target)
            self.committed = True
            return
        assert self.backup is not None
        try:
            for name in [*self.entries, *self.prune]:
                existing = self.target / name
                if os.path.lexists(existing):
                    os.replace(existing, self.backup / name)
                    self.backed.append(name)
            for name in self.entries:
                os.replace(self.staging / name, self.target / name)
                self.placed.append(name)
        except OSError as exc:
            problems = self._rollback_entries()
            if problems:
                self.keep_backup = True
                raise OSError(
                    f"交付提交失败（{exc}）且回滚不完整，备份保留在 {self.backup}："
                    + "；".join(problems)
                ) from exc
            raise
        self.committed = True

    def _rollback_entries(self) -> list[str]:
        problems: list[str] = []
        for name in reversed(self.placed):
            target_path = self.target / name
            try:
                if target_path.is_dir() and not target_path.is_symlink():
                    shutil.rmtree(target_path)
                elif os.path.lexists(target_path):
                    target_path.unlink()
            except OSError as exc:
                problems.append(f"清理 {target_path} 失败：{exc}")
        self.placed.clear()
        assert self.backup is not None
        for name in reversed(self.backed):
            try:
                os.replace(self.backup / name, self.target / name)
            except OSError as exc:
                problems.append(f"恢复 {self.target / name} 失败：{exc}")
        self.backed.clear()
        self.committed = False
        return problems

    def rollback(self) -> list[str]:
        if not self.committed:
            return []
        if not self.existed:
            try:
                shutil.rmtree(self.target)
            except OSError as exc:
                return [f"清理 {self.target} 失败：{exc}"]
            self.committed = False
            return []
        return self._rollback_entries()

    def cleanup(self, *, keep_backup: bool = False) -> None:
        if self.staging.exists():
            shutil.rmtree(self.staging, ignore_errors=True)
        if (
            self.backup is not None
            and self.backup.exists()
            and not (keep_backup or self.keep_backup)
        ):
            shutil.rmtree(self.backup, ignore_errors=True)


@dataclass
class _FileTarget:
    target: Path
    staging: Path
    backup: Path | None = None
    existed: bool = False
    committed: bool = False
    keep_backup: bool = False

    def commit(self) -> None:
        if not self.existed:
            os.replace(self.staging, self.target)
            self.committed = True
            return
        assert self.backup is not None
        try:
            os.replace(self.target, self.backup)
        except OSError:
            raise
        try:
            os.replace(self.staging, self.target)
        except OSError as exc:
            try:
                os.replace(self.backup, self.target)
            except OSError as restore_exc:
                self.keep_backup = True
                raise OSError(
                    f"交付提交失败（{exc}）且恢复 {self.target} 失败"
                    f"（备份保留在 {self.backup}）：{restore_exc}"
                ) from exc
            raise
        self.committed = True

    def rollback(self) -> list[str]:
        if not self.committed:
            return []
        problems: list[str] = []
        try:
            if os.path.lexists(self.target):
                self.target.unlink()
        except OSError as exc:
            problems.append(f"清理 {self.target} 失败：{exc}")
        if self.existed and self.backup is not None:
            try:
                os.replace(self.backup, self.target)
            except OSError as exc:
                problems.append(f"恢复 {self.target} 失败：{exc}")
                self.keep_backup = True
        self.committed = False
        return problems

    def cleanup(self, *, keep_backup: bool = False) -> None:
        if os.path.lexists(self.staging):
            try:
                self.staging.unlink()
            except OSError:
                pass
        if (
            self.backup is not None
            and os.path.lexists(self.backup)
            and not (keep_backup or self.keep_backup)
        ):
            try:
                self.backup.unlink()
            except OSError:
                pass


def _prepare_dir_target(
    target: Path,
    items: Sequence[tuple[str, Path]],
    prune: Sequence[str] = (),
) -> tuple[_DirTarget, list[Path]]:
    created = _ensure_parents(target.parent)
    existed = target.exists()
    if existed and not target.is_dir():
        _cleanup_created_dirs(created)
        raise ValueError(f"交付目标不是目录：{target}")
    staging = Path(
        tempfile.mkdtemp(prefix=f".{target.name}.staging-", dir=str(target.parent))
    )
    backup: Path | None = None
    try:
        for name, source in items:
            destination = staging / name
            if source.is_dir():
                shutil.copytree(source, destination)
            else:
                shutil.copy2(source, destination)
        if existed:
            backup = Path(
                tempfile.mkdtemp(
                    prefix=f".{target.name}.backup-", dir=str(target.parent)
                )
            )
    except BaseException:
        shutil.rmtree(staging, ignore_errors=True)
        if backup is not None:
            shutil.rmtree(backup, ignore_errors=True)
        _cleanup_created_dirs(created)
        raise
    return (
        _DirTarget(
            target=target,
            staging=staging,
            entries=[name for name, _ in items],
            prune=list(prune),
            backup=backup,
            existed=existed,
        ),
        created,
    )


def _prepare_file_target(target: Path, source: Path) -> tuple[_FileTarget, list[Path]]:
    created = _ensure_parents(target.parent)
    existed = os.path.lexists(target)
    if existed and target.is_dir():
        _cleanup_created_dirs(created)
        raise ValueError(f"--report 必须是文件路径，不能是目录：{target}")
    fd, staging_name = tempfile.mkstemp(
        prefix=f".{target.name}.staging-", dir=str(target.parent)
    )
    os.close(fd)
    staging = Path(staging_name)
    backup: Path | None = None
    try:
        shutil.copy2(source, staging)
        if existed:
            backup = staging.with_name(f".{target.name}.backup-{os.getpid()}")
            if os.path.lexists(backup):
                backup.unlink()
    except BaseException:
        if os.path.lexists(staging):
            staging.unlink()
        _cleanup_created_dirs(created)
        raise
    return (
        _FileTarget(
            target=target,
            staging=staging,
            backup=backup,
            existed=existed,
        ),
        created,
    )


def _commit_transaction(
    targets: Sequence[_DirTarget | _FileTarget],
    created_dirs: Sequence[Path],
) -> None:
    committed: list[_DirTarget | _FileTarget] = []
    try:
        for target in targets:
            target.commit()
            committed.append(target)
    except BaseException as exc:
        problems: list[str] = []
        for target in reversed(committed):
            problems.extend(target.rollback())
        for target in targets:
            target.cleanup(keep_backup=bool(problems))
        if not problems:
            _cleanup_created_dirs(created_dirs)
        if problems:
            raise OSError(
                f"交付提交失败（{exc}）且回滚不完整："
                + "；".join(problems)
            ) from exc
        raise
    else:
        for target in targets:
            target.cleanup()


def _prune_preview_names(target: Path, keep: Sequence[str]) -> list[str]:
    if not target.is_dir():
        return []
    keep_set = set(keep)
    return sorted(
        path.name
        for path in target.glob("slide-*.png")
        if path.name not in keep_set
    )


def generate_delivery(
    source: str | Path,
    out_dir: str | Path,
    *,
    topic: str | None = None,
    audience: str = DEFAULT_AUDIENCE,
    max_pages: int = DEFAULT_MAX_PAGES,
    protected_terms: Sequence[str] = (),
    backend: LLMBackend | None = None,
    max_attempts: int = 3,
    preview: bool = False,
    preview_dir: str | Path | None = None,
    report_file: str | Path | None = None,
    dpi: int = DEFAULT_DPI,
) -> DeliveryResult:
    """生成并原子提交交付包；任何硬门/渲染/提交失败都阻断且不留残留。"""
    if isinstance(dpi, bool) or not isinstance(dpi, int) or dpi < 1:
        raise ValueError("dpi 必须是正整数")
    source_path = Path(source)
    out_path = Path(out_dir)
    preview_path = Path(preview_dir) if preview_dir is not None else None
    report_extra_path = Path(report_file) if report_file is not None else None
    _validate_output_location(
        source=source_path,
        out_dir=out_path,
        preview_dir=preview_path,
        report_file=report_extra_path,
    )

    document, research = ingest_and_plan(
        source_path,
        topic=topic,
        audience=audience,
        max_pages=max_pages,
        protected_terms=protected_terms,
        backend=backend,
        max_attempts=max_attempts,
    )
    brief = research.brief
    if brief is None:
        raise DeliveryError("研究产物缺少冻结大纲 brief")
    deck = build_deck_from_report(
        research, document, protected_terms=protected_terms
    )
    verdict = Reviewer().review(deck)
    review_payload = _review_payload(verdict)
    if not verdict.ok:
        criticals = "；".join(
            f"{finding.code} {finding.target}: {finding.message}"
            for finding in verdict.criticals
        )
        raise DeliveryError(f"评审未通过（存在 critical）：{criticals}")

    with tempfile.TemporaryDirectory(prefix="pptforge-gen-") as temp_dir:
        work = Path(temp_dir)
        deck_path = work / "deck.pptx"
        Renderer().save(deck, deck_path)
        _normalize_pptx_zip(deck_path)

        static_report = run_gates(Presentation(str(deck_path)))
        ooxml_report = validate_pptx_package(deck_path)
        if not static_report.ok:
            raise DeliveryError("静态门未通过：" + "；".join(static_report.issues))
        if not ooxml_report.ok:
            raise DeliveryError(
                "OOXML 包预检未通过：" + "；".join(ooxml_report.issues)
            )

        render_dir = work / "render"
        try:
            pngs = preview_pptx(deck_path, render_dir, dpi=dpi)
        except PreviewUnavailableError as exc:
            raise DeliveryError(f"真实渲染预览不可用：{exc}") from exc
        except Exception as exc:
            raise DeliveryError(f"真实渲染预览失败：{exc}") from exc
        roles = [page.role for page in deck.pages]
        if len(pngs) != len(roles):
            raise DeliveryError(
                f"渲染页数 {len(pngs)} 与生成页数 {len(roles)} 不一致，拒绝交付"
            )
        try:
            visual_report = run_visual_gates(pngs, roles=roles)
        except Exception as exc:
            raise DeliveryError(f"视觉门执行失败：{exc}") from exc
        if not visual_report.ok:
            raise DeliveryError(
                "视觉门未通过：" + "；".join(visual_report.issues)
            )

        build = work / "delivery"
        build.mkdir()
        shutil.copy2(deck_path, build / "deck.pptx")
        (build / "brief.json").write_text(brief_json_text(research), encoding="utf-8")
        (build / "evidence.json").write_text(
            _json_text(evidence_payload(research)), encoding="utf-8"
        )
        preview_names = [path.name for path in pngs]
        delivery_preview_build = build / PREVIEW_SUBDIR
        external_preview_build = work / "external-preview"
        if preview:
            delivery_preview_build.mkdir()
        if preview_path is not None:
            external_preview_build.mkdir()
        for png in pngs:
            if preview:
                shutil.copy2(png, delivery_preview_build / png.name)
            if preview_path is not None:
                shutil.copy2(png, external_preview_build / png.name)

        deck_sha = _sha256_file(build / "deck.pptx")
        brief_sha = _sha256_file(build / "brief.json")
        evidence_sha = _sha256_file(build / "evidence.json")
        quality_payload = {
            "ok": True,
            "static": {
                "status": "passed",
                "issues": list(static_report.issues),
            },
            "ooxml": {
                "status": "passed",
                "issues": list(ooxml_report.issues),
            },
            "render": {
                "status": "passed",
                "toolchain": "LibreOffice→PDF→PNG",
                "dpi": dpi,
                "pages": len(pngs),
                "detail": (
                    f"LibreOffice→PDF→PNG 渲染 {len(pngs)} 页（{dpi}dpi）；"
                    "本地排版不等同 Microsoft PowerPoint"
                ),
            },
            "visual": _visual_payload(visual_report, roles),
            "blocking": [],
        }
        artifacts: dict[str, Any] = {
            "deck": {"path": "deck.pptx", "sha256": deck_sha},
            "brief": {"path": "brief.json", "sha256": brief_sha},
            "evidence": {"path": "evidence.json", "sha256": evidence_sha},
            "report": {"path": "report.json"},
            "preview": (
                {"path": PREVIEW_SUBDIR, "files": preview_names}
                if preview
                else None
            ),
        }
        report_payload: dict[str, Any] = {
            "schema_version": DELIVERY_SCHEMA_VERSION,
            "command": "generate",
            "status": "passed",
            "source": {
                "path": research.source_path,
                "sha256": research.source_sha256,
                "format": document.format,
            },
            "plan": {
                "mode": research.mode,
                "backend": research.backend,
                "attempts": research.attempts,
                "pages": len(brief.pages),
                "content_pages": sum(
                    1 for page in brief.pages if page.page_role == "content"
                ),
                "cards": len(research.cards),
                "protected_fields": len(research.protected_fields),
                "gaps": len(research.gaps),
                "warnings": list(research.warnings),
            },
            "artifacts": artifacts,
            "review": review_payload,
            "quality": quality_payload,
            "preview": {
                "rendered": True,
                "dpi": dpi,
                "files": (
                    preview_names if (preview or preview_path is not None) else []
                ),
                "delivery_dir": PREVIEW_SUBDIR if preview else None,
                "external_dir": str(preview_path) if preview_path is not None else None,
            },
        }
        report_text = _json_text(report_payload)
        (build / "report.json").write_text(report_text, encoding="utf-8")

        targets: list[_DirTarget | _FileTarget] = []
        created_dirs: list[Path] = []
        try:
            out_items = [
                (name, build / name) for name in DELIVERY_FILES
            ]
            if preview:
                out_items.append((PREVIEW_SUBDIR, delivery_preview_build))
            try:
                out_target, out_created = _prepare_dir_target(
                    out_path,
                    out_items,
                    prune=() if preview else (PREVIEW_SUBDIR,),
                )
            except OSError as exc:
                raise DeliveryError(f"无法准备交付暂存目录：{exc}") from exc
            targets.append(out_target)
            created_dirs.extend(out_created)

            if preview_path is not None:
                try:
                    preview_target, preview_created = _prepare_dir_target(
                        preview_path,
                        [(name, external_preview_build / name) for name in preview_names],
                        prune=_prune_preview_names(preview_path, preview_names),
                    )
                except OSError as exc:
                    out_target.cleanup()
                    _cleanup_created_dirs(created_dirs)
                    raise DeliveryError(f"无法准备预览暂存目录：{exc}") from exc
                targets.append(preview_target)
                created_dirs.extend(preview_created)

            if report_extra_path is not None:
                try:
                    extra_target, extra_created = _prepare_file_target(
                        report_extra_path, build / "report.json"
                    )
                except OSError as exc:
                    for target in reversed(targets):
                        target.cleanup()
                    _cleanup_created_dirs(created_dirs)
                    raise DeliveryError(f"无法准备报告暂存文件：{exc}") from exc
                targets.append(extra_target)
                created_dirs.extend(extra_created)

            try:
                _commit_transaction(targets, created_dirs)
            except OSError as exc:
                raise DeliveryError(f"交付原子提交失败：{exc}") from exc
        except BaseException:
            for target in targets:
                target.cleanup()
            raise

    return DeliveryResult(
        out_dir=out_path,
        report_path=out_path / "report.json",
        report=report_payload,
        page_count=len(deck.pages),
        mode=research.mode,
        backend=research.backend,
        preview_dir=preview_path,
        report_file=report_extra_path,
    )
