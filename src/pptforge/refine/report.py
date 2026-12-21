"""Refine 报告渲染与原子写入（RF-003）。"""

from __future__ import annotations

import os
import tempfile
from pathlib import Path

from pptforge.refine.diagnose import DiagnoseReport


def render_markdown(report: DiagnoseReport) -> str:
    """把诊断报告渲染为可审阅的 Markdown 文本。"""
    lines: list[str] = []
    lines.append("# Refine 诊断报告（只读）")
    lines.append("")
    lines.append(f"- 源文件：`{report.source_path}`")
    lines.append(f"- 源 SHA-256：`{report.source_sha256}`")
    lines.append(f"- 幻灯片数：{report.slide_count}；元素数：{report.element_count}")
    if report.page_limit is not None:
        lines.append(f"- 页数目标上限：{report.page_limit}")
    summary = report.counts()
    lines.append(
        f"- 发现：共 {summary['total']} 条（critical {summary['critical']} / "
        f"warning {summary['warning']} / info {summary['info']}）"
    )
    lines.append("")
    lines.append("## 检查执行状态")
    lines.append("")
    lines.append("| 检查 | 状态 | 说明 |")
    lines.append("| --- | --- | --- |")
    for check in report.checks:
        lines.append(f"| {check.name} | {check.status} | {check.reason} |")
    lines.append("")
    lines.append("## 发现")
    lines.append("")
    if not report.findings:
        lines.append("无发现。")
        return "\n".join(lines) + "\n"
    for finding in report.findings:
        location: list[str] = []
        if finding.page is not None:
            location.append(f"P{finding.page}")
        if finding.element_id:
            location.append(finding.element_id)
        target = " / ".join(location) if location else "全局"
        lines.append(f"### [{finding.severity}] {finding.code} {target}")
        lines.append("")
        lines.append(f"- 事实：{finding.message}")
        lines.append(f"- 修复：{finding.fix}")
        if finding.evidence:
            lines.append(f"- 证据：{finding.evidence}")
        lines.append("")
    return "\n".join(lines).rstrip() + "\n"


def _atomic_write_text(path: Path, content: str) -> None:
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


def write_json_report(report: DiagnoseReport, path: str | Path) -> Path:
    """原子写入 JSON 报告；失败不留下半截文件。"""
    target = Path(path)
    _atomic_write_text(target, report.to_json() + "\n")
    return target


def write_markdown_report(report: DiagnoseReport, path: str | Path) -> Path:
    """原子写入 Markdown 报告；失败不留下半截文件。"""
    target = Path(path)
    _atomic_write_text(target, render_markdown(report))
    return target
