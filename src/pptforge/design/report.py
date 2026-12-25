"""设计评审可读报告：critique.md 渲染与 CLI 附录附加 helper。

只消费已脱敏的 ``DeckDesignReview`` 与受控 appendix；输出确定性 Markdown，
不写绝对路径/密钥/时间戳。
"""

from __future__ import annotations

from collections.abc import Mapping, Sequence
from pathlib import Path
from typing import Any

from pptforge.design.models import DIMENSIONS, DeckDesignReview
from pptforge.design.validation import redact_report_text, sanitize_json_value


def _safe_text(value: object) -> str:
    if value is None:
        return ""
    return redact_report_text(str(value))


def _safe_relative(value: object) -> str:
    if value is None:
        return ""
    text = str(value)
    if text.startswith(("/", "\\")) or (len(text) > 1 and text[1] == ":"):
        return Path(text).name
    return text


def attach_review_appendix(
    review: DeckDesignReview,
    appendix: Mapping[str, Any],
    *,
    force_fail_reasons: Sequence[str] = (),
) -> DeckDesignReview:
    """给 review 附加 optional appendix；必要时把语义门失败并入 verdict=fail。

    保持旧报告兼容：不改 schema_version/旧字段，仅使用可选 ``appendix``。
    返回经严格模型重新校验的 DeckDesignReview。
    """
    if not isinstance(review, DeckDesignReview):
        raise ValueError("review 必须是 DeckDesignReview")
    data = review.to_dict()
    if force_fail_reasons:
        reasons = list(data.get("needs_human_reasons", []))
        for reason in force_fail_reasons:
            cleaned = redact_report_text(reason)
            if cleaned and cleaned not in reasons:
                reasons.append(cleaned)
        data["needs_human_reasons"] = reasons
        data["verdict"] = "fail"
    cleaned_appendix = sanitize_json_value(dict(appendix), "appendix")
    if not isinstance(cleaned_appendix, dict):
        raise ValueError("appendix 必须是对象")
    data["appendix"] = cleaned_appendix
    return DeckDesignReview.from_dict(data)


def render_critique_markdown(
    review: DeckDesignReview,
    *,
    contact_sheet_path: str | None = None,
) -> str:
    """把 DeckDesignReview + appendix 渲染为确定性中文 Markdown 评审报告。"""
    appendix = review.appendix if isinstance(review.appendix, Mapping) else {}
    lines: list[str] = [
        "# 设计评审报告",
        "",
        f"- Profile：`{_safe_text(review.profile_id)}` v{_safe_text(review.profile_version)}",
        f"- 结论（verdict）：`{review.verdict}`",
        f"- 总分：{review.total_score:.2f} / 100",
        f"- 置信度：{review.confidence:.2f}",
        f"- 页数：{review.slide_count}",
        f"- 输入 SHA-256：`{review.input_sha256}`",
        f"- 评审器：{_safe_text(review.backend.name)} v{_safe_text(review.backend.version)}"
        f"（kind={_safe_text(review.backend.kind)}）",
        "",
    ]
    if review.redlines:
        lines.append("## 红线（一票否决）")
        lines.append("")
        for rule_id in review.redlines:
            lines.append(f"- `{rule_id}`")
        lines.append("")
    if review.dimension_scores:
        lines.extend(
            [
                "## 维度分",
                "",
                "| 维度 | 分数 |",
                "| --- | --- |",
            ]
        )
        for dim in DIMENSIONS:
            if dim in review.dimension_scores:
                lines.append(f"| {dim} | {review.dimension_scores[dim]:.2f} |")
        lines.append("")
    if review.needs_human_reasons:
        lines.extend(["## 需人工确认原因", ""])
        for reason in review.needs_human_reasons:
            lines.append(f"- {_safe_text(reason)}")
        lines.append("")
    lines.extend(["## Findings", ""])
    if not review.findings:
        lines.append("无 finding。")
        lines.append("")
    else:
        for idx, finding in enumerate(review.findings, start=1):
            location = f"P{finding.page}" if finding.page is not None else "deck"
            if finding.element:
                location += f" / {_safe_text(finding.element)}"
            lines.append(
                f"{idx}. **[{finding.severity.upper()}] {finding.rule_id}** "
                f"（{finding.dimension}，{location}）"
            )
            lines.append(f"   - 问题：{_safe_text(finding.message)}")
            if finding.evidence:
                lines.append(f"   - 证据：{_safe_text(finding.evidence)}")
            lines.append(f"   - 修复：{_safe_text(finding.actionable_fix)}")
        lines.append("")
    lines.extend(
        [
            "## 逐页评分",
            "",
            "| 页 | 角色 | 分数 | Findings |",
            "| --- | --- | --- | --- |",
        ]
    )
    for page in review.page_reviews:
        role = _safe_text(page.role) if page.role else "—"
        lines.append(f"| P{page.page} | {role} | {page.score:.2f} | {len(page.findings)} |")
    lines.append("")
    if review.capability_notes:
        lines.extend(["## 能力边界", ""])
        for note in review.capability_notes:
            lines.append(f"- {_safe_text(note)}")
        lines.append("")
    if review.errors:
        lines.extend(["## 评审器错误", ""])
        for error in review.errors:
            lines.append(f"- {_safe_text(error)}")
        lines.append("")

    editability = appendix.get("editability")
    if isinstance(editability, Mapping):
        lines.extend(["## 可编辑语义门（附录）", ""])
        lines.append(f"- 结果：{'通过' if editability.get('ok') else '未通过'}")
        lines.append(
            f"- 原生对象比例：{editability.get('native_object_ratio')}"
            f"（native={editability.get('native_object_count')} /"
            f" image={editability.get('image_object_count')} /"
            f" total={editability.get('total_object_count')}）"
        )
        lines.append(
            f"- 可抽取文本：{editability.get('editable_text_chars')} 字符 /"
            f" 文本形状 {editability.get('text_shape_count')}"
        )
        lines.append(
            f"- Notes 覆盖：{editability.get('notes_page_count')} /"
            f" {editability.get('slide_count')}"
        )
        lines.append(
            f"- 字体：{_safe_text(editability.get('font_family') or '—')}"
            f"；最小字号：{editability.get('min_font_pt')}pt"
        )
        lines.append(
            f"- SVG-only blip：{editability.get('svg_only_blip_count')}；"
            f"外部关系：{editability.get('external_relationships')}"
        )
        issues = editability.get("issues")
        if isinstance(issues, list) and issues:
            lines.append("- 未通过项：")
            for issue in issues:
                lines.append(f"  - {_safe_text(issue)}")
        lines.append("")

    render_info = appendix.get("render")
    if isinstance(render_info, Mapping):
        lines.extend(["## 渲染与 Contact Sheet", ""])
        lines.append(f"- 已渲染：{'是' if render_info.get('rendered') else '否'}")
        lines.append(f"- DPI：{render_info.get('dpi')}")
        pages = render_info.get("pages")
        if isinstance(pages, list) and pages:
            lines.append("- 页：" + ", ".join(f"P{item}" for item in pages))
        files = render_info.get("files")
        if isinstance(files, list) and files:
            lines.append(
                "- 逐页 PNG："
                + ", ".join(f"`{_safe_relative(item)}`" for item in files)
            )
        sheet = (
            contact_sheet_path
            if contact_sheet_path is not None
            else render_info.get("contact_sheet")
        )
        if sheet:
            lines.append(f"- Contact sheet：`{_safe_relative(sheet)}`")
        else:
            lines.append("- Contact sheet：未生成/未持久化")
        lines.append("")

    return "\n".join(lines).rstrip() + "\n"


__all__ = ["attach_review_appendix", "render_critique_markdown"]
