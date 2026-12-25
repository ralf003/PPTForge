"""高层设计评审 API：review_deck / 原子写 / 加载。

稳定接口约定：
- 输入：PPTX 路径或注入的 DeckStructure + 可选渲染 PNG + 可选 profile/critic；
- 输出：DeckDesignReview（可 JSON 序列化，确定性，无时间戳/随机量/绝对路径）；
- 只读源 PPTX，不修改任何输入文件；
- 写文件走同目录临时文件 + fsync + os.replace 原子替换，失败不破坏既有目标。
"""

from __future__ import annotations

import hashlib
import json
import os
import tempfile
from collections.abc import Mapping, Sequence
from pathlib import Path
from typing import Any

from pptforge.design.critics import (
    AESTHETIC_CAPABILITY,
    HeuristicCritic,
    VisualCritic,
    finding_penalty,
)
from pptforge.design.errors import DesignInputError, DesignValidationError
from pptforge.design.models import (
    DIMENSIONS,
    BackendInfo,
    ContentContract,
    CriticResult,
    DeckDesignReview,
    DeckStructure,
    DesignProfile,
    PageReview,
    ReviewFinding,
    ReviewRequest,
    finding_sort_key,
)
from pptforge.design.profiles import default_profile, load_profile, validate_profile
from pptforge.design.structure import analyze_render_images, extract_structure, file_sha256
from pptforge.design.validation import redact_report_text


def _canonical_json_bytes(value: Any) -> bytes:
    return json.dumps(
        value,
        ensure_ascii=False,
        sort_keys=True,
        separators=(",", ":"),
    ).encode("utf-8")


def _resolve_profile(profile: str | DesignProfile | None) -> DesignProfile:
    if profile is None:
        return default_profile()
    if isinstance(profile, str):
        return load_profile(profile)
    if isinstance(profile, DesignProfile):
        return validate_profile(profile)
    raise DesignInputError(
        "profile 必须是内置 profile id、DesignProfile 或 None", code="invalid_profile"
    )


def _resolve_roles(
    roles: Sequence[str] | None, slide_count: int
) -> list[str] | None:
    if roles is None:
        return None
    role_list = list(roles)
    if len(role_list) != slide_count:
        raise DesignInputError(
            f"角色数量（{len(role_list)}）与幻灯片数（{slide_count}）不一致",
            code="roles_mismatch",
        )
    resolved: list[str] = []
    for idx, role in enumerate(role_list):
        if not isinstance(role, str) or not role.strip():
            raise DesignInputError(
                f"第 {idx + 1} 个角色必须是非空字符串", code="roles_invalid"
            )
        resolved.append(role)
    return resolved


def _resolve_structure(
    pptx: str | Path | DeckStructure | None,
    structure: DeckStructure | None,
    roles: list[str] | None,
) -> tuple[DeckStructure, Path | None, str | None]:
    if isinstance(pptx, DeckStructure):
        if structure is not None:
            raise DesignInputError(
                "不能同时传入 DeckStructure 位置参数与 structure 关键字",
                code="duplicate_input",
            )
        pptx_obj = pptx
        try:
            pptx_obj.validate()
        except DesignValidationError as exc:
            raise DesignInputError(f"结构输入非法：{exc}", code="invalid_structure") from exc
        if roles is not None and len(roles) != len(pptx_obj.pages):
            raise DesignInputError(
                f"角色数量（{len(roles)}）与幻灯片数（{len(pptx_obj.pages)}）不一致",
                code="roles_mismatch",
            )
        return pptx_obj, None, None
    if pptx is not None:
        if structure is not None:
            raise DesignInputError(
                "不能同时传入 PPTX 路径与 structure", code="duplicate_input"
            )
        if not isinstance(pptx, (str, Path)):
            raise DesignInputError(
                "pptx 必须是 PPTX 路径或 DeckStructure", code="invalid_input"
            )
        pptx_path = Path(pptx)
        if not pptx_path.is_file():
            raise DesignInputError("PPTX 文件不存在", code="pptx_missing")
        sha = file_sha256(pptx_path, missing_code="pptx_missing")
        extracted = extract_structure(pptx_path, roles=roles)
        return extracted, pptx_path, sha
    if structure is None:
        raise DesignInputError("需要 PPTX 路径或 DeckStructure", code="missing_input")
    try:
        structure.validate()
    except DesignValidationError as exc:
        raise DesignInputError(f"结构输入非法：{exc}", code="invalid_structure") from exc
    if roles is not None and len(roles) != len(structure.pages):
        raise DesignInputError(
            f"角色数量（{len(roles)}）与幻灯片数（{len(structure.pages)}）不一致",
            code="roles_mismatch",
        )
    return structure, None, None


def _sanitize_finding(finding: ReviewFinding) -> ReviewFinding:
    return ReviewFinding(
        severity=finding.severity,
        dimension=finding.dimension,
        rule_id=finding.rule_id,
        message=redact_report_text(finding.message),
        actionable_fix=redact_report_text(finding.actionable_fix),
        page=finding.page,
        element=(
            None if finding.element is None else redact_report_text(finding.element)
        ),
        evidence=redact_report_text(finding.evidence),
    )


def _compute_total(
    dimension_scores: Mapping[str, float], profile: DesignProfile
) -> tuple[float, list[str]]:
    present = [
        (dim, float(profile.weights[dim]))
        for dim in DIMENSIONS
        if dim in dimension_scores
    ]
    unassessed = [dim for dim in DIMENSIONS if dim not in dimension_scores]
    if not present:
        return 0.0, unassessed
    weight_sum = sum(weight for _, weight in present)
    if weight_sum <= 0:
        return 0.0, unassessed
    total = sum(float(dimension_scores[dim]) * weight for dim, weight in present) / weight_sum
    return round(total, 2), unassessed


def _needs_human_reasons(
    result: CriticResult,
    *,
    unassessed_dimensions: Sequence[str],
    confidence: float,
    profile: DesignProfile,
) -> list[str]:
    reasons: list[str] = []

    def add(reason: str) -> None:
        if reason and reason not in reasons:
            reasons.append(reason)

    for reason in result.needs_human_reasons:
        add(redact_report_text(reason))
    if AESTHETIC_CAPABILITY not in result.capabilities:
        add("纯视觉审美未经视觉评审（VLM/人工）覆盖，需人工确认")
    if unassessed_dimensions:
        add("未评估的评分维度：" + ", ".join(unassessed_dimensions))
    if result.truncated:
        add("评审结果被截断或不完整")
    if result.errors:
        add(
            "评审器错误："
            + "；".join(redact_report_text(error) for error in result.errors)
        )
    if confidence < profile.thresholds.min_confidence:
        add(
            f"置信度 {confidence:.2f} 低于阈值 "
            f"{profile.thresholds.min_confidence:.2f}"
        )
    if result.disagreements:
        spread_limit = profile.thresholds.disagreement_spread
        over = [
            dim
            for dim in DIMENSIONS
            if result.disagreements.get(dim, 0.0) > spread_limit
        ]
        if over:
            add(
                "评审器分歧超过阈值："
                + ", ".join(
                    f"{dim}={result.disagreements[dim]:.2f}" for dim in over
                )
            )
    if result.needs_human and not reasons:
        add("评审器要求人工确认")
    return reasons


def review_deck(
    pptx: str | Path | DeckStructure | None = None,
    *,
    structure: DeckStructure | None = None,
    renders: Sequence[str | Path] | None = None,
    profile: str | DesignProfile | None = None,
    critic: VisualCritic | None = None,
    protected_fields: Sequence[str] | None = None,
    expected_notes: Mapping[int, str] | None = None,
    require_notes: bool = False,
    roles: Sequence[str] | None = None,
    output: str | Path | None = None,
) -> DeckDesignReview:
    """对一份 PPTX（或注入结构）产出确定性 DeckDesignReview。

    默认 critic 为 HeuristicCritic（离线、确定性）；纯视觉审美未经视觉评审时
    结论为 needs_human，不会伪造 pass。不修改源 PPTX；output 指定时原子写 JSON。
    """
    resolved_profile = _resolve_profile(profile)

    # 角色先做类型校验，再交给结构提取/对齐
    if roles is not None:
        raw_roles = list(roles)
        for idx, role_item in enumerate(raw_roles):
            if not isinstance(role_item, str) or not role_item.strip():
                raise DesignInputError(
                    f"第 {idx + 1} 个角色必须是非空字符串", code="roles_invalid"
                )
        roles_seq: list[str] | None = raw_roles
    else:
        roles_seq = None

    resolved_structure, pptx_path, pptx_sha = _resolve_structure(
        pptx, structure, roles_seq
    )
    slide_count = len(resolved_structure.pages)
    roles_list = _resolve_roles(roles_seq, slide_count)

    try:
        contract = ContentContract(
            protected_fields=list(protected_fields or []),
            expected_notes=dict(expected_notes or {}),
            require_notes=bool(require_notes),
        )
    except DesignValidationError as exc:
        raise DesignInputError(f"内容契约非法：{exc}", code="invalid_contract") from exc
    for page_no in contract.expected_notes:
        if page_no < 1 or page_no > slide_count:
            raise DesignInputError(
                f"expected_notes 页码 {page_no} 超出幻灯片范围 1..{slide_count}",
                code="invalid_contract",
            )

    render_features = None
    render_shas: list[str] = []
    render_paths: tuple[str | Path, ...] | None = None
    if renders is not None:
        render_list = [Path(item) for item in renders]
        render_paths = tuple(render_list)
        render_roles: list[str | None]
        if roles_list is not None:
            render_roles = list(roles_list)
        else:
            render_roles = [page.role for page in resolved_structure.pages]
        render_features, render_shas = analyze_render_images(
            render_list, slide_count, roles=render_roles
        )

    structure_sha: str | None = None
    if pptx_sha is None:
        structure_sha = hashlib.sha256(
            _canonical_json_bytes(resolved_structure.to_dict())
        ).hexdigest()

    if pptx_sha is not None and not render_shas and roles_list is None:
        input_sha = pptx_sha
    elif pptx_sha is None and structure_sha is not None and not render_shas and roles_list is None:
        input_sha = structure_sha
    else:
        manifest: dict[str, Any] = {
            "pptx_sha256": pptx_sha,
            "render_sha256": render_shas,
        }
        if structure_sha is not None:
            manifest["structure_sha256"] = structure_sha
        if roles_list is not None:
            manifest["roles"] = roles_list
        input_sha = hashlib.sha256(_canonical_json_bytes(manifest)).hexdigest()

    active_critic: VisualCritic = critic if critic is not None else HeuristicCritic()
    if not hasattr(active_critic, "critique") or not callable(active_critic.critique):
        raise DesignInputError(
            "critic 必须实现 critique(request) 方法", code="invalid_critic"
        )
    request = ReviewRequest(
        profile=resolved_profile,
        structure=resolved_structure,
        render_features=render_features,
        content_contract=contract,
        roles=roles_list,
        pptx_path=pptx_path,
        input_sha256=input_sha,
        render_paths=render_paths,
    )
    result = active_critic.critique(request)
    if not isinstance(result, CriticResult):
        raise DesignInputError(
            "critic.critique() 返回值必须是 CriticResult", code="invalid_critic_result"
        )

    sanitized_findings = [_sanitize_finding(finding) for finding in result.findings]
    for finding in sanitized_findings:
        if finding.page is not None and finding.page > slide_count:
            raise DesignInputError(
                f"finding 页码 {finding.page} 超出幻灯片数 {slide_count}",
                code="finding_page_out_of_range",
            )

    findings = sorted(sanitized_findings, key=finding_sort_key)
    sanitized_backend = BackendInfo(
        name=result.backend.name,
        version=result.backend.version,
        kind=result.backend.kind,
        metadata=dict(result.backend.metadata),
    )
    capability_notes = [
        redact_report_text(note) for note in result.capability_notes
    ]
    errors = [redact_report_text(error) for error in result.errors]
    redline_rule_ids = resolved_profile.redline_rule_ids
    redline_ids: set[str] = set()
    for finding in findings:
        if finding.severity == "redline" or finding.rule_id in redline_rule_ids:
            redline_ids.add(finding.rule_id)
    redlines = sorted(redline_ids)

    critical_count = sum(
        1 for finding in findings if finding.severity in ("redline", "critical")
    )
    dimension_scores = {
        dim: round(float(result.dimension_scores[dim]), 2)
        for dim in DIMENSIONS
        if dim in result.dimension_scores
    }
    total_score, unassessed = _compute_total(dimension_scores, resolved_profile)
    confidence = round(float(result.confidence), 4)
    reasons = _needs_human_reasons(
        result,
        unassessed_dimensions=unassessed,
        confidence=confidence,
        profile=resolved_profile,
    )

    thresholds = resolved_profile.thresholds
    score_failed = bool(dimension_scores) and total_score < thresholds.pass_score
    if redlines or critical_count > thresholds.max_critical or score_failed:
        verdict = "fail"
    elif reasons:
        verdict = "needs_human"
    else:
        verdict = "pass"

    page_findings: dict[int, list[ReviewFinding]] = {
        page_no: [] for page_no in range(1, slide_count + 1)
    }
    for finding in findings:
        if finding.page is not None:
            page_findings[finding.page].append(finding)
    page_reviews: list[PageReview] = []
    for page_no in range(1, slide_count + 1):
        items = sorted(page_findings[page_no], key=finding_sort_key)
        penalty = sum(
            finding_penalty(finding, redline_rule_ids) for finding in items
        )
        page_role = (
            roles_list[page_no - 1]
            if roles_list is not None
            else resolved_structure.pages[page_no - 1].role
        )
        page_reviews.append(
            PageReview(
                page=page_no,
                role=page_role,
                score=round(max(0.0, 100.0 - penalty), 2),
                findings=items,
            )
        )

    review = DeckDesignReview(
        profile_id=resolved_profile.profile_id,
        profile_version=resolved_profile.version,
        input_sha256=input_sha,
        slide_count=slide_count,
        dimension_scores=dimension_scores,
        total_score=total_score,
        redlines=redlines,
        verdict=verdict,
        confidence=confidence,
        backend=sanitized_backend,
        page_reviews=page_reviews,
        findings=findings,
        needs_human_reasons=reasons,
        capability_notes=capability_notes,
        unassessed_dimensions=unassessed,
        errors=errors,
        truncated=result.truncated,
    )
    if output is not None:
        write_review_json(review, output)
    return review


def write_review_json(review: DeckDesignReview, path: str | Path) -> Path:
    """原子写入 review JSON：同目录临时文件 → fsync → os.replace。

    失败时清理临时文件且不破坏既有目标文件（旧文件保持原样）。
    """
    if not isinstance(review, DeckDesignReview):
        raise DesignInputError("review 必须是 DeckDesignReview", code="invalid_review")
    target = Path(path)
    if target.exists() and target.is_dir():
        raise DesignInputError("输出路径是目录，无法写入 review JSON", code="output_error")
    parent = target.parent
    try:
        parent.mkdir(parents=True, exist_ok=True)
    except OSError as exc:
        raise DesignInputError("无法创建输出目录", code="output_error") from exc
    content = review.to_json() + "\n"
    fd, tmp_name = tempfile.mkstemp(
        prefix=f".{target.name}.", suffix=".tmp", dir=str(parent)
    )
    try:
        with os.fdopen(fd, "w", encoding="utf-8") as handle:
            handle.write(content)
            handle.flush()
            os.fsync(handle.fileno())
        os.replace(tmp_name, target)
    except BaseException:
        try:
            os.unlink(tmp_name)
        except OSError:
            pass
        raise
    return target


def load_review_json(path: str | Path) -> DeckDesignReview:
    """读取并严格校验 review JSON（schema_version 不匹配显式报错）。"""
    source = Path(path)
    if not source.is_file():
        raise DesignInputError("review 文件不存在", code="review_missing")
    try:
        text = source.read_text(encoding="utf-8")
    except OSError as exc:
        raise DesignInputError("review 文件无法读取", code="review_missing") from exc
    return DeckDesignReview.model_validate_json(text)
