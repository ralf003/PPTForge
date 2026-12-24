"""Refine 改造计划（RF-005）：把 ContentIR + 诊断 + 模板 profile 转成可审阅计划。

只读、确定性、可 JSON 序列化（同输入同输出）。计划覆盖全部源元素：
- 页级动作：``layout``（按模板/源版式重建）、``skeleton``（版式未匹配回退 PPTForge 骨架）、
  ``split``（超容量拆页：RD003/ST005 触发时分配两个目标页）；
- 元素动作：verbatim→``preserve``、normalize→``normalize``、rewrite→``rewrite``；
  不支持的源对象（kind=other / unsupported_reason）→``unsupported``
  （target_page=None，登记进 unsupported）；
- verbatim 不允许静默 drop：每个源元素都出现在计划里；
- needs_user：页数超目标（RD005）、仅单个内容元素超容量时的拆页确认。
"""

from __future__ import annotations

import json
import math
import os
import tempfile
from copy import deepcopy
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any

from pptforge.refine.diagnose import DiagnoseReport, diagnose_ir
from pptforge.refine.extract import extract_deck
from pptforge.refine.ir import ContentIR, SourceSlide
from pptforge.refine.optimize import OPTIMIZE_STRATEGIES, build_optimized_page
from pptforge.refine.template import TemplateProfile, load_template_profile, match_layout
from pptforge.refine.text_split import TextSplitPart, split_text_element

# v1 contract is additive: strategy/optimized_page/action=redesign only appear
# when strategy=optimize; default preserve output remains byte-compatible with v1.
PLAN_SCHEMA_VERSION = 1
CONTENT_MODES = ("verbatim", "normalize", "rewrite")
_ELEMENT_ACTION = {"verbatim": "preserve", "normalize": "normalize", "rewrite": "rewrite"}
_OVERFLOW_CODES = ("RD003", "ST005")


@dataclass
class PlanElement:
    source_id: str
    kind: str
    action: str
    target_page: int | None
    reason: str = ""
    fragment_index: int | None = None
    fragment_count: int | None = None
    fragment_parts: list[dict[str, Any]] | None = None

    def to_dict(self) -> dict[str, Any]:
        data: dict[str, Any] = {
            "source_id": self.source_id,
            "kind": self.kind,
            "action": self.action,
            "target_page": self.target_page,
            "reason": self.reason,
        }
        if self.fragment_index is not None:
            data["fragment_index"] = self.fragment_index
            data["fragment_count"] = self.fragment_count
            data["fragment_parts"] = [
                {"paragraph": int(part["paragraph"]), "text": str(part["text"])}
                for part in (self.fragment_parts or [])
            ]
        return data


@dataclass
class PlanPage:
    source_page: int
    target_pages: list[int]
    role_hint: str
    action: str
    layout_name: str | None
    layout_matched_by: str
    layout_reason: str
    skeleton: str | None
    elements: list[PlanElement] = field(default_factory=list)
    needs_user: list[str] = field(default_factory=list)
    optimized_page: dict[str, Any] | None = None

    def to_dict(self) -> dict[str, Any]:
        data: dict[str, Any] = {
            "source_page": self.source_page,
            "target_pages": list(self.target_pages),
            "role_hint": self.role_hint,
            "action": self.action,
            "layout_name": self.layout_name,
            "layout_matched_by": self.layout_matched_by,
            "layout_reason": self.layout_reason,
            "skeleton": self.skeleton,
            "elements": [element.to_dict() for element in self.elements],
            "needs_user": list(self.needs_user),
        }
        if self.optimized_page is not None:
            data["optimized_page"] = deepcopy(self.optimized_page)
        return data


@dataclass
class RefinePlan:
    schema_version: int = PLAN_SCHEMA_VERSION
    source_path: str = ""
    source_sha256: str = ""
    template_origin: str = "source"
    template_path: str | None = None
    content_mode: str = "verbatim"
    strategy: str = "preserve"
    page_limit: int | None = None
    findings: dict[str, int] = field(default_factory=dict)
    fallbacks: list[dict[str, str]] = field(default_factory=list)
    unsupported: list[str] = field(default_factory=list)
    needs_user: list[str] = field(default_factory=list)
    pages: list[PlanPage] = field(default_factory=list)

    def to_dict(self) -> dict[str, Any]:
        return {
            "schema_version": self.schema_version,
            "source_path": self.source_path,
            "source_sha256": self.source_sha256,
            "template_origin": self.template_origin,
            "template_path": self.template_path,
            "content_mode": self.content_mode,
            **({"strategy": self.strategy} if self.strategy != "preserve" else {}),
            "page_limit": self.page_limit,
            "findings": dict(self.findings),
            "fallbacks": [dict(note) for note in self.fallbacks],
            "unsupported": list(self.unsupported),
            "needs_user": list(self.needs_user),
            "pages": [page.to_dict() for page in self.pages],
        }

    def to_json(self, indent: int = 2) -> str:
        return json.dumps(self.to_dict(), ensure_ascii=False, indent=indent)


def _pick_skeleton(slide: SourceSlide) -> str:
    kinds = {element.kind for element in slide.flat_elements()}
    if "table" in kinds:
        return "table"
    if "chart" in kinds:
        return "chart"
    return "track"


def _unsupported(element_kind: str, unsupported_reason: str | None) -> bool:
    return element_kind == "other" or bool(unsupported_reason)


def build_plan(
    ir: ContentIR,
    report: DiagnoseReport,
    profile: TemplateProfile,
    *,
    content_mode: str = "verbatim",
    strategy: str = "preserve",
    page_limit: int | None = None,
    split_text: bool = False,
) -> RefinePlan:
    """由 ContentIR、诊断报告与模板 profile 生成确定性改造计划（只读）。"""
    if strategy not in OPTIMIZE_STRATEGIES:
        raise ValueError(
            f"不支持的优化策略：{strategy!r}（可选 {', '.join(OPTIMIZE_STRATEGIES)}）"
        )
    if strategy == "optimize" and content_mode != "verbatim":
        raise ValueError("optimize 策略目前仅支持 verbatim 内容模式")
    if content_mode not in CONTENT_MODES:
        raise ValueError(
            f"不支持的内容模式：{content_mode!r}（可选 {', '.join(CONTENT_MODES)}）"
        )
    if page_limit is not None and page_limit < 1:
        raise ValueError("page_limit 必须为正整数")
    problems = ir.validate()
    if problems:
        raise ValueError("ContentIR 校验失败：" + "；".join(problems))

    overflow_pages = {
        finding.page
        for finding in report.findings
        if finding.page is not None and finding.code in _OVERFLOW_CODES
    }
    fallbacks: list[dict[str, str]] = [note.to_dict() for note in profile.fallbacks]
    unsupported_ids: list[str] = []
    global_needs_user: list[str] = []
    pages: list[PlanPage] = []
    cursor = 1
    element_action = _ELEMENT_ACTION[content_mode]

    for slide in ir.slides:
        match = match_layout(
            profile, layout_name=slide.layout_name, role_hint=slide.role_hint
        )
        layout_ok = match.layout is not None
        layout_name = match.layout.name if match.layout is not None else None
        skeleton = None if layout_ok else _pick_skeleton(slide)
        if not layout_ok:
            fallbacks.append(
                {
                    "code": "RD006",
                    "message": f"P{slide.index} 版式未匹配，回退 PPTForge 骨架 {skeleton}",
                    "detail": match.reason,
                }
            )
        overflow = slide.index in overflow_pages
        flat = slide.flat_elements()
        planned: list[PlanElement] = []
        for element in flat:
            if _unsupported(element.kind, element.unsupported_reason):
                reason = element.unsupported_reason or "unsupported shape"
                planned.append(
                    PlanElement(
                        source_id=element.id,
                        kind=element.kind,
                        action="unsupported",
                        target_page=None,
                        reason=reason,
                    )
                )
                unsupported_ids.append(element.id)
            else:
                planned.append(
                    PlanElement(
                        source_id=element.id,
                        kind=element.kind,
                        action=element_action,
                        target_page=None,
                        reason=element.degradation_note or "",
                    )
                )

        placeable = [item for item in planned if item.action != "unsupported"]
        page_needs_user: list[str] = []
        optimization_spec: dict[str, Any] | None = None
        if strategy == "optimize" and not overflow and slide.role_hint == "content":
            has_unsupported = any(item.action == "unsupported" for item in planned)
            spec: dict[str, Any] | None = None
            opt_reason = ""
            if has_unsupported:
                opt_reason = "含不支持对象"
            else:
                canvas_w = profile.slide_width_in or ir.slide_width_in
                canvas_h = profile.slide_height_in or ir.slide_height_in
                spec, opt_reason = build_optimized_page(slide, canvas_w, canvas_h)
            if spec is not None:
                optimization_spec = spec
            else:
                fallbacks.append(
                    {
                        "code": "OPT-001",
                        "message": f"P{slide.index} 未应用 optimize 重排：{opt_reason}",
                        "detail": "保留原版式（preserve 路径）",
                    }
                )
        split_page = overflow and len(placeable) >= 2
        text_fragments: list[list[TextSplitPart]] | None = None
        split_reason = ""
        if overflow and split_text and len(placeable) == 1:
            candidate = next(
                (item for item in flat if item.id == placeable[0].source_id), None
            )
            if candidate is not None and candidate.kind == "text":
                split_result = split_text_element(candidate)
                if split_result.ok:
                    text_fragments = split_result.fragments
                else:
                    split_reason = split_result.reason
        if optimization_spec is not None and placeable:
            target_pages = [cursor]
            action = "redesign"
            cursor += 1
            skeleton = str(optimization_spec["skeleton"])
            role_labels = {
                "title": "标题→标题区",
                "track": "条目→轨迹",
                "claim": "末条→结论带",
                "empty": "空文本框移除",
            }
            raw_roles = optimization_spec.get("roles", {})
            roles: dict[str, str] = raw_roles if isinstance(raw_roles, dict) else {}
            for item in placeable:
                role = str(roles.get(item.source_id, "track"))
                item.action = "redesign"
                item.target_page = target_pages[0]
                item.reason = (
                    f"骨架重排：{role_labels.get(role, role)}（optimize→{skeleton}）"
                )
        elif text_fragments is not None and placeable:
            sole = placeable[0]
            total = len(text_fragments)
            target_pages = [cursor + i for i in range(total)]
            action = "split"
            cursor += len(target_pages)
            insert_at = planned.index(sole)
            planned[insert_at : insert_at + 1] = [
                PlanElement(
                    source_id=sole.source_id,
                    kind=sole.kind,
                    action=sole.action,
                    target_page=target_pages[i],
                    reason=f"文本按段/句拆页 {i + 1}/{total}",
                    fragment_index=i,
                    fragment_count=total,
                    fragment_parts=[part.to_dict() for part in fragment],
                )
                for i, fragment in enumerate(text_fragments)
            ]
        elif split_page:
            target_pages = [cursor, cursor + 1]
            action = "split"
            cursor += len(target_pages)
            split_at = math.ceil(len(placeable) / 2)
            for item in placeable[:split_at]:
                item.target_page = target_pages[0]
            for item in placeable[split_at:]:
                item.target_page = target_pages[1]
        else:
            target_pages = [cursor]
            action = "layout" if layout_ok else "skeleton"
            cursor += 1
            for item in placeable:
                item.target_page = target_pages[0]
            if overflow:
                if len(placeable) == 1:
                    suffix = (
                        f"（{split_reason}；当前计划按单页保留）"
                        if split_reason
                        else "（当前计划按单页保留）"
                    )
                    page_needs_user.append(
                        f"P{slide.index} 仅单个内容元素超容量，需人工确认拆页方式" + suffix
                    )
                else:
                    page_needs_user.append(
                        f"P{slide.index} 内容超容量但无可放置元素（仅不支持对象），需人工确认"
                    )

        pages.append(
            PlanPage(
                source_page=slide.index,
                target_pages=target_pages,
                role_hint=slide.role_hint,
                action=action,
                layout_name=layout_name,
                layout_matched_by=match.matched_by,
                layout_reason=match.reason,
                skeleton=skeleton,
                elements=planned,
                needs_user=page_needs_user,
                optimized_page=optimization_spec,
            )
        )
        global_needs_user.extend(page_needs_user)

    for finding in report.findings:
        if finding.code == "RD005":
            global_needs_user.append(f"{finding.message}（需人工确认删减/合并）")

    target_page_total = cursor - 1
    if page_limit is not None and target_page_total > page_limit:
        rd005_reported = any(finding.code == "RD005" for finding in report.findings)
        if not rd005_reported or target_page_total != len(ir.slides):
            split_pages = [page.source_page for page in pages if page.action == "split"]
            global_needs_user.append(
                f"计划目标页数 {target_page_total} 超过目标上限 {page_limit}"
                f"（源 {len(ir.slides)} 页，拆页来源页 {split_pages}），需人工确认删减/合并"
            )

    template_path = profile.path if profile.origin == "template" else None
    return RefinePlan(
        schema_version=PLAN_SCHEMA_VERSION,
        source_path=ir.source_path,
        source_sha256=ir.source_sha256,
        template_origin=profile.origin,
        template_path=template_path,
        content_mode=content_mode,
        strategy=strategy,
        page_limit=page_limit,
        findings=report.counts(),
        fallbacks=fallbacks,
        unsupported=unsupported_ids,
        needs_user=global_needs_user,
        pages=pages,
    )


def plan_deck(
    source: str | Path,
    *,
    template: str | Path | None = None,
    content_mode: str = "verbatim",
    strategy: str = "preserve",
    page_limit: int | None = None,
    split_text: bool = False,
) -> RefinePlan:
    """只读抽取源稿 → 诊断 → 模板 profile → 计划；不改源文件。"""
    ir = extract_deck(source)
    report = diagnose_ir(ir, page_limit=page_limit)
    profile = load_template_profile(source, template)
    return build_plan(
        ir,
        report,
        profile,
        content_mode=content_mode,
        strategy=strategy,
        page_limit=page_limit,
        split_text=split_text,
    )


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


def write_plan_json(plan: RefinePlan, path: str | Path) -> Path:
    """原子写入计划 JSON；失败不留下半截文件。"""
    target = Path(path)
    _atomic_write_text(target, plan.to_json() + "\n")
    return target
