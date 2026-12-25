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
from pptforge.refine.optimize import (
    LAYOUT_OPTIMIZE_SKELETON,
    OPTIMIZE_STRATEGIES,
    build_optimized_page,
    theme_from_profile,
)
from pptforge.refine.template import TemplateProfile, load_template_profile, match_layout
from pptforge.refine.text_split import TextSplitPart, split_text_element

# v1 contract is additive: strategy/optimized_page/action=redesign only appear
# when strategy=optimize; preserve_theme_shapes only appears when enabled;
# default preserve output remains byte-compatible with v1.
PLAN_SCHEMA_VERSION = 1
CONTENT_MODES = ("verbatim", "normalize", "rewrite")


def _layout_mapping_reason(entry: dict[str, Any]) -> str:
    role_labels = {
        "container": "卡片容器文本拆分并保留布局",
        "card": "卡片/色块形状保留布局",
        "text": "文本框保留布局",
        "decoration": "装饰/背景形状保留",
        "title": "标题→标题区",
        "body": "正文→正文区",
        "key": "要点→要点区",
        "caption": "图注→图注区",
        "note": "注释→注释区",
        "native_table": "原生表格保真重建",
        "native_chart": "原生图表保真重建",
        "native_picture": "原生图片保真重建",
    }
    parts = [role_labels.get(str(entry.get("role")), str(entry.get("role")))]
    actions = entry.get("actions")
    action_set = set(actions) if isinstance(actions, list) else set()
    if "detach_text" in action_set:
        parts.append("卡片文本移至安全区域避免重叠")
    if "preserve_native" in action_set:
        parts.append("原生对象保真保留（类型/数据/样式/外观不降级）")
    if "theme_normalize" in action_set:
        parts.append("统一主题配色与投影级字体")
    if "font_normalize" in action_set:
        parts.append("字体统一 Microsoft YaHei")
    if "size_projection" in action_set:
        before = entry.get("sizes_before_pt")
        after = entry.get("sizes_after_pt")
        parts.append(f"投影级字号调整 {before}→{after}pt")
    if "spacing_normalize" in action_set:
        parts.append("行距/段距规范化")
    if "contrast_fix" in action_set:
        parts.append("对比度修复")
    if (
        "detach_text" not in action_set
        and "preserve_native" not in action_set
    ):
        parts.append("保留原几何/填充/线条")
    parts.append("内容保留")
    return "；".join(parts)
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
    preserve_theme_shapes: bool = False

    def to_dict(self) -> dict[str, Any]:
        return {
            "schema_version": self.schema_version,
            "source_path": self.source_path,
            "source_sha256": self.source_sha256,
            "template_origin": self.template_origin,
            "template_path": self.template_path,
            "content_mode": self.content_mode,
            **({"strategy": self.strategy} if self.strategy != "preserve" else {}),
            **(
                {"preserve_theme_shapes": True}
                if self.preserve_theme_shapes
                else {}
            ),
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
    preserve_theme_shapes: bool = False,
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
        optimize_content = strategy == "optimize" and (
            slide.role_hint == "content"
            or (
                preserve_theme_shapes
                and slide.role_hint in ("cover", "summary")
            )
        )
        if optimize_content:
            has_unsupported = any(item.action == "unsupported" for item in planned)
            spec: dict[str, Any] | None = None
            opt_reason = ""
            if has_unsupported:
                opt_reason = "含不支持对象"
            else:
                canvas_w = profile.slide_width_in or ir.slide_width_in
                canvas_h = profile.slide_height_in or ir.slide_height_in
                spec, opt_reason = build_optimized_page(
                    slide,
                    canvas_w,
                    canvas_h,
                    preserve_theme_shapes=preserve_theme_shapes,
                    source_width_in=ir.slide_width_in,
                    source_height_in=ir.slide_height_in,
                    theme=theme_from_profile(
                        profile,
                        canvas_w if canvas_w and canvas_w > 0 else 13.333,
                        canvas_h if canvas_h and canvas_h > 0 else 7.5,
                    ),
                )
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
        effective_overflow = overflow and optimization_spec is None
        split_page = effective_overflow and len(placeable) >= 2
        text_fragments: list[list[TextSplitPart]] | None = None
        split_reason = ""
        if effective_overflow and split_text and len(placeable) == 1:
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
                "subtitle": "副标题/元信息→副标题区",
                "meta": "元信息/日期→页脚元信息区",
                "track": "条目→轨迹",
                "point": "结论要点→结论行",
                "claim": "末条→结论带",
                "empty": "空文本框移除",
            }
            raw_roles = optimization_spec.get("roles", {})
            roles: dict[str, str] = raw_roles if isinstance(raw_roles, dict) else {}
            raw_entries = optimization_spec.get("elements")
            layout_entries: dict[str, dict[str, Any]] = {}
            if skeleton == LAYOUT_OPTIMIZE_SKELETON and isinstance(raw_entries, list):
                for entry in raw_entries:
                    if isinstance(entry, dict) and isinstance(
                        entry.get("source_id"), str
                    ):
                        layout_entries[entry["source_id"]] = entry
            for item in placeable:
                role = str(roles.get(item.source_id, "track"))
                item.action = "redesign"
                item.target_page = target_pages[0]
                if skeleton == LAYOUT_OPTIMIZE_SKELETON:
                    entry = layout_entries.get(item.source_id, {"role": role})
                    item.reason = _layout_mapping_reason(entry)
                else:
                    item.reason = (
                        f"骨架重排：{role_labels.get(role, role)}"
                        f"（optimize→{skeleton}）"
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
            if effective_overflow:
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
        preserve_theme_shapes=preserve_theme_shapes,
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
    preserve_theme_shapes: bool = False,
) -> RefinePlan:
    """只读抽取源稿 → 诊断 → 模板 profile → 计划；不改源文件。"""
    ir = extract_deck(source, preserve_theme_shapes=preserve_theme_shapes)
    report = diagnose_ir(ir, page_limit=page_limit)
    profile = load_template_profile(source, template)
    return build_plan(
        ir,
        report,
        profile,
        content_mode=content_mode,
        strategy=strategy,
        preserve_theme_shapes=preserve_theme_shapes,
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


def _load_element_dict(raw: Any) -> PlanElement:
    if not isinstance(raw, dict):
        raise ValueError("计划元素必须是对象")
    source_id = raw.get("source_id")
    kind = raw.get("kind")
    action = raw.get("action")
    if not isinstance(source_id, str) or not isinstance(kind, str) or not isinstance(action, str):
        raise ValueError("计划元素缺少 source_id/kind/action")
    target_page = raw.get("target_page")
    if target_page is not None and (
        not isinstance(target_page, int) or isinstance(target_page, bool)
    ):
        raise ValueError("计划元素 target_page 必须是整数或 null")
    reason = raw.get("reason", "")
    if not isinstance(reason, str):
        raise ValueError("计划元素 reason 必须是字符串")
    fragment_index = raw.get("fragment_index")
    fragment_count = raw.get("fragment_count")
    if fragment_index is not None and (
        not isinstance(fragment_index, int) or isinstance(fragment_index, bool)
    ):
        raise ValueError("fragment_index 必须是整数或 null")
    if fragment_count is not None and (
        not isinstance(fragment_count, int) or isinstance(fragment_count, bool)
    ):
        raise ValueError("fragment_count 必须是整数或 null")
    fragment_parts = raw.get("fragment_parts")
    if fragment_parts is not None:
        if not isinstance(fragment_parts, list) or any(
            not isinstance(part, dict)
            or not isinstance(part.get("paragraph"), int)
            or isinstance(part.get("paragraph"), bool)
            or not isinstance(part.get("text"), str)
            for part in fragment_parts
        ):
            raise ValueError("fragment_parts 格式非法")
    return PlanElement(
        source_id=source_id,
        kind=kind,
        action=action,
        target_page=target_page,
        reason=reason,
        fragment_index=fragment_index,
        fragment_count=fragment_count,
        fragment_parts=fragment_parts,
    )


def _load_page_dict(raw: Any) -> PlanPage:
    if not isinstance(raw, dict):
        raise ValueError("计划页面必须是对象")
    source_page = raw.get("source_page")
    if not isinstance(source_page, int) or isinstance(source_page, bool):
        raise ValueError("计划页面 source_page 必须是整数")
    target_pages = raw.get("target_pages")
    if not isinstance(target_pages, list) or any(
        not isinstance(page, int) or isinstance(page, bool) for page in target_pages
    ):
        raise ValueError("计划页面 target_pages 必须是整数数组")
    role_hint = raw.get("role_hint", "content")
    action = raw.get("action")
    if not isinstance(role_hint, str) or not isinstance(action, str):
        raise ValueError("计划页面缺少 role_hint/action")
    layout_name = raw.get("layout_name")
    if layout_name is not None and not isinstance(layout_name, str):
        raise ValueError("layout_name 必须是字符串或 null")
    skeleton = raw.get("skeleton")
    if skeleton is not None and not isinstance(skeleton, str):
        raise ValueError("skeleton 必须是字符串或 null")
    layout_matched_by = raw.get("layout_matched_by", "")
    layout_reason = raw.get("layout_reason", "")
    if not isinstance(layout_matched_by, str) or not isinstance(layout_reason, str):
        raise ValueError("layout 字段必须是字符串")
    raw_elements = raw.get("elements", [])
    if not isinstance(raw_elements, list):
        raise ValueError("elements 必须是数组")
    raw_needs = raw.get("needs_user", [])
    if not isinstance(raw_needs, list) or any(not isinstance(v, str) for v in raw_needs):
        raise ValueError("needs_user 必须是字符串数组")
    optimized = raw.get("optimized_page")
    if optimized is not None and not isinstance(optimized, dict):
        raise ValueError("optimized_page 必须是对象或 null")
    return PlanPage(
        source_page=source_page,
        target_pages=list(target_pages),
        role_hint=role_hint,
        action=action,
        layout_name=layout_name,
        layout_matched_by=layout_matched_by,
        layout_reason=layout_reason,
        skeleton=skeleton,
        elements=[_load_element_dict(item) for item in raw_elements],
        needs_user=list(raw_needs),
        optimized_page=optimized,
    )


def plan_from_dict(data: dict[str, Any]) -> RefinePlan:
    """Deserialize a plan JSON payload (including strategy/optimized_page)."""
    if not isinstance(data, dict):
        raise ValueError("计划必须是 JSON 对象")
    schema_version = data.get("schema_version")
    if schema_version != PLAN_SCHEMA_VERSION:
        raise ValueError(f"不支持的 plan schema_version：{schema_version!r}")
    content_mode = data.get("content_mode", "verbatim")
    if content_mode not in CONTENT_MODES:
        raise ValueError(f"不支持的内容模式：{content_mode!r}")
    strategy = data.get("strategy", "preserve")
    if strategy not in OPTIMIZE_STRATEGIES:
        raise ValueError(f"不支持的优化策略：{strategy!r}")
    preserve_theme_shapes = data.get("preserve_theme_shapes", False)
    if not isinstance(preserve_theme_shapes, bool):
        raise ValueError("preserve_theme_shapes 必须是布尔值")
    page_limit = data.get("page_limit")
    if page_limit is not None and (
        not isinstance(page_limit, int) or isinstance(page_limit, bool)
    ):
        raise ValueError("page_limit 必须是整数或 null")
    raw_findings = data.get("findings", {})
    if not isinstance(raw_findings, dict) or any(
        not isinstance(key, str) or not isinstance(value, int)
        for key, value in raw_findings.items()
    ):
        raise ValueError("findings 必须是字符串到整数对象")
    raw_fallbacks = data.get("fallbacks", [])
    if not isinstance(raw_fallbacks, list) or any(
        not isinstance(note, dict) for note in raw_fallbacks
    ):
        raise ValueError("fallbacks 必须是对象数组")
    unsupported = data.get("unsupported", [])
    needs_user = data.get("needs_user", [])
    if not isinstance(unsupported, list) or not isinstance(needs_user, list):
        raise ValueError("unsupported/needs_user 必须是数组")
    raw_pages = data.get("pages", [])
    if not isinstance(raw_pages, list):
        raise ValueError("pages 必须是数组")
    template_path = data.get("template_path")
    if template_path is not None and not isinstance(template_path, str):
        raise ValueError("template_path 必须是字符串或 null")
    template_origin = data.get("template_origin", "source")
    if not isinstance(template_origin, str):
        raise ValueError("template_origin 必须是字符串")
    source_path = data.get("source_path", "")
    source_sha256 = data.get("source_sha256", "")
    if not isinstance(source_path, str) or not isinstance(source_sha256, str):
        raise ValueError("source_path/source_sha256 必须是字符串")
    pages = [_load_page_dict(page) for page in raw_pages]
    for page in pages:
        if strategy != "optimize" and (
            page.action == "redesign" or page.optimized_page is not None
        ):
            raise ValueError(
                "strategy != 'optimize' 的计划不允许 redesign/optimized_page"
            )
        if page.action == "redesign" and page.optimized_page is None:
            raise ValueError(f"P{page.source_page} redesign 缺少 optimized_page")
    return RefinePlan(
        schema_version=PLAN_SCHEMA_VERSION,
        source_path=source_path,
        source_sha256=source_sha256,
        template_origin=template_origin,
        template_path=template_path,
        content_mode=content_mode,
        strategy=strategy,
        preserve_theme_shapes=preserve_theme_shapes,
        page_limit=page_limit,
        findings={str(k): int(v) for k, v in raw_findings.items()},
        fallbacks=[dict(note) for note in raw_fallbacks],
        unsupported=list(unsupported),
        needs_user=list(needs_user),
        pages=pages,
    )


def load_plan(path: str | Path) -> RefinePlan:
    plan_path = Path(path)
    if not plan_path.is_file():
        raise FileNotFoundError(f"计划文件不存在：{plan_path}")
    try:
        data = json.loads(plan_path.read_text(encoding="utf-8"))
    except json.JSONDecodeError as exc:
        raise ValueError(f"计划文件不是合法 JSON：{exc}") from exc
    return plan_from_dict(data)
