"""角色产物 schema：角色之间的结构化交接契约。

判断类角色（Director/Researcher/...）由可替换 LLM 后端承担，
但产物必须落到确定性 dataclass 并通过校验，禁止把自由文本直接传给下游。
"""

from __future__ import annotations

import json
from dataclasses import dataclass, field
from typing import Any

from pptforge.models import ROLES, SKELETONS

SOURCE_REF_KINDS = ("section", "paragraph", "table", "image")
PROVENANCE_STATUSES = ("supported", "gap", "unsupported")


@dataclass
class PageBrief:
    """Director 产物：一页的定调（冻结后下游不得偏离）。"""

    topic: str
    claim: str
    page_role: str
    audience: str = "通用技术听众"
    principles: list[str] = field(default_factory=list)

    def validate(self) -> list[str]:
        problems: list[str] = []
        if not self.topic.strip():
            problems.append("页面主题不能为空")
        if not self.claim.strip():
            problems.append("本页唯一主张不能为空")
        if self.page_role not in ROLES:
            problems.append(f"页型 {self.page_role!r} 不受支持，可选 {ROLES}")
        return problems


@dataclass
class ClaimCard:
    """Researcher 产物：一张主张卡（claim/support/evidence/gap）。"""

    claim: str
    support: str
    evidence: list[str] = field(default_factory=list)
    gap: str | None = None
    source_refs: list[str] = field(default_factory=list)

    def validate(self) -> list[str]:
        problems: list[str] = []
        if not self.claim.strip():
            problems.append("claim 不能为空")
        if not self.support.strip():
            problems.append("support 不能为空")
        # evidence 与 gap 至少其一：暂无可核验证据时允许只在 gap 标注，
        # 不逼迫往 evidence 里塞占位证据；两者皆空才报错。
        if not self.evidence and not (self.gap and self.gap.strip()):
            problems.append("evidence 至少一条；暂无可核验证据时必须在 gap 标注信息缺口")
        if not isinstance(self.source_refs, list):
            problems.append("source_refs 必须是字符串数组")
        else:
            for i, ref in enumerate(self.source_refs, start=1):
                if not isinstance(ref, str) or not ref.strip():
                    problems.append(f"source_refs[{i}] 不能为空")
        return problems

    def to_dict(self) -> dict[str, Any]:
        return {
            "claim": self.claim,
            "support": self.support,
            "evidence": list(self.evidence),
            "gap": self.gap,
            "source_refs": list(self.source_refs),
        }


@dataclass
class ResearchBrief:
    """Researcher 对一页的完整研究产物。"""

    brief: PageBrief
    cards: list[ClaimCard] = field(default_factory=list)

    def validate(self) -> list[str]:
        problems = self.brief.validate()
        if not self.cards:
            problems.append("Researcher 至少产出一张主张卡")
        for i, card in enumerate(self.cards, start=1):
            for p in card.validate():
                problems.append(f"主张卡{i}：{p}")
        return problems


@dataclass
class DeckPagePlan:
    """DeckBrief 中一页的冻结规划：页型、唯一主张、骨架（仅 content 允许）。

    与 PageBrief 的区别：PageBrief 是逐页独立定调的产物，本结构是整份大纲
    一次冻结时的一页，页序与跨页衔接由 DeckBrief 统一校验。
    ``source_refs``/``note`` 为 GEN-002 扩展的来源引用与页面说明，默认空以保持
    既有 Director 产物与测试兼容；文档素材规划器保证逐页填写并可追溯到原素材。
    """

    topic: str
    claim: str
    page_role: str
    skeleton: str | None = None
    principles: list[str] = field(default_factory=list)
    source_refs: list[str] = field(default_factory=list)
    note: str = ""

    def validate(self) -> list[str]:
        problems: list[str] = []
        if not self.topic.strip():
            problems.append("页面主题不能为空")
        if not self.claim.strip():
            problems.append("本页唯一主张不能为空")
        if self.page_role not in ROLES:
            problems.append(f"页型 {self.page_role!r} 不受支持，可选 {ROLES}")
        if self.page_role == "content":
            if self.skeleton is None:
                problems.append("content 页必须冻结一个骨架，否则会被 RV002 拦截")
            elif self.skeleton not in SKELETONS:
                problems.append(
                    f"骨架 {self.skeleton!r} 不受支持，可选 {SKELETONS}"
                )
        elif self.skeleton is not None:
            problems.append(
                f"{self.page_role} 页走基础页型，不得挂骨架（收到 {self.skeleton!r}）"
            )
        if not isinstance(self.source_refs, list):
            problems.append("source_refs 必须是字符串数组")
        else:
            for i, ref in enumerate(self.source_refs, start=1):
                if not isinstance(ref, str) or not ref.strip():
                    problems.append(f"source_refs[{i}] 不能为空")
        return problems

    def to_dict(self) -> dict[str, Any]:
        return {
            "topic": self.topic,
            "claim": self.claim,
            "page_role": self.page_role,
            "skeleton": self.skeleton,
            "principles": list(self.principles),
            "source_refs": list(self.source_refs),
            "note": self.note,
        }


@dataclass
class DeckBrief:
    """Director 一次冻结的整份大纲：论点链主线 + 逐页规划 + 页序硬约束。

    冻结后下游不得偏离：content 页的研究与设计都以对应 DeckPagePlan 为准，
    封面/结论的衔接由本结构的页序规则保证，而不是出片后再补。
    """

    title: str
    audience: str
    pages: list[DeckPagePlan]
    thesis: str = ""
    source_path: str = ""
    source_sha256: str = ""
    generation_mode: str = ""
    warnings: list[str] = field(default_factory=list)

    def validate(self) -> list[str]:
        problems: list[str] = []
        if not self.title.strip():
            problems.append("Deck 标题不能为空")
        if not self.thesis.strip():
            problems.append("论点链主线 thesis 不能为空")
        if not self.pages:
            problems.append("Deck 至少需要一页")
        for i, plan in enumerate(self.pages, start=1):
            for p in plan.validate():
                problems.append(f"第{i}页：{p}")
        if self.pages:
            if self.pages[0].page_role != "cover":
                problems.append("页序错误：首页必须是 cover 封面页")
            if self.pages[-1].page_role != "summary":
                problems.append("页序错误：末页必须是 summary 结论页")
        # 论点链必须在推进：完全相同的 claim 不允许出现两次
        seen: set[str] = set()
        for i, plan in enumerate(self.pages, start=1):
            key = plan.claim.strip()
            if key in seen:
                problems.append(f"第{i}页主张与前页重复：{key!r}，论点链不得原地重复")
            seen.add(key)
        return problems

    def to_dict(self) -> dict[str, Any]:
        return {
            "title": self.title,
            "audience": self.audience,
            "thesis": self.thesis,
            "pages": [page.to_dict() for page in self.pages],
            "source_path": self.source_path,
            "source_sha256": self.source_sha256,
            "generation_mode": self.generation_mode,
            "warnings": list(self.warnings),
        }

    def to_json(self, *, indent: int | None = None) -> str:
        return json.dumps(
            self.to_dict(),
            ensure_ascii=False,
            sort_keys=True,
            indent=indent,
        )


@dataclass(frozen=True)
class SourceRef:
    """素材定位：kind + 原始 locator + 1-based 章节/条目序号，生成稳定 canonical ref。"""

    kind: str
    locator: str
    section_index: int
    item_index: int | None = None
    section_title: str = ""

    @property
    def ref(self) -> str:
        base = f"{self.kind}#{self.section_index}"
        if self.item_index is not None:
            base += f".{self.item_index}"
        return f"{base}@{self.locator}"

    def __str__(self) -> str:
        return self.ref

    def validate(self) -> list[str]:
        problems: list[str] = []
        if self.kind not in SOURCE_REF_KINDS:
            problems.append(f"未知来源类型 {self.kind!r}，可选 {SOURCE_REF_KINDS}")
        if not isinstance(self.locator, str) or not self.locator.strip():
            problems.append("来源 locator 不能为空")
        if self.section_index < 1:
            problems.append("section_index 必须从 1 开始")
        if self.kind == "section":
            if self.item_index is not None:
                problems.append("section 来源不得带 item_index")
        elif self.item_index is None or self.item_index < 1:
            problems.append(f"{self.kind} 来源必须提供 >=1 的 item_index")
        return problems

    def to_dict(self) -> dict[str, Any]:
        return {
            "ref": self.ref,
            "kind": self.kind,
            "locator": self.locator,
            "section_index": self.section_index,
            "item_index": self.item_index,
            "section_title": self.section_title,
        }


@dataclass
class ProtectedField:
    """一个受保护字段（数字/引用/引号片段/专有术语）及其来源定位。"""

    kind: str
    text: str
    source_refs: list[str] = field(default_factory=list)
    occurrences: int = 1
    preserved: bool = True
    omitted_occurrences: int = 0

    def to_dict(self) -> dict[str, Any]:
        return {
            "kind": self.kind,
            "text": self.text,
            "source_refs": list(self.source_refs),
            "occurrences": self.occurrences,
            "preserved": self.preserved,
            "omitted_occurrences": self.omitted_occurrences,
        }


@dataclass
class ProtectedViolation:
    """受保护字段核对失败：缺失/改写/数量不一致/输出凭空新增。"""

    code: str
    kind: str
    token: str
    message: str
    expected: int | None = None
    actual: int | None = None

    def to_dict(self) -> dict[str, Any]:
        return {
            "code": self.code,
            "kind": self.kind,
            "token": self.token,
            "message": self.message,
            "expected": self.expected,
            "actual": self.actual,
        }


@dataclass
class GapRecord:
    """显式信息缺口：主张/来源无法被素材支持、或素材本身含不确定/缺口口径。"""

    claim_id: str
    claim: str
    reason: str
    source_refs: list[SourceRef] = field(default_factory=list)

    def to_dict(self) -> dict[str, Any]:
        return {
            "claim_id": self.claim_id,
            "claim": self.claim,
            "reason": self.reason,
            "source_refs": [ref.to_dict() for ref in self.source_refs],
        }


@dataclass
class ProvenanceEntry:
    """单条 claim 的来源映射：claim → 素材定位、受保护字段、缺口。"""

    claim_id: str
    claim: str
    page: int | None = None
    source_refs: list[SourceRef] = field(default_factory=list)
    protected_fields: list[ProtectedField] = field(default_factory=list)
    gaps: list[str] = field(default_factory=list)
    status: str = "supported"

    def validate(self) -> list[str]:
        problems: list[str] = []
        if not self.claim_id.strip():
            problems.append("claim_id 不能为空")
        if not self.claim.strip():
            problems.append("claim 不能为空")
        if self.page is not None and self.page < 1:
            problems.append("page 必须 >= 1")
        for i, ref in enumerate(self.source_refs, start=1):
            for p in ref.validate():
                problems.append(f"source_refs[{i}]：{p}")
        for i, field_item in enumerate(self.protected_fields, start=1):
            if not field_item.text:
                problems.append(f"protected_fields[{i}].text 不能为空")
        if self.status not in PROVENANCE_STATUSES:
            problems.append(
                f"status {self.status!r} 不受支持，可选 {PROVENANCE_STATUSES}"
            )
        if not self.source_refs and not any(gap.strip() for gap in self.gaps):
            problems.append("无来源引用时必须在 gaps 显式标注缺口，禁止无依据主张")
        if not self.source_refs and self.status != "unsupported":
            problems.append("无来源引用时 status 必须为 unsupported")
        if self.status == "supported" and self.gaps:
            problems.append("status=supported 与 gaps 非空矛盾，请标为 gap")
        if self.status == "gap" and not any(gap.strip() for gap in self.gaps):
            problems.append("status=gap 必须带非空 gaps")
        if self.status == "unsupported" and self.source_refs:
            problems.append("status=unsupported 不应带来源引用")
        return problems

    def to_dict(self) -> dict[str, Any]:
        return {
            "claim_id": self.claim_id,
            "claim": self.claim,
            "page": self.page,
            "source_refs": [ref.to_dict() for ref in self.source_refs],
            "protected_fields": [item.to_dict() for item in self.protected_fields],
            "gaps": list(self.gaps),
            "status": self.status,
        }


@dataclass
class ProvenanceMap:
    """整份素材的 claim → 来源映射报告，JSON 可序列化且确定性排序。"""

    schema_version: int = 1
    source_path: str = ""
    source_sha256: str = ""
    entries: list[ProvenanceEntry] = field(default_factory=list)
    gaps: list[GapRecord] = field(default_factory=list)
    protected_fields: list[ProtectedField] = field(default_factory=list)
    warnings: list[str] = field(default_factory=list)

    def by_claim(self) -> dict[str, list[SourceRef]]:
        return {entry.claim: list(entry.source_refs) for entry in self.entries}

    def locator_map(self) -> dict[str, list[str]]:
        return {
            entry.claim: [ref.locator for ref in entry.source_refs]
            for entry in self.entries
        }

    def validate(self) -> list[str]:
        problems: list[str] = []
        if not self.entries:
            problems.append("ProvenanceMap 至少需要一条映射")
        seen_ids: set[str] = set()
        seen_claims: set[str] = set()
        for i, entry in enumerate(self.entries, start=1):
            for p in entry.validate():
                problems.append(f"entries[{i}]：{p}")
            if entry.claim_id in seen_ids:
                problems.append(f"entries[{i}]：claim_id 重复 {entry.claim_id!r}")
            seen_ids.add(entry.claim_id)
            if entry.claim in seen_claims:
                problems.append(f"entries[{i}]：claim 重复 {entry.claim!r}")
            seen_claims.add(entry.claim)
        for i, gap in enumerate(self.gaps, start=1):
            if not gap.reason.strip():
                problems.append(f"gaps[{i}]：reason 不能为空")
            if gap.claim_id and gap.claim_id not in seen_ids:
                problems.append(f"gaps[{i}]：claim_id {gap.claim_id!r} 不在 entries 中")
        return problems

    def to_dict(self) -> dict[str, Any]:
        return {
            "schema_version": self.schema_version,
            "source_path": self.source_path,
            "source_sha256": self.source_sha256,
            "entries": [entry.to_dict() for entry in self.entries],
            "gaps": [gap.to_dict() for gap in self.gaps],
            "protected_fields": [item.to_dict() for item in self.protected_fields],
            "warnings": list(self.warnings),
        }

    def to_json(self, *, indent: int | None = None) -> str:
        return json.dumps(
            self.to_dict(),
            ensure_ascii=False,
            sort_keys=True,
            indent=indent,
        )


@dataclass
class ResearchReport:
    """Researcher 文档规划产物：主张卡 + ProvenanceMap + 受保护字段 + 缺口。"""

    schema_version: int = 1
    source_path: str = ""
    source_sha256: str = ""
    mode: str = "rules"
    backend: str = ""
    attempts: int = 1
    brief: DeckBrief | None = None
    cards: list[ClaimCard] = field(default_factory=list)
    provenance: ProvenanceMap = field(default_factory=ProvenanceMap)
    protected_fields: list[ProtectedField] = field(default_factory=list)
    gaps: list[GapRecord] = field(default_factory=list)
    warnings: list[str] = field(default_factory=list)

    def validate(self) -> list[str]:
        problems: list[str] = []
        if self.brief is not None:
            for p in self.brief.validate():
                problems.append(f"brief：{p}")
        if not self.cards:
            problems.append("Researcher 至少产出一张主张卡")
        for i, card in enumerate(self.cards, start=1):
            for p in card.validate():
                problems.append(f"cards[{i}]：{p}")
        for p in self.provenance.validate():
            problems.append(f"provenance：{p}")
        entry_claims = {entry.claim for entry in self.provenance.entries}
        for i, card in enumerate(self.cards, start=1):
            if card.claim not in entry_claims:
                problems.append(f"cards[{i}]：claim 未在 ProvenanceMap 中映射")
        return problems

    def to_dict(self) -> dict[str, Any]:
        return {
            "schema_version": self.schema_version,
            "source_path": self.source_path,
            "source_sha256": self.source_sha256,
            "mode": self.mode,
            "backend": self.backend,
            "attempts": self.attempts,
            "brief": None if self.brief is None else self.brief.to_dict(),
            "cards": [card.to_dict() for card in self.cards],
            "provenance": self.provenance.to_dict(),
            "protected_fields": [item.to_dict() for item in self.protected_fields],
            "gaps": [gap.to_dict() for gap in self.gaps],
            "warnings": list(self.warnings),
        }

    def to_json(self, *, indent: int | None = None) -> str:
        return json.dumps(
            self.to_dict(),
            ensure_ascii=False,
            sort_keys=True,
            indent=indent,
        )
