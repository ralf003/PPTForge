"""GEN-003 文档素材 → 可渲染 Deck 的薄接线。

把 GEN-002 的冻结 ``DeckBrief`` + ``ResearchReport``（主张卡/来源/缺口）
转换成引擎可渲染的 ``Page`` 语义对象（不产出坐标）。封面/分隔页复用
``roles.designer.design_page``；content/summary 使用确定性版式压缩：

- ``table`` 骨架从源文档表格原样取行（不抄写、不编造）；
- 其它骨架从主张卡逐字 evidence 中按句/条目拆出 1–4（topology 至多 5）
  条图面要点，数字/引用/术语截断时避开受保护 token；
- 完整来源引用、证据、缺口、冻结说明写入 note，图面省略的细节不静默丢失。
"""

from __future__ import annotations

import re
from collections.abc import Sequence

from pptforge.io.ingest import DocumentContent
from pptforge.models import Deck, Item, Page
from pptforge.roles.designer import design_page
from pptforge.roles.schemas import (
    ClaimCard,
    DeckBrief,
    DeckPagePlan,
    ResearchReport,
)

_BULLET_RE = re.compile(
    r"^(?:[-*•]\s+|\d+[.)]\s+|\d+、\s*|[（(]\d+[）)]\s*|"
    r"[一二三四五六七八九十]+[、.．]\s*)"
)
_ORDINAL_PREFIX_RE = re.compile(r"^[一二三四五六七八九十\d]+[、.．)]\s*")
_SENTENCE_SPLIT_RE = re.compile(r"(?<=[。！？；!?;])\s*|(?<=[.!?])\s+(?=[A-Z0-9])")
_CLAUSE_SPLIT_RE = re.compile(r"[，。；;！？!?]")
_COLON_SPLIT_RE = re.compile(r"[：:]")
_NUM_TOKEN = r"\d+(?:[.,]\d+)*"
_UNIT_TOKEN = (
    r"万元|亿元|个百分点|%|％|万|亿|倍|元|分钟|小时|个月|天|周|台|家|人|条|项|个"
)
_METRIC_RE = re.compile(
    rf"(?P<num>{_NUM_TOKEN})(?:\s?(?P<unit>{_UNIT_TOKEN}))"
)
_METRIC_RANGE_RE = re.compile(
    rf"{_NUM_TOKEN}\s?(?:{_UNIT_TOKEN})\s*(?:至|到|~|-|–)\s*"
    rf"{_NUM_TOKEN}\s?(?:{_UNIT_TOKEN})"
)
_TARGET_RE = re.compile(
    rf"^(?P<prefix>.*?)(?:从|由)\s*{_NUM_TOKEN}\s?(?:{_UNIT_TOKEN})?\s*"
    rf"(?P<verb>提升至|提升到|缩短至|缩短到|降低至|降低到|减少至|减少到|"
    rf"增长至|增长到|增加至|增加到|下降至|下降到|上升至|上升到)\s*"
    rf"(?P<target>{_NUM_TOKEN})\s?(?P<tunit>{_UNIT_TOKEN})"
)
_PROTECTED_SPAN_RE = re.compile(
    r"\d+(?:[.,:/-]\d+)*(?:\s?(?:万元|亿元|个百分点|%|％|万|亿|倍|元|分钟|小时|个月|"
    r"天|周|台|家|人|条|项|个))?"
    r"|“[^”]*”|\"[^\"]*\"|「[^」]*」|『[^』]*』|[A-Z]{2,}[A-Za-z0-9-]*"
)

_TRACK_CAPACITY = 4
_STAT_CAPACITY = 4
_TOPOLOGY_CAPACITY = 5


def _strip_ordinal(text: str) -> str:
    return _ORDINAL_PREFIX_RE.sub("", text.strip()).strip()


def _is_topic_line(line: str, topic: str) -> bool:
    raw = line.strip()
    if not raw:
        return False
    if raw == topic.strip():
        return True
    cleaned = _BULLET_RE.sub("", raw).strip()
    return cleaned == _strip_ordinal(topic)


def _is_bullet_line(line: str) -> bool:
    return bool(_BULLET_RE.match(line.strip()))


def _join_wrapped_lines(lines: Sequence[str]) -> str:
    out = ""
    for raw in lines:
        text = raw.strip()
        if not text:
            continue
        if not out:
            out = text
            continue
        prev = out[-1]
        if ord(prev) >= 0x2E80 and prev not in "（(":
            out += text
        elif prev in "，。；：！？、":
            out += text
        else:
            out += " " + text
    return out


def _segments_from_evidence(evidence: str, topic: str) -> list[list[str]]:
    lines = [line.strip() for line in evidence.splitlines() if line.strip()]
    segments: list[list[str]] = []
    current: list[str] = []

    def flush() -> None:
        if current:
            segments.append(list(current))
            current.clear()

    for line in lines:
        if _is_topic_line(line, topic):
            flush()
            continue
        if _is_bullet_line(line):
            flush()
            current.append(line)
        else:
            current.append(line)
    flush()
    return segments


def _candidates_from_cards(cards: Sequence[ClaimCard], topic: str) -> list[str]:
    candidates: list[str] = []
    for card in cards:
        for evidence in card.evidence:
            for segment_lines in _segments_from_evidence(evidence, topic):
                merged = _join_wrapped_lines(segment_lines)
                merged = _BULLET_RE.sub("", merged).strip()
                if not merged:
                    continue
                for part in _SENTENCE_SPLIT_RE.split(merged):
                    if not part:
                        continue
                    cleaned = _BULLET_RE.sub("", part).strip(" ，,；;")
                    if not cleaned or _is_topic_line(cleaned, topic):
                        continue
                    if len(_strip_ordinal(cleaned)) < 2:
                        continue
                    if cleaned not in candidates:
                        candidates.append(cleaned)
    if len(candidates) < 2:
        expanded: list[str] = []
        for candidate in candidates:
            clauses = [part.strip() for part in candidate.split("，") if part.strip()]
            clauses = [part for part in clauses if len(part) >= 2]
            for clause in clauses if len(clauses) >= 2 else [candidate]:
                if clause not in expanded:
                    expanded.append(clause)
        if expanded:
            candidates = expanded
    return candidates


def _protected_spans(text: str, protected_terms: Sequence[str]) -> list[tuple[int, int]]:
    spans = [(m.start(), m.end()) for m in _PROTECTED_SPAN_RE.finditer(text)]
    for term in protected_terms:
        if not term:
            continue
        start = 0
        while True:
            idx = text.find(term, start)
            if idx == -1:
                break
            spans.append((idx, idx + len(term)))
            start = idx + len(term)
    return spans


def _clip_with_consumed(
    text: str, limit: int, protected_terms: Sequence[str] = ()
) -> tuple[str, int]:
    stripped = text.strip()
    if len(stripped) <= limit:
        return stripped, len(stripped)
    cut = limit
    for start, end in _protected_spans(stripped, protected_terms):
        if start < cut < end:
            cut = start
            break
    if cut <= 0:
        spans = _protected_spans(stripped, protected_terms)
        cut = spans[0][1] if spans and spans[0][0] == 0 else limit
    if 0 < cut < len(stripped):
        left = stripped[cut - 1]
        right = stripped[cut]
        if left.isascii() and left.isalnum() and right.isascii() and right.isalnum():
            space = stripped.rfind(" ", 0, cut)
            if space > 0:
                cut = space
    piece = stripped[:cut].rstrip("，,；;：:、。 ")
    return piece + "…", cut


def _clip_display(
    text: str, limit: int, protected_terms: Sequence[str] = ()
) -> str:
    clipped, _ = _clip_with_consumed(text, limit, protected_terms)
    return clipped


def _split_item_text(
    text: str, *, protected_terms: Sequence[str]
) -> tuple[str, str | None]:
    clean = re.sub(r"\s+", " ", text).strip()
    colon = _COLON_SPLIT_RE.search(clean)
    if colon is not None and 0 < colon.start() <= 30:
        head = clean[: colon.start()].strip()
        tail = clean[colon.end() :].strip()
        if head and tail:
            return (
                _clip_display(head, 22, protected_terms),
                _clip_display(tail, 32, protected_terms),
            )
    clause = _CLAUSE_SPLIT_RE.split(clean, maxsplit=1)[0].strip()
    if 3 <= len(clause) <= 22:
        rest = clean[len(clause) :].lstrip("，。；;！？!?：: ").strip()
        desc = _clip_display(rest, 32, protected_terms) if rest else None
        return _clip_display(clause, 22, protected_terms), desc
    name_part, consumed = _clip_with_consumed(clean, 22, protected_terms)
    rest = clean[consumed:].lstrip("，。；;！？!?：: ").strip()
    desc = _clip_display(rest, 32, protected_terms) if rest else None
    return name_part, desc


def _extract_metric(text: str) -> tuple[str, str, int, int] | None:
    match = _METRIC_RE.search(text)
    if match is None:
        return None
    numeric = match.group("num")
    unit = match.group("unit") or ""
    if unit == "％":
        unit = "%"
    return numeric, unit, match.start(), match.end()


def _trim_metric_label(label: str) -> str:
    cleaned = label.strip(" ，,、；;：:。")
    cleaned = re.sub(r"^(?:目标将|计划将|预计将|拟将|旨在)", "", cleaned).strip()
    cleaned = re.sub(r"(?:集中)?在$", "", cleaned).strip()
    cleaned = re.sub(r"(?:为|是|达到|达|约|平均)$", "", cleaned).strip()
    if len(cleaned) > 16:
        cleaned = re.sub(
            r"(?:预计|将|达到|达|提升至?|降低至?|缩短至?|增长至?|减少至?|为|约|"
            r"同比|环比)+$",
            "",
            cleaned,
        ).strip(" ，,、；;：:。")
    return cleaned


def _stat_desc_with_unit(
    desc: str | None, numeric: str | None, unit: str, protected_terms: Sequence[str]
) -> str | None:
    if not unit:
        return desc
    if desc:
        if unit in desc:
            return desc
        prefix = f"{numeric}{unit}，" if numeric else f"{unit}，"
        return _clip_display(prefix + desc, 38, protected_terms)
    return f"（{unit}）"


def _label_after_metric(clean: str, metric_end: int) -> str:
    after = clean[metric_end:].lstrip(" ，,、；;：:")
    match = re.match(
        r"([\u4e00-\u9fffA-Za-z0-9（）()]{2,10}?)"
        r"(?=仍|以|为|的|在|是|有|，|。|、|；|$)",
        after,
    )
    return match.group(1).strip() if match is not None else ""


def _make_stat_item(text: str, protected_terms: Sequence[str]) -> Item:
    clean = re.sub(r"\s+", " ", text).strip()
    target_match = _TARGET_RE.match(clean)
    if target_match is not None:
        numeric = target_match.group("target")
        unit = target_match.group("tunit")
        if unit == "％":
            unit = "%"
        prefix = _trim_metric_label(target_match.group("prefix"))
        if len(prefix) > 16:
            head_clause = re.split(r"[，,]", prefix, maxsplit=1)[0].strip()
            if 2 <= len(head_clause) <= 16:
                prefix = head_clause
        name = (
            _clip_display(prefix, 16, protected_terms)
            if prefix
            else _clip_display(target_match.group("verb"), 16, protected_terms)
        )
        desc = _stat_desc_with_unit(
            _clip_display(clean, 38, protected_terms),
            numeric,
            unit,
            protected_terms,
        )
        return Item(name=name, desc=desc, value=numeric)
    metric = _extract_metric(clean)
    numeric = metric[0] if metric is not None else None
    unit = metric[1] if metric is not None else ""
    range_match = _METRIC_RANGE_RE.search(clean)
    if range_match is not None and metric is not None:
        prefix = _trim_metric_label(clean[: range_match.start()])
        name = _clip_display(
            prefix or _clip_display(clean, 18, protected_terms),
            16,
            protected_terms,
        )
        desc = _stat_desc_with_unit(
            _clip_display(clean, 38, protected_terms),
            numeric,
            unit,
            protected_terms,
        )
        return Item(name=name, desc=desc, value=numeric)
    colon = _COLON_SPLIT_RE.search(clean)
    if (
        colon is not None
        and 0 < colon.start() <= 30
        and clean[colon.end() :].strip()
    ):
        head = clean[: colon.start()].strip()
        tail = clean[colon.end() :].strip()
        name = _clip_display(head, 16, protected_terms)
        desc = _stat_desc_with_unit(
            _clip_display(tail, 38, protected_terms),
            numeric,
            unit,
            protected_terms,
        )
        return Item(name=name, desc=desc, value=numeric)
    if metric is not None and numeric is not None:
        left = clean[: metric[2]].rstrip()
        right = clean[metric[3] :].lstrip()
        if left and right and ord(left[-1]) >= 0x2E80 and ord(right[0]) >= 0x2E80:
            without = left + right
        else:
            without = left + " " + right
        without = re.sub(r"\s+", " ", without).strip(" ，,、；;：:。")
        without = re.sub(r"^\d{4}\s*年\s*", "", without).strip()
        label = _trim_metric_label(without)
        if len(label) > 16:
            label = _label_after_metric(clean, metric[3]) or label
        if 2 <= len(label) <= 16:
            return Item(
                name=_clip_display(label, 16, protected_terms),
                desc=_stat_desc_with_unit(None, numeric, unit, protected_terms),
                value=numeric,
            )
        if len(label) < 2:
            return Item(
                name=_clip_display(clean, 16, protected_terms),
                desc=None,
                value=None,
            )
    name, desc = _split_item_text(clean, protected_terms=protected_terms)
    desc = _stat_desc_with_unit(desc, numeric, unit, protected_terms)
    if numeric is None and len(name) > 14:
        name = _clip_display(name, 14, protected_terms)
    return Item(name=name, desc=desc, value=numeric)


def _build_stat_items(
    candidates: Sequence[str], protected_terms: Sequence[str]
) -> list[Item]:
    expanded: list[str] = []
    for candidate in candidates:
        colon = _COLON_SPLIT_RE.search(candidate)
        if (
            colon is not None
            and 0 < colon.start() <= 30
            and candidate[colon.end() :].strip()
        ):
            if candidate not in expanded:
                expanded.append(candidate)
            continue
        clauses = [
            part.strip()
            for part in re.split(r"[，、；;]", candidate)
            if part.strip()
        ]
        metric_clauses = [part for part in clauses if _METRIC_RE.search(part)]
        if len(metric_clauses) >= 2:
            for part in metric_clauses:
                if part not in expanded:
                    expanded.append(part)
        elif candidate not in expanded:
            expanded.append(candidate)
    metric_items = [part for part in expanded if _METRIC_RE.search(part)]
    selected = (
        metric_items[: _STAT_CAPACITY]
        if len(metric_items) >= 2
        else expanded[: _STAT_CAPACITY]
    )
    return [_make_stat_item(part, protected_terms) for part in selected]


def _make_item(text: str, skeleton: str, protected_terms: Sequence[str]) -> Item:
    if skeleton == "stat":
        return _make_stat_item(text, protected_terms)
    name, desc = _split_item_text(text, protected_terms=protected_terms)
    return Item(name=name, desc=desc, value=None)


def _table_rows_for_refs(
    document: DocumentContent, refs: Sequence[str]
) -> list[list[str]] | None:
    canonical: dict[str, list[list[str]]] = {}
    raw: dict[str, list[list[list[str]]]] = {}
    for s_idx, section in enumerate(document.sections, start=1):
        for t_idx, table in enumerate(section.tables, start=1):
            rows = [list(row) for row in table.rows]
            key = f"table#{s_idx}.{t_idx}@{table.locator}"
            canonical[key] = rows
            raw.setdefault(table.locator, []).append(rows)
    for ref in refs:
        if ref in canonical:
            return canonical[ref]
        if "#" in ref:
            continue
        matches = raw.get(ref, [])
        if len(matches) == 1:
            return matches[0]
    return None


def _content_note(
    plan: DeckPagePlan,
    cards: Sequence[ClaimCard],
    deck_title: str,
    *,
    shown: int,
    total_candidates: int,
    extra: str | None = None,
) -> str:
    lines = [
        f"content 页（Deck《{deck_title}》冻结口径）",
        f"主题：{plan.topic}",
        f"主张：{plan.claim}",
    ]
    if plan.principles:
        lines.append("图面原则：" + "；".join(plan.principles))
    if plan.source_refs:
        lines.append("来源引用：" + "；".join(plan.source_refs))
    if plan.note.strip():
        lines.append("说明：" + plan.note.strip())
    if total_candidates > shown:
        lines.append(
            f"图面要点为来源摘要：展示 {shown}/{total_candidates} 条，"
            "其余与完整证据见下方"
        )
    if extra:
        lines.append(extra)
    for idx, card in enumerate(cards, start=1):
        lines.append(f"[{idx}] {card.claim}")
        lines.append("支持：" + card.support)
        lines.append("证据：" + "；".join(card.evidence))
        if card.gap:
            lines.append("缺口：" + card.gap)
    return "\n".join(lines)


def _design_content_page(
    plan: DeckPagePlan,
    cards: Sequence[ClaimCard],
    document: DocumentContent,
    *,
    deck_title: str,
    page_no: int,
    protected_terms: Sequence[str],
) -> Page:
    skeleton = plan.skeleton or "track"
    if skeleton not in {"table", "track", "stat", "topology"}:
        raise ValueError(
            f"第{page_no}页（{plan.topic}）冻结骨架 {skeleton!r} 需要图片/图表等"
            "专用数据，文档素材生成通路无法凭空填充，拒绝静默降级"
        )
    if skeleton == "table":
        rows = _table_rows_for_refs(document, plan.source_refs)
        if rows is None:
            raise ValueError(
                f"第{page_no}页（{plan.topic}）冻结为 table 骨架，"
                "但来源引用中没有可用表格数据，拒绝静默降级"
            )
        return Page(
            role="content",
            skeleton="table",
            title=plan.topic,
            claim=plan.claim,
            table=rows,
            note=_content_note(
                plan,
                cards,
                deck_title,
                shown=0,
                total_candidates=0,
                extra="表格数据原样取自来源引用，未改写",
            ),
        )
    candidates = _candidates_from_cards(cards, plan.topic)
    if not candidates:
        candidates = [plan.claim]
    capacity = (
        _TRACK_CAPACITY
        if skeleton == "track"
        else _TOPOLOGY_CAPACITY
        if skeleton == "topology"
        else _TRACK_CAPACITY
    )
    if skeleton == "stat":
        items = _build_stat_items(candidates, protected_terms)
        shown = len(items)
    else:
        chosen = candidates[:capacity]
        items = [_make_item(text, skeleton, protected_terms) for text in chosen]
        shown = len(chosen)
    return Page(
        role="content",
        skeleton=plan.skeleton,
        title=plan.topic,
        claim=plan.claim,
        subtitle=plan.principles[0] if plan.principles else None,
        items=items,
        note=_content_note(
            plan,
            cards,
            deck_title,
            shown=shown,
            total_candidates=len(candidates),
        ),
    )


def _design_summary_page(
    plan: DeckPagePlan,
    content_pages: Sequence[Page],
    content_plans: Sequence[DeckPagePlan],
    *,
    deck_title: str,
    brief: DeckBrief,
    protected_terms: Sequence[str],
) -> Page:
    items: list[Item] = []
    include_desc = len(content_pages) <= 5
    for idx, page in enumerate(content_pages):
        topic = (
            content_plans[idx].topic
            if idx < len(content_plans) and content_plans[idx].topic.strip()
            else page.title
        )
        name = _clip_display(topic, 24, protected_terms)
        desc: str | None = None
        if include_desc:
            claim = page.claim or ""
            first = re.split(r"[。；;！？!?]", claim, maxsplit=1)[0].strip()
            if first:
                desc = _clip_display(first, 36, protected_terms)
        items.append(Item(name=name, desc=desc))
    if not items:
        items = [
            Item(
                name=_clip_display(plan.topic or "总结", 24, protected_terms),
                desc=_clip_display(plan.claim, 36, protected_terms),
            )
        ]
    lines = [
        f"summary 页（Deck《{deck_title}》冻结口径）",
        f"主题：{plan.topic}",
        f"主张：{plan.claim}",
    ]
    if plan.source_refs:
        lines.append("来源引用：" + "；".join(plan.source_refs))
    if plan.note.strip():
        lines.append("说明：" + plan.note.strip())
    if brief.thesis.strip():
        lines.append("论点链主线：" + brief.thesis.strip())
    return Page(
        role="summary",
        title=_clip_display(plan.topic or "总结", 20, protected_terms),
        items=items,
        note="\n".join(lines),
    )


def build_deck_from_report(
    report: ResearchReport,
    document: DocumentContent,
    *,
    protected_terms: Sequence[str] = (),
) -> Deck:
    """按冻结 DeckBrief + ResearchReport 生成可渲染 Deck（纯语义，无坐标）。"""
    problems = report.validate()
    if problems:
        raise ValueError("研究产物校验失败：" + "；".join(problems))
    brief = report.brief
    if brief is None:
        raise ValueError("研究产物缺少冻结大纲 brief，无法出片")
    if brief.source_sha256 and brief.source_sha256 != document.sha256:
        raise ValueError("brief.source_sha256 与文档 sha256 不一致，禁止跨素材出片")
    page_by_claim: dict[str, int | None] = {
        entry.claim: entry.page for entry in report.provenance.entries
    }
    cards_by_page: dict[int, list[ClaimCard]] = {}
    for card in report.cards:
        page_no = page_by_claim.get(card.claim)
        if page_no is None:
            raise ValueError(f"主张卡未映射到页码：{card.claim!r}")
        cards_by_page.setdefault(page_no, []).append(card)

    pages: list[Page] = []
    content_pages: list[Page] = []
    content_plans: list[DeckPagePlan] = []
    for page_no, plan in enumerate(brief.pages, start=1):
        if plan.page_role == "content":
            cards = cards_by_page.get(page_no, [])
            if not cards:
                raise ValueError(f"第{page_no}页 content 缺少主张卡，无法出片")
            page = _design_content_page(
                plan,
                cards,
                document,
                deck_title=brief.title,
                page_no=page_no,
                protected_terms=protected_terms,
            )
            content_pages.append(page)
            content_plans.append(plan)
            pages.append(page)
        elif plan.page_role == "summary":
            pages.append(
                _design_summary_page(
                    plan,
                    content_pages,
                    content_plans,
                    deck_title=brief.title,
                    brief=brief,
                    protected_terms=protected_terms,
                )
            )
        else:
            pages.append(design_page(plan, None, deck_title=brief.title))

    deck = Deck(title=brief.title, pages=pages)
    deck_problems = deck.validate()
    if deck_problems:
        raise ValueError("生成的 Deck 未通过校验：" + "；".join(deck_problems))
    return deck
