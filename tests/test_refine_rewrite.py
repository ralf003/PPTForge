"""RF-009 regression: structured rewrite mode with Replay backend, protection and retries."""

from __future__ import annotations

import json
from pathlib import Path

import pytest
from pptx import Presentation
from pptx.util import Inches, Pt

from pptforge.refine.extract import extract_deck
from pptforge.refine.rewrite import (
    REWRITE_SCHEMA_VERSION,
    RewriteReport,
    collect_rewrite_units,
    rewrite_ir,
)
from pptforge.roles.llm import ReplayBackend

ORIGINAL_0 = "  我们实现了很好的效果，增长 12.5%，引用：“原样引用”，并服务 AI  Agent 平台。"
ORIGINAL_1 = "第二点内容"
REWRITTEN_0 = "效果显著：增长 12.5%，引用：“原样引用”，服务 AI  Agent。"
REWRITTEN_1 = "精简后的第二点"


def _source(tmp_path: Path) -> Path:
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    box = slide.shapes.add_textbox(Inches(1), Inches(1), Inches(9), Inches(1.6))
    frame = box.text_frame
    for idx, text in enumerate((ORIGINAL_0, ORIGINAL_1)):
        para = frame.paragraphs[0] if idx == 0 else frame.add_paragraph()
        run = para.add_run()
        run.text = text
        run.font.name = "Microsoft YaHei"
        run.font.size = Pt(20)
    out = tmp_path / "rewrite_src.pptx"
    prs.save(str(out))
    return out


class _SeqBackend:
    def __init__(self, outputs: list[object]) -> None:
        self._outputs = list(outputs)
        self.calls = 0

    def complete(self, prompt: str) -> str:
        item = self._outputs[min(self.calls, len(self._outputs) - 1)]
        self.calls += 1
        if isinstance(item, Exception):
            raise item
        return str(item)


def _items_response(mapping: dict[str, str]) -> str:
    return json.dumps(
        {"items": [{"id": key, "text": value} for key, value in mapping.items()]},
        ensure_ascii=False,
    )


def _units_mapping(ir, after0: str, after1: str) -> dict[str, str]:
    units = collect_rewrite_units(ir)
    assert [unit.unit_id for unit in units] == [
        "P1/p1:s1/paragraph[0]",
        "P1/p1:s1/paragraph[1]",
    ]
    return {units[0].unit_id: after0, units[1].unit_id: after1}


def test_collect_units_and_valid_replay_requires_confirmation(tmp_path: Path) -> None:
    ir = extract_deck(_source(tmp_path))
    snapshot = ir.to_json()
    units = collect_rewrite_units(ir)
    assert [unit.text for unit in units] == [ORIGINAL_0, ORIGINAL_1]
    assert units[0].page == 1
    assert units[0].element_id == "p1:s1"
    assert units[0].target == "paragraph[0]"

    response = _items_response(_units_mapping(ir, REWRITTEN_0, REWRITTEN_1))
    report = rewrite_ir(
        ir,
        backend=ReplayBackend(default=response),
        protected_terms=("AI  Agent",),
    )
    assert isinstance(report, RewriteReport)
    assert report.schema_version == REWRITE_SCHEMA_VERSION
    assert report.status == "needs_confirmation"
    assert report.confirmed is False
    assert report.attempts == 1
    assert report.backend == "ReplayBackend"
    assert report.fallback is None
    assert report.errors == []
    assert ir.to_json() == snapshot
    assert report.source_sha256 == ir.source_sha256
    assert len(report.changes) == 2
    first = report.changes[0]
    assert first.unit_id == "P1/p1:s1/paragraph[0]"
    assert first.page == 1 and first.element_id == "p1:s1"
    assert first.before == ORIGINAL_0
    assert first.after == REWRITTEN_0
    assert "12.5%" in first.protected_tokens
    assert "“原样引用”" in first.protected_tokens
    assert "AI  Agent" in first.protected_tokens
    assert report.changes[1].before == ORIGINAL_1
    assert report.changes[1].after == REWRITTEN_1

    again = rewrite_ir(
        ir,
        backend=ReplayBackend(default=response),
        protected_terms=("AI  Agent",),
    )
    assert again.to_json() == report.to_json()

    confirmed = rewrite_ir(
        ir,
        backend=ReplayBackend(default=response),
        protected_terms=("AI  Agent",),
        confirm=True,
    )
    assert confirmed.confirmed is True
    assert confirmed.status == "confirmed"
    assert [(c.before, c.after) for c in confirmed.changes] == [
        (c.before, c.after) for c in report.changes
    ]


def test_identical_rewrites_produce_no_changes(tmp_path: Path) -> None:
    ir = extract_deck(_source(tmp_path))
    response = _items_response(_units_mapping(ir, ORIGINAL_0, ORIGINAL_1))
    report = rewrite_ir(
        ir,
        backend=ReplayBackend(default=response),
        protected_terms=("AI  Agent",),
    )
    assert report.status == "no_changes"
    assert report.changes == []
    assert report.attempts == 1


def test_invalid_json_retries_then_fails_closed(tmp_path: Path) -> None:
    ir = extract_deck(_source(tmp_path))
    backend = _SeqBackend(["not json", "still not json"])
    report = rewrite_ir(ir, backend=backend, max_attempts=2)
    assert backend.calls == 2
    assert report.status == "failed"
    assert report.fallback == "verbatim"
    assert report.attempts == 2
    assert report.changes == []
    assert len(report.errors) == 2
    assert all("输出非法" in error for error in report.errors)


@pytest.mark.parametrize(
    "bad_after",
    [
        REWRITTEN_0.replace("12.5%", "15%"),
        REWRITTEN_0.replace("“原样引用”", "“改过的引用”"),
        REWRITTEN_0.replace("AI  Agent", "AI Agent"),
    ],
)
def test_protected_token_mutations_fail_closed(tmp_path: Path, bad_after: str) -> None:
    ir = extract_deck(_source(tmp_path))
    bad = _items_response(_units_mapping(ir, bad_after, REWRITTEN_1))
    backend = _SeqBackend([bad, bad])
    report = rewrite_ir(
        ir,
        backend=backend,
        max_attempts=2,
        protected_terms=("AI  Agent",),
    )
    assert report.status == "failed"
    assert report.fallback == "verbatim"
    assert report.changes == []
    assert any("受保护字段" in error for error in report.errors)


def test_protected_violation_then_valid_retry_succeeds(tmp_path: Path) -> None:
    ir = extract_deck(_source(tmp_path))
    bad_after = REWRITTEN_0.replace("12.5%", "15%")
    bad = _items_response(_units_mapping(ir, bad_after, REWRITTEN_1))
    good = _items_response(_units_mapping(ir, REWRITTEN_0, REWRITTEN_1))
    backend = _SeqBackend([bad, good])
    report = rewrite_ir(
        ir,
        backend=backend,
        max_attempts=2,
        protected_terms=("AI  Agent",),
    )
    assert backend.calls == 2
    assert report.status == "needs_confirmation"
    assert report.attempts == 2
    assert len(report.errors) == 1
    assert report.errors[0].startswith("attempt 1:")
    assert report.changes[0].after == REWRITTEN_0
    assert report.fallback is None


@pytest.mark.parametrize(
    "mutate",
    [
        lambda mapping, ids: mapping.pop(ids[1]),
        lambda mapping, ids: mapping.__setitem__("P9/unknown/paragraph[0]", "x"),
        lambda mapping, ids: mapping.clear(),
        lambda mapping, ids: mapping.__setitem__(ids[0], "   "),
    ],
)
def test_missing_unknown_duplicate_or_empty_items_fail(tmp_path: Path, mutate) -> None:
    ir = extract_deck(_source(tmp_path))
    ids = list(_units_mapping(ir, REWRITTEN_0, REWRITTEN_1))
    mapping = _units_mapping(ir, REWRITTEN_0, REWRITTEN_1)
    mutate(mapping, ids)
    backend = _SeqBackend([_items_response(mapping)] * 2)
    report = rewrite_ir(ir, backend=backend, max_attempts=2)
    assert report.status == "failed"
    assert report.fallback == "verbatim"
    assert report.changes == []


def test_duplicate_id_items_fail(tmp_path: Path) -> None:
    ir = extract_deck(_source(tmp_path))
    mapping = _units_mapping(ir, REWRITTEN_0, REWRITTEN_1)
    items = [{"id": key, "text": value} for key, value in mapping.items()]
    items.append(items[0])
    raw = json.dumps({"items": items}, ensure_ascii=False)
    backend = _SeqBackend([raw, raw])
    report = rewrite_ir(ir, backend=backend, max_attempts=2)
    assert report.status == "failed"
    assert report.fallback == "verbatim"
    assert any("重复 id" in error for error in report.errors)


def test_backend_exceptions_retry_then_blocked_external(tmp_path: Path) -> None:
    ir = extract_deck(_source(tmp_path))
    backend = _SeqBackend([RuntimeError("network down"), RuntimeError("timeout")])
    report = rewrite_ir(ir, backend=backend, max_attempts=2)
    assert backend.calls == 2
    assert report.status == "blocked_external"
    assert report.fallback == "verbatim"
    assert report.attempts == 2
    assert report.changes == []
    assert len(report.errors) == 2
    assert all("后端调用失败" in error for error in report.errors)


def test_no_backend_configured_is_blocked_external(
    tmp_path: Path, monkeypatch
) -> None:
    monkeypatch.delenv("PPTFORGE_LLM_BASE_URL", raising=False)
    monkeypatch.delenv("PPTFORGE_LLM_MODEL", raising=False)
    monkeypatch.delenv("PPTFORGE_LLM_API_KEY", raising=False)
    ir = extract_deck(_source(tmp_path))
    report = rewrite_ir(ir)
    assert report.status == "blocked_external"
    assert report.fallback == "verbatim"
    assert report.changes == []
    assert report.attempts == 0
    assert report.errors and "LLM 后端不可用" in report.errors[0]


def test_no_text_units_reports_no_changes(tmp_path: Path) -> None:
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    table = slide.shapes.add_table(
        2, 2, Inches(1), Inches(1), Inches(5), Inches(1.4)
    ).table
    table.cell(0, 0).text = "指标"
    table.cell(0, 1).text = "值"
    table.cell(1, 0).text = "成功率"
    table.cell(1, 1).text = "68%"
    src = tmp_path / "table_only.pptx"
    prs.save(str(src))
    ir = extract_deck(src)
    assert collect_rewrite_units(ir) == []
    report = rewrite_ir(ir, backend=ReplayBackend())
    assert report.status == "no_changes"
    assert report.changes == []
    assert report.attempts == 0


def test_invalid_max_attempts_and_report_json(tmp_path: Path) -> None:
    ir = extract_deck(_source(tmp_path))
    with pytest.raises(ValueError, match="max_attempts"):
        rewrite_ir(ir, backend=ReplayBackend(), max_attempts=0)
    response = _items_response(_units_mapping(ir, REWRITTEN_0, REWRITTEN_1))
    report = rewrite_ir(ir, backend=ReplayBackend(default=response))
    payload = json.loads(report.to_json())
    assert payload["schema_version"] == REWRITE_SCHEMA_VERSION
    assert payload["status"] == "needs_confirmation"
    assert set(payload) >= {
        "source_path",
        "source_sha256",
        "mode",
        "backend",
        "confirmed",
        "status",
        "attempts",
        "fallback",
        "errors",
        "changes",
    }
    assert payload["changes"][0]["unit_id"] == "P1/p1:s1/paragraph[0]"
