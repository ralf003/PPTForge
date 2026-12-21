"""可执行交付验证：静态/OOXML 预检 + 真实渲染预览 + 视觉门 + 可选 SDK 校验。

分阶段产出结果，任何阶段不通过都不能宣称交付通过；外部依赖缺失时明确报错，
不把“未检查”当作通过。
"""

from __future__ import annotations

from dataclasses import dataclass, field
from pathlib import Path

from pptforge.engine.bridge import render_deck_with_report
from pptforge.engine.preview import preview_pptx
from pptforge.gates.checks import GateReport
from pptforge.gates.ooxml_schema import (
    SchemaValidationError,
    SchemaValidatorUnavailable,
    validate_pptx_schema,
    validator_available,
)
from pptforge.gates.visual import PageVisual, VisualReport, run_visual_gates
from pptforge.models import Deck
from pptforge.theme import Theme


@dataclass
class VerifyResult:
    pptx: Path
    gate_report: GateReport
    pngs: list[Path]
    visual_report: VisualReport
    schema_status: str = "not_checked"  # not_checked|unavailable|passed|failed|error
    schema_report: GateReport | None = None
    notes: list[str] = field(default_factory=list)

    @property
    def ok(self) -> bool:
        return (
            self.gate_report.ok
            and self.visual_report.ok
            and self.schema_status not in ("failed", "error")
        )

    def summary(self, dpi: int | None = None) -> dict[str, object]:
        def _page(p: PageVisual) -> dict[str, object]:
            return {
                "page": p.page,
                "ink_ratio": round(p.ink_ratio, 4),
                "max_empty_ratio": round(p.max_empty_ratio, 4),
                "issues": list(p.issues),
            }

        payload: dict[str, object] = {
            "pptx": str(self.pptx.resolve()),
            "ok": self.ok,
            "static_issues": list(self.gate_report.issues),
            "visual_issues": list(self.visual_report.issues),
            "pages": [_page(p) for p in self.visual_report.pages],
            "schema_status": self.schema_status,
            "schema_issues": list(self.schema_report.issues) if self.schema_report else [],
            "notes": list(self.notes),
        }
        if dpi is not None:
            payload["dpi"] = dpi
        return payload


def verify_deck(
    deck: Deck,
    output: str | Path,
    *,
    theme: Theme | None = None,
    preview_dir: str | Path | None = None,
    dpi: int = 110,
    run_schema: bool = False,
    require_schema: bool = False,
    schema_validator: str | list[str] | None = None,
    timeout: int = 120,
) -> VerifyResult:
    """完整交付验证链路；缺少渲染环境时由 preview_pptx 明确抛错。

    schema 校验默认不强制（可用 ``run_schema`` 开启，找到校验器才跑）；
    ``require_schema=True`` 时校验器不可用直接抛 ``SchemaValidatorUnavailable``。
    """
    out, gate_report = render_deck_with_report(deck, output, theme)
    pngs = preview_pptx(out, preview_dir, dpi=dpi)
    roles = [page.role for page in deck.pages]
    visual_report = run_visual_gates(pngs, roles=roles)

    schema_status = "not_checked"
    schema_report: GateReport | None = None
    notes: list[str] = []
    if run_schema or require_schema:
        available = validator_available(schema_validator)
        if not available:
            schema_status = "unavailable"
            msg = (
                "未找到 Open XML SDK 校验器（ooxml-validate / PPTFORGE_OOXML_VALIDATOR），"
                "schema 校验未执行"
            )
            if require_schema:
                raise SchemaValidatorUnavailable(msg)
            notes.append(msg)
        else:
            try:
                schema_report = validate_pptx_schema(
                    out, validator=schema_validator, timeout=timeout
                )
                schema_status = "passed" if schema_report.ok else "failed"
            except SchemaValidatorUnavailable:
                schema_status = "unavailable"
                raise
            except SchemaValidationError as exc:
                schema_status = "error"
                schema_report = GateReport(issues=[str(exc)])

    return VerifyResult(
        pptx=out,
        gate_report=gate_report,
        pngs=pngs,
        visual_report=visual_report,
        schema_status=schema_status,
        schema_report=schema_report,
        notes=notes,
    )
