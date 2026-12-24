"""Refine 交付级质量验证（RF-022）。

对 transform 产出的 PPTX 依次执行：

1. 静态门 ``run_gates``（字体/字号/越界/对比度/溢出/重叠）；
2. OOXML 包结构校验 ``validate_pptx_package``；
3. 真实渲染（soffice → PDF → pdftoppm → PNG）后按页 role 跑视觉门
   ``run_visual_gates``。

渲染工具缺失时显式标记 ``render=unavailable`` 与 ``visual.status=unavailable``，
不冒充通过；静态/OOXML 通过时该情况不阻断，但报告标注“待渲染验证”。
渲染失败（工具存在但转换/出图失败）或视觉门未通过均记为硬门失败。
渲染环境为 LibreOffice + poppler，排版不等同 Microsoft PowerPoint，如实记录。
"""

from __future__ import annotations

import shutil
import tempfile
from collections.abc import Sequence
from pathlib import Path
from typing import Any

from pptx import Presentation

from pptforge.engine.preview import PreviewUnavailableError, preview_pptx
from pptforge.gates.checks import run_gates
from pptforge.gates.ooxml import validate_pptx_package
from pptforge.gates.visual import run_visual_gates

QUALITY_SCHEMA_VERSION = 1
DEFAULT_DPI = 110
_RENDER_TOOLS = ("soffice", "pdftoppm")


def _missing_render_tools() -> list[str]:
    """返回缺失的渲染工具名；空列表表示 soffice/pdftoppm 均可用。"""
    return [tool for tool in _RENDER_TOOLS if shutil.which(tool) is None]


def verify_delivery_quality(
    pptx_path: str | Path,
    *,
    roles: Sequence[str] | None = None,
    dpi: int = DEFAULT_DPI,
) -> dict[str, Any]:
    """对重建后的 PPTX 跑静态/OOXML/渲染视觉门，返回可 JSON 序列化的质量段。"""
    path = Path(pptx_path)
    prs = Presentation(str(path))
    slide_count = len(prs.slides)
    if roles is None:
        effective_roles = ["content"] * slide_count
    else:
        effective_roles = [str(role) for role in roles]
        if len(effective_roles) != slide_count:
            raise ValueError(
                f"角色数量（{len(effective_roles)}）与幻灯片数（{slide_count}）不一致"
            )

    blocking: list[str] = []
    notes: list[str] = []

    static_report = run_gates(prs)
    static_status = "passed" if static_report.ok else "failed"
    if not static_report.ok:
        blocking.append("静态门未通过：" + "；".join(static_report.issues))

    ooxml_report = validate_pptx_package(path)
    ooxml_status = "passed" if ooxml_report.ok else "failed"
    if not ooxml_report.ok:
        blocking.append("OOXML 包校验未通过：" + "；".join(ooxml_report.issues))

    visual: dict[str, Any] = {
        "status": "unavailable",
        "issues": [],
        "roles": list(effective_roles),
        "pages": [],
    }
    render_detail = ""
    missing = _missing_render_tools()
    if missing:
        render_status = "unavailable"
        render_detail = (
            "未找到 " + "/".join(missing) + "，跳过真实渲染与视觉门（待渲染验证）"
        )
        visual["reason"] = render_detail
        notes.append(render_detail)
    else:
        with tempfile.TemporaryDirectory(prefix="pptforge-refine-quality-") as tmp:
            try:
                pngs = preview_pptx(path, tmp, dpi=dpi)
            except PreviewUnavailableError as exc:
                render_status = "failed"
                render_detail = f"渲染失败：{exc}"
                visual["reason"] = render_detail
                blocking.append(render_detail)
            except Exception as exc:
                render_status = "failed"
                render_detail = f"渲染失败：{exc}"
                visual["reason"] = render_detail
                blocking.append(render_detail)
            else:
                if len(pngs) != slide_count:
                    render_status = "failed"
                    render_detail = (
                        f"渲染页数 {len(pngs)} 与输出页数 {slide_count} 不一致"
                    )
                    visual["reason"] = render_detail
                    blocking.append(render_detail)
                else:
                    render_status = "passed"
                    render_detail = (
                        f"LibreOffice→PDF→PNG 渲染 {slide_count} 页（{dpi}dpi）；"
                        "本地排版不等同 Microsoft PowerPoint"
                    )
                    notes.append(
                        "真实渲染由 LibreOffice→PDF→PNG 完成，环境排版不等同 "
                        "Microsoft PowerPoint；逐页回看仍需人工确认"
                    )
                    try:
                        visual_report = run_visual_gates(
                            pngs, roles=effective_roles
                        )
                    except Exception as exc:
                        visual["status"] = "failed"
                        message = f"视觉门执行失败：{exc}"
                        visual["issues"] = [message]
                        visual["reason"] = message
                        blocking.append("视觉门未通过：" + message)
                    else:
                        pages = [
                            {
                                "page": page.page,
                                "role": (
                                    effective_roles[page.page - 1]
                                    if 0 < page.page <= len(effective_roles)
                                    else "content"
                                ),
                                "ink_ratio": round(page.ink_ratio, 4),
                                "max_empty_ratio": round(page.max_empty_ratio, 4),
                                "issues": list(page.issues),
                            }
                            for page in visual_report.pages
                        ]
                        visual["pages"] = pages
                        visual["issues"] = list(visual_report.issues)
                        if visual_report.ok:
                            visual["status"] = "passed"
                        else:
                            visual["status"] = "failed"
                            blocking.append(
                                "视觉门未通过：" + "；".join(visual_report.issues)
                            )

    return {
        "schema_version": QUALITY_SCHEMA_VERSION,
        "ok": not blocking,
        "static": {
            "status": static_status,
            "issues": list(static_report.issues),
        },
        "ooxml": {
            "status": ooxml_status,
            "issues": list(ooxml_report.issues),
        },
        "render": render_status,
        "render_detail": render_detail,
        "visual": visual,
        "blocking": blocking,
        "notes": notes,
        "dpi": dpi,
    }
