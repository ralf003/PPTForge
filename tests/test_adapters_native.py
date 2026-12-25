"""SlideForge native adapter regression tests (no external network, no skips)."""

from __future__ import annotations

import ast
import hashlib
import json
import math
import shutil
import socket
import zipfile
from pathlib import Path
from xml.etree import ElementTree as ET

import pytest
from PIL import Image
from pptx import Presentation
from pptx.oxml.ns import qn
from pptx.util import Inches

from pptforge.adapters import (
    ADAPTER_NAME,
    ADAPTER_VERSION,
    ENGINE_VERSION,
    Adapter,
    AdapterInput,
    AdapterInputError,
    AdapterOutputError,
    AdapterQualityError,
    DesignInputKind,
    EditableMap,
    NativeChart,
    NativeChartSeries,
    NativeDeckBlueprint,
    NativeEditability,
    NativeGradientStop,
    NativeImage,
    NativeLine,
    NativePageBlueprint,
    NativeRect,
    NativeShape,
    NativeTable,
    NativeTextBlock,
    SlideForgeNativeAdapter,
    _vendor,
    build_from_blueprint,
    slideforge_native,
)
from pptforge.adapters._vendor.slideforge import (
    LICENSE_SPDX,
    SOURCE_COMMIT,
    SOURCE_URL,
    pptx_kit,
)
from pptforge.engine.preview import PreviewUnavailableError, preview_pptx
from pptforge.gates.checks import run_gates
from pptforge.gates.ooxml import validate_pptx_package
from pptforge.gates.visual import run_visual_gates

A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"
P_NS = "http://schemas.openxmlformats.org/presentationml/2006/main"
NS = {"a": A_NS, "p": P_NS}
VENDOR_DIR = Path(_vendor.__file__).resolve().parent / "slideforge"


def _make_asset(path: Path, size: tuple[int, int] = (320, 240)) -> Path:
    path.parent.mkdir(parents=True, exist_ok=True)
    image = Image.new("RGB", size, (31, 111, 235))
    if size[0] >= 4 and size[1] >= 4:
        for x in range(size[0] // 3):
            for y in range(size[1] // 3):
                image.putpixel((x, y), (13, 148, 136))
        for x in range(size[0] - size[0] // 4, size[0]):
            for y in range(size[1] // 4, size[1] // 2):
                image.putpixel((x, y), (245, 158, 11))
    image.save(path)
    return path


def _rich_blueprint(asset: Path) -> NativeDeckBlueprint:
    page = NativePageBlueprint(
        title="AI 原生运营底座",
        subtitle="统一编排 · 数据闭环 · 可观测治理",
        background="#F4F6FA",
        shapes=[
            NativeShape(
                rect=NativeRect(0.05, 0.32, 0.42, 0.52),
                kind="rounded_rect",
                fill="#0B1F3A",
                radius=0.04,
            ),
            NativeShape(
                rect=NativeRect(0.53, 0.32, 0.42, 0.15),
                kind="rounded_rect",
                fill="#DCE6F5",
                line_color="#1F6FEB",
                line_width_pt=0.75,
                radius=0.05,
            ),
            NativeShape(
                rect=NativeRect(0.53, 0.495, 0.42, 0.15),
                kind="rounded_rect",
                fill="#DCE6F5",
                line_color="#1F6FEB",
                line_width_pt=0.75,
                radius=0.05,
            ),
            NativeShape(
                rect=NativeRect(0.53, 0.67, 0.42, 0.17),
                kind="rounded_rect",
                fill="#DCE6F5",
                line_color="#1F6FEB",
                line_width_pt=0.75,
                radius=0.05,
            ),
            NativeShape(
                rect=NativeRect(0.05, 0.86, 0.90, 0.09),
                kind="rounded_rect",
                fill="#0B1F3A",
                radius=0.05,
            ),
            NativeShape(
                rect=NativeRect(0.08, 0.345, 0.18, 0.055),
                kind="pill",
                fill="#132C4F",
                text="架构总览",
                text_color="#FFFFFF",
                font_size_pt=14.0,
                bold=True,
                source_ref="panel.pill",
            ),
            NativeShape(
                rect=NativeRect(0.06, 0.63, 0.025, 0.17),
                kind="rect",
                fill=None,
                gradient=[
                    NativeGradientStop(position=0.0, color="#0D9488"),
                    NativeGradientStop(position=1.0, color="#2563EB"),
                ],
                gradient_angle_deg=90.0,
                source_ref="panel.accent",
            ),
            NativeShape(
                rect=NativeRect(0.28, 0.35, 0.04, 0.04),
                kind="rect",
                fill="#22D3EE",
                fill_alpha=60.0,
                source_ref="panel.alpha-dot",
            ),
            NativeShape(
                rect=NativeRect(0.41, 0.35, 0.05, 0.05),
                kind="circle",
                fill="#1F6FEB",
                source_ref="panel.circle",
            ),
        ],
        lines=[
            NativeLine(
                x1=0.50,
                y1=0.34,
                x2=0.50,
                y2=0.83,
                color="#4B5563",
                width_pt=1.0,
                source_ref="divider",
            )
        ],
        images=[
            NativeImage(
                path=str(asset),
                rect=NativeRect(0.31, 0.51, 0.14, 0.17),
                fit="contain",
                alt="演示图片",
                source_ref="rich-image",
            )
        ],
        text_blocks=[
            NativeTextBlock(
                text="统一 Agent 编排层",
                rect=NativeRect(0.08, 0.415, 0.38, 0.075),
                font_size_pt=24.0,
                color="#FFFFFF",
                bold=True,
                source_ref="panel.heading",
            ),
            NativeTextBlock(
                text="任务规划 · 协同编排\n工具网关 · 评测闭环",
                rect=NativeRect(0.08, 0.51, 0.21, 0.19),
                font_size_pt=16.0,
                color="#DCE6F5",
            ),
            NativeTextBlock(
                text="数据闭环：语义资产 · 向量检索",
                rect=NativeRect(0.55, 0.34, 0.38, 0.10),
                font_size_pt=18.0,
                color="#0B1F3A",
                bold=True,
            ),
            NativeTextBlock(
                text="可观测：评测反馈 · 质量门兜底",
                rect=NativeRect(0.55, 0.515, 0.38, 0.10),
                font_size_pt=18.0,
                color="#0B1F3A",
            ),
            NativeTextBlock(
                text="场景交付：研发提效 · 运营分析",
                rect=NativeRect(0.55, 0.69, 0.38, 0.11),
                font_size_pt=18.0,
                color="#0B1F3A",
            ),
            NativeTextBlock(
                text="结论：统一编排 + 数据闭环，规模化交付可复现",
                rect=NativeRect(0.08, 0.875, 0.84, 0.06),
                font_size_pt=18.0,
                color="#FFFFFF",
                bold=True,
            ),
        ],
        charts=[
            NativeChart(
                kind="column",
                categories=["Q1", "Q2"],
                series=[NativeChartSeries(label="A", values=[1.0, 2.0])],
                title="演示图表",
                rect=NativeRect(0.76, 0.86, 0.18, 0.09),
                source_ref="rich-chart",
            )
        ],
        notes="证据：本地合成测试蓝图；口径：演示数据；缺口：图表本轮显式跳过。",
    )
    return NativeDeckBlueprint(title="Rich Deck", author="PPTForge Test", pages=[page])


def _geometry_page() -> NativePageBlueprint:
    return NativePageBlueprint(
        title="几何测试",
        subtitle="单位换算",
        background="#F4F6FA",
        shapes=[
            NativeShape(
                rect=NativeRect(0.10, 0.35, 0.30, 0.20),
                fill="#0B1F3A",
                line_color="#1F6FEB",
                line_width_pt=1.25,
            )
        ],
        lines=[NativeLine(x1=0.50, y1=0.40, x2=0.80, y2=0.60, color="#4B5563")],
        text_blocks=[
            NativeTextBlock(
                text="几何文本",
                rect=NativeRect(0.10, 0.60, 0.30, 0.10),
                font_size_pt=18.0,
                color="#1F2937",
            )
        ],
    )


def _to_inches_page(
    page: NativePageBlueprint, width_in: float, height_in: float
) -> NativePageBlueprint:
    def rect(r: NativeRect) -> NativeRect:
        return NativeRect(
            x=r.x * width_in,
            y=r.y * height_in,
            w=r.w * width_in,
            h=r.h * height_in,
        )

    def conv_text(block: NativeTextBlock) -> NativeTextBlock:
        return NativeTextBlock(
            text=block.text,
            rect=rect(block.rect),
            source_ref=block.source_ref,
            font_size_pt=block.font_size_pt,
            color=block.color,
            bold=block.bold,
            align=block.align,
            valign=block.valign,
            line_spacing=block.line_spacing,
        )

    def conv_shape(shape: NativeShape) -> NativeShape:
        return NativeShape(
            rect=rect(shape.rect),
            kind=shape.kind,
            source_ref=shape.source_ref,
            fill=shape.fill,
            fill_alpha=shape.fill_alpha,
            gradient=list(shape.gradient),
            gradient_angle_deg=shape.gradient_angle_deg,
            line_color=shape.line_color,
            line_width_pt=shape.line_width_pt,
            dashed=shape.dashed,
            radius=shape.radius,
            shadow=shape.shadow,
            text=shape.text,
            text_color=shape.text_color,
            font_size_pt=shape.font_size_pt,
            bold=shape.bold,
            align=shape.align,
            valign=shape.valign,
        )

    return NativePageBlueprint(
        title=page.title,
        subtitle=page.subtitle,
        role=page.role,
        background=page.background,
        title_box=(
            rect(page.effective_title_box(width_in, height_in, "normalized"))
            if page.title is not None
            else None
        ),
        subtitle_box=(
            rect(page.effective_subtitle_box(width_in, height_in, "normalized"))
            if page.subtitle is not None
            else None
        ),
        title_color=page.title_color,
        subtitle_color=page.subtitle_color,
        title_size_pt=page.title_size_pt,
        subtitle_size_pt=page.subtitle_size_pt,
        text_blocks=[conv_text(block) for block in page.text_blocks],
        shapes=[conv_shape(shape) for shape in page.shapes],
        lines=[
            NativeLine(
                x1=line.x1 * width_in,
                y1=line.y1 * height_in,
                x2=line.x2 * width_in,
                y2=line.y2 * height_in,
                source_ref=line.source_ref,
                color=line.color,
                width_pt=line.width_pt,
                dashed=line.dashed,
            )
            for line in page.lines
        ],
        tables=[
            NativeTable(
                rect=rect(table.rect),
                headers=list(table.headers),
                rows=[list(row) for row in table.rows],
                source_ref=table.source_ref,
                col_ratios=table.col_ratios,
                header_fill=table.header_fill,
                stripe_fill=table.stripe_fill,
                font_size_pt=table.font_size_pt,
                header_size_pt=table.header_size_pt,
            )
            for table in page.tables
        ],
        images=[],
        charts=[],
        notes=page.notes,
    )


def _scan_slide_xml_runs(pptx_path: Path) -> list[tuple[str, ET.Element]]:
    entries: list[tuple[str, ET.Element]] = []
    with zipfile.ZipFile(pptx_path) as archive:
        for name in sorted(archive.namelist()):
            if not name.endswith(".xml"):
                continue
            if not (
                name.startswith("ppt/slides/slide")
                or name.startswith("ppt/notesSlides/notesSlide")
            ):
                continue
            root = ET.fromstring(archive.read(name))
            for run in root.iter(f"{{{A_NS}}}r"):
                entries.append((name, run))
    return entries


def _xml_contains(pptx_path: Path, needle: str) -> bool:
    with zipfile.ZipFile(pptx_path) as archive:
        for name in archive.namelist():
            if not (name.endswith(".xml") or name.endswith(".rels")):
                continue
            if needle in archive.read(name).decode("utf-8", "ignore"):
                return True
    return False


# ---------------------------------------------------------------------------
# Contract / vendor audit
# ---------------------------------------------------------------------------


def test_adapter_contract_capabilities_licenses_and_preflight() -> None:
    adapter = SlideForgeNativeAdapter()
    assert isinstance(adapter, Adapter)
    caps = adapter.capabilities
    assert caps.name == ADAPTER_NAME == "slideforge_native"
    assert caps.version == ADAPTER_VERSION
    assert DesignInputKind.NATIVE_BLUEPRINT in caps.accepts
    assert caps.native_editability == NativeEditability.NATIVE
    assert caps.offline is True
    assert caps.requires_network_by_default is False
    assert caps.requires_node is False
    assert caps.requires_browser is False
    assert caps.requires_soffice is False
    assert caps.requires_docker is False
    assert caps.supports_html_blueprint is False
    assert caps.supports_pptx_template is False
    assert "table" in caps.supported_elements
    assert "chart" in caps.unsupported_elements

    assert len(adapter.licenses) == 1
    license_info = adapter.licenses[0]
    assert license_info.spdx == LICENSE_SPDX == "MIT"
    assert license_info.pinned_commit == SOURCE_COMMIT
    assert SOURCE_COMMIT == "ba6f64ab293ec60b4e069e684168a4e3c804ec63"
    assert license_info.source_url == SOURCE_URL
    assert license_info.redistribution_ok is True
    assert license_info.license_file is not None
    assert Path(license_info.license_file).is_file()
    assert license_info.notice_file is not None
    assert Path(license_info.notice_file).is_file()

    names = {dep.name for dep in adapter.dependencies}
    assert {"python-pptx", "Pillow"}.issubset(names)
    assert not any(
        forbidden in name.lower()
        for name in names
        for forbidden in ("numpy", "fitz", "pymupdf", "requests", "dotenv")
    )

    preflight = adapter.preflight()
    assert preflight == SlideForgeNativeAdapter.preflight()
    assert preflight["ok"] is True
    assert preflight["problems"] == []
    assert preflight["engine_license"] == "MIT"
    assert preflight["source_commit"] == SOURCE_COMMIT
    assert preflight["offline"] is True
    assert preflight["network_required"] is False


def test_vendored_slideforge_provenance_and_dependency_audit() -> None:
    assert ENGINE_VERSION == SOURCE_COMMIT[:7]
    assert (VENDOR_DIR / "pptx_kit.py").is_file()
    assert (VENDOR_DIR / "LICENSE").is_file()
    assert (VENDOR_DIR / "NOTICE").is_file()
    forbidden_files = {
        "render_pptx.py",
        "generate_components.py",
        "extract_components.py",
        "generate_blueprint.py",
        "edit_blueprint.py",
    }
    present = {item.name for item in VENDOR_DIR.iterdir() if item.is_file()}
    assert present.isdisjoint(forbidden_files)

    license_text = (VENDOR_DIR / "LICENSE").read_text(encoding="utf-8")
    assert "MIT License" in license_text
    assert "SlideForge Contributors" in license_text
    notice_text = (VENDOR_DIR / "NOTICE").read_text(encoding="utf-8")
    assert SOURCE_COMMIT in notice_text
    assert "MIT" in notice_text
    assert "render_pptx.py" in notice_text
    assert "PyMuPDF" in notice_text

    source = (VENDOR_DIR / "pptx_kit.py").read_text(encoding="utf-8")
    assert SOURCE_COMMIT in source
    assert "fitz" not in source.lower()
    assert "numpy" not in source.lower()
    tree = ast.parse(source)
    imported: set[str] = set()
    for node in ast.walk(tree):
        if isinstance(node, ast.Import):
            imported.update(alias.name.split(".")[0] for alias in node.names)
        elif isinstance(node, ast.ImportFrom) and node.module:
            imported.add(node.module.split(".")[0])
    assert imported <= {"__future__", "collections", "io", "pathlib", "typing", "PIL", "pptx"}
    assert hasattr(pptx_kit, "create_deck")
    assert pptx_kit.DEFAULT_FONT == "Microsoft YaHei"


# ---------------------------------------------------------------------------
# Blueprint schema / geometry
# ---------------------------------------------------------------------------


def test_blueprint_json_roundtrip_and_defaults(tmp_path: Path) -> None:
    asset = _make_asset(tmp_path / "assets" / "panel.png")
    blueprint = _rich_blueprint(asset)
    assert blueprint.validate() == []
    payload = blueprint.to_dict()
    encoded = json.dumps(payload, ensure_ascii=False)
    decoded = NativeDeckBlueprint.from_json(encoded)
    assert decoded == blueprint
    assert decoded.to_json() == blueprint.to_json()
    assert decoded.to_dict() == payload
    saved = blueprint.save(tmp_path / "blueprint.json")
    assert NativeDeckBlueprint.load(saved) == blueprint

    page = NativePageBlueprint(title="默认框", subtitle="副标题")
    title_box = page.effective_title_box()
    subtitle_box = page.effective_subtitle_box()
    assert (title_box.x, title_box.y, title_box.w, title_box.h) == (0.05, 0.04, 0.90, 0.15)
    assert (subtitle_box.x, subtitle_box.y, subtitle_box.w, subtitle_box.h) == (
        0.05,
        0.20,
        0.90,
        0.08,
    )
    inch_title = page.effective_title_box(10.0, 7.5, "inches")
    assert inch_title.x == pytest.approx(0.5)
    assert inch_title.y == pytest.approx(0.3)
    assert inch_title.w == pytest.approx(9.0)
    assert inch_title.h == pytest.approx(1.125)


def test_blueprint_validation_catches_geometry_color_font_and_schema() -> None:
    def page(**overrides: object) -> NativePageBlueprint:
        base = {
            "title": "校验",
            "background": "#F4F6FA",
            "shapes": [NativeShape(rect=NativeRect(0.1, 0.3, 0.2, 0.2))],
        }
        base.update(overrides)
        return NativePageBlueprint(**base)  # type: ignore[arg-type]

    def problems(bp: NativeDeckBlueprint) -> list[str]:
        return bp.validate()

    assert any("越界" in item for item in problems(
        NativeDeckBlueprint(
            title="t",
            pages=[page(shapes=[NativeShape(rect=NativeRect(0.9, 0.1, 0.2, 0.1))])],
        )
    ))
    assert any("大于 0" in item for item in problems(
        NativeDeckBlueprint(
            title="t",
            pages=[page(shapes=[NativeShape(rect=NativeRect(0.1, 0.1, 0.0, 0.1))])],
        )
    ))
    assert any("有限数" in item for item in problems(
        NativeDeckBlueprint(
            title="t",
            pages=[page(shapes=[NativeShape(rect=NativeRect(math.nan, 0.1, 0.2, 0.1))])],
        )
    ))
    assert any("颜色" in item for item in problems(
        NativeDeckBlueprint(title="t", pages=[page(background="not-a-color")])
    ))
    assert any("投影级下限" in item for item in problems(
        NativeDeckBlueprint(
            title="t",
            pages=[
                page(
                    text_blocks=[
                        NativeTextBlock(
                            text="小字",
                            rect=NativeRect(0.1, 0.6, 0.3, 0.1),
                            font_size_pt=12.0,
                        )
                    ]
                )
            ],
        )
    ))
    assert any("未知形状" in item for item in problems(
        NativeDeckBlueprint(
            title="t",
            pages=[page(shapes=[NativeShape(rect=NativeRect(0.1, 0.3, 0.2, 0.2), kind="star")])],
        )
    ))
    assert any("source_ref 重复" in item for item in problems(
        NativeDeckBlueprint(
            title="t",
            pages=[
                page(
                    text_blocks=[
                        NativeTextBlock(
                            text="a", rect=NativeRect(0.1, 0.6, 0.2, 0.1), source_ref="dup"
                        ),
                        NativeTextBlock(
                            text="b", rect=NativeRect(0.4, 0.6, 0.2, 0.1), source_ref="dup"
                        ),
                    ]
                )
            ],
        )
    ))
    assert any("列数" in item for item in problems(
        NativeDeckBlueprint(
            title="t",
            pages=[
                page(
                    tables=[
                        NativeTable(
                            rect=NativeRect(0.1, 0.5, 0.6, 0.3),
                            headers=["A", "B"],
                            rows=[["only-one"]],
                        )
                    ]
                )
            ],
        )
    ))
    assert any("长度为 0" in item for item in problems(
        NativeDeckBlueprint(
            title="t",
            pages=[page(lines=[NativeLine(x1=0.2, y1=0.2, x2=0.2, y2=0.2)])],
        )
    ))
    assert any("不一致" in item for item in problems(
        NativeDeckBlueprint(
            title="t",
            pages=[
                page(
                    charts=[
                        NativeChart(
                            kind="column",
                            categories=["Q1", "Q2"],
                            series=[NativeChartSeries(label="A", values=[1.0])],
                        )
                    ]
                )
            ],
        )
    ))
    assert any("fill_alpha" in item for item in problems(
        NativeDeckBlueprint(
            title="t",
            pages=[
                page(
                    shapes=[
                        NativeShape(
                            rect=NativeRect(0.1, 0.3, 0.2, 0.2),
                            fill=None,
                            fill_alpha=50.0,
                        )
                    ]
                )
            ],
        )
    ))
    empty_deck = NativeDeckBlueprint(title="t", pages=[])
    assert any("至少需要一页" in item for item in empty_deck.validate())
    bad_dims = NativeDeckBlueprint(title="t", pages=[page()], width_in=0.5)
    assert any("超出安全范围" in item for item in bad_dims.validate())
    bad_units = NativeDeckBlueprint(title="t", pages=[page()], units="px")  # type: ignore[arg-type]
    assert any("units" in item for item in bad_units.validate())


def test_unknown_elements_and_malformed_dicts_raise_value_error(tmp_path: Path) -> None:
    base = {
        "title": "dict",
        "pages": [
            {
                "title": "p",
                "shapes": [{"rect": {"x": 0.1, "y": 0.3, "w": 0.2, "h": 0.2}}],
            }
        ],
    }
    with pytest.raises(ValueError, match="未知字段"):
        NativeDeckBlueprint.from_dict({**base, "surprise": 1})
    with pytest.raises(ValueError, match="未知字段"):
        NativeDeckBlueprint.from_dict(
            {
                "title": "dict",
                "pages": [{"title": "p", "videos": []}],
            }
        )
    unknown_shape = {
        "title": "dict",
        "pages": [
            {
                "title": "p",
                "shapes": [
                    {
                        "rect": {"x": 0.1, "y": 0.3, "w": 0.2, "h": 0.2},
                        "kind": "star",
                    }
                ],
            }
        ],
    }
    with pytest.raises(ValueError, match="未知形状"):
        NativeDeckBlueprint.from_dict(unknown_shape)
    with pytest.raises(ValueError, match="JSON 对象"):
        NativeDeckBlueprint.from_dict(["not", "a", "mapping"])
    with pytest.raises(ValueError, match="JSON 解析失败"):
        NativeDeckBlueprint.from_json("{not-json")
    with pytest.raises(ValueError, match="Blueprint 文件不存在"):
        NativeDeckBlueprint.load(tmp_path / "missing.json")
    with pytest.raises(ValueError, match="越界"):
        NativeDeckBlueprint.from_dict(
            {
                "title": "dict",
                "pages": [
                    {
                        "title": "p",
                        "shapes": [{"rect": {"x": 0.9, "y": 0.1, "w": 0.2, "h": 0.2}}],
                    }
                ],
            }
        )


def test_geometry_normalized_vs_inches_equivalent(tmp_path: Path) -> None:
    normalized_page = _geometry_page()
    bp_norm = NativeDeckBlueprint(
        title="Geo", pages=[normalized_page], width_in=10.0, height_in=7.5
    )
    assert bp_norm.validate() == []
    inch_page = _to_inches_page(normalized_page, 10.0, 7.5)
    bp_inch = NativeDeckBlueprint(
        title="Geo",
        pages=[inch_page],
        width_in=10.0,
        height_in=7.5,
        units="inches",
    )
    assert bp_inch.validate() == []
    assert bp_norm.rect_in_inches(normalized_page.shapes[0].rect) == pytest.approx(
        (1.0, 2.625, 3.0, 1.5)
    )
    assert bp_norm.point_in_inches(0.5, 0.4) == pytest.approx((5.0, 3.0))

    out_norm = build_from_blueprint(bp_norm, tmp_path / "norm")
    out_inch = build_from_blueprint(bp_inch, tmp_path / "inch")
    assert out_norm.success and out_inch.success
    assert len(out_norm.editable_map) == len(out_inch.editable_map) == 1
    elements_norm = out_norm.editable_map[0].elements
    elements_inch = out_inch.editable_map[0].elements
    assert [e.source_ref for e in elements_norm] == [e.source_ref for e in elements_inch]
    for left, right in zip(elements_norm, elements_inch, strict=True):
        assert left.kind == right.kind
        assert left.bbox_in is not None and right.bbox_in is not None
        assert left.bbox_in == pytest.approx(right.bbox_in, abs=2e-3)
    prs = Presentation(str(out_norm.pptx_path))
    assert prs.slide_width == Inches(10.0)
    assert prs.slide_height == Inches(7.5)


# ---------------------------------------------------------------------------
# Build output / fonts / styles / metrics / editable map
# ---------------------------------------------------------------------------


def test_rich_build_outputs_notes_shapes_and_metrics(tmp_path: Path) -> None:
    asset = _make_asset(tmp_path / "assets" / "panel.png")
    blueprint = _rich_blueprint(asset)
    out_dir = tmp_path / "out"
    output = build_from_blueprint(blueprint, out_dir)
    adapter = SlideForgeNativeAdapter()
    adapter.cleanup(
        AdapterInput(kind=DesignInputKind.NATIVE_BLUEPRINT, work_dir=tmp_path, blueprint=blueprint),
        output,
    )

    assert output.success is True
    assert output.pptx_path == out_dir / "deck.pptx"
    assert output.editable_map_path == out_dir / "editable_map.json"
    assert output.report_path == out_dir / "report.json"
    assert output.pptx_path.is_file()
    assert output.editable_map_path.is_file()
    assert output.report_path.is_file()
    leftovers = [p.name for p in tmp_path.iterdir() if ".stage-" in p.name]
    assert leftovers == []

    prs = Presentation(str(output.pptx_path))
    assert len(prs.slides) == 1
    slide = prs.slides[0]
    shapes = list(slide.shapes)
    names = {shape.name for shape in shapes}
    assert "p1.background" in names
    assert "p1.title" in names
    assert "p1.subtitle" in names
    assert "panel.heading" in names
    assert "panel.pill" in names
    assert "rich-image" in names
    assert "divider" in names
    assert slide.notes_slide.notes_text_frame.text == blueprint.pages[0].notes

    background = next(shape for shape in shapes if shape.name == "p1.background")
    assert background.left == 0 and background.top == 0
    assert background.width == prs.slide_width
    assert background.height == prs.slide_height
    assert str(background.fill.fore_color.rgb) == "F4F6FA"

    pill = next(shape for shape in shapes if shape.name == "panel.pill")
    assert pill.has_text_frame and pill.text_frame.text == "架构总览"

    gradient_shape = next(shape for shape in shapes if shape.name == "panel.accent")
    assert gradient_shape._element.spPr.find(qn("a:gradFill")) is not None
    alpha_shape = next(shape for shape in shapes if shape.name == "panel.alpha-dot")
    solid_fill = alpha_shape._element.spPr.find(qn("a:solidFill"))
    assert solid_fill is not None
    assert solid_fill.find(".//" + qn("a:alpha")) is not None

    picture = next(shape for shape in shapes if shape.name == "rich-image")
    assert picture.shape_type is not None
    assert "PICTURE" in str(picture.shape_type)
    assert picture._element.nvPicPr.cNvPr.get("descr") == "演示图片"

    report = output.report
    assert report is not None
    assert report.adapter == ADAPTER_NAME
    assert report.adapter_version == ADAPTER_VERSION
    assert report.engine == "SlideForge pptx_kit"
    assert report.engine_version == SOURCE_COMMIT[:7]
    assert report.engine_license == "MIT"
    assert report.engine_source_commit == SOURCE_COMMIT
    assert report.slide_count == 1
    assert report.native_object_count + report.picture_count == report.total_object_count
    assert report.native_object_ratio == pytest.approx(
        report.native_object_count / report.total_object_count
    )
    assert report.native_object_ratio > 0.80
    assert report.editable_text_ratio == 1.0
    assert report.fonts_compliant is True
    assert report.fonts_missing_ea_cs == 0
    assert report.font_runs > 0
    assert report.editable_text_chars > 0
    assert report.table_count == 0
    assert report.picture_count == 1
    assert report.picture_area_ratio > 0.0
    assert report.media_count >= 1
    assert report.notes_page_count == 1
    assert report.notes_chars == len(blueprint.pages[0].notes.strip())
    assert report.theme_style_refs == 0
    assert report.external_relationships == 0
    assert report.fallback_used is None
    assert report.error is None
    assert report.output_path == str(output.pptx_path)
    digest = hashlib.sha256(output.pptx_path.read_bytes()).hexdigest()
    assert report.output_sha256 == digest
    assert report.editable_map_path == str(output.editable_map_path)
    assert report.gate_results["static"]["ok"] is True
    assert report.gate_results["ooxml"]["ok"] is True
    assert report.gate_results["semantic"]["ok"] is True
    assert report.gate_results["semantic"]["skipped_count"] == 1

    assert len(report.skipped) == 1
    skipped = report.skipped[0]
    assert skipped["source_ref"] == "rich-chart"
    assert skipped["kind"] == "chart"
    assert skipped["slide_index"] == 1
    assert "pptx_kit" in skipped["reason"]
    assert len(report.warnings) == 1
    assert "rich-chart" in report.warnings[0]

    assert len(output.assets) == 1
    asset_record = output.assets[0]
    assert Path(asset_record.path) == asset.resolve()
    assert asset_record.sha256 == hashlib.sha256(asset.read_bytes()).hexdigest()
    assert asset_record.origin == "local"

    assert isinstance(output.editable_map[0], EditableMap)
    map_payload = json.loads(output.editable_map_path.read_text(encoding="utf-8"))
    assert map_payload["schema_version"] == 1
    assert map_payload["adapter"] == ADAPTER_NAME
    assert map_payload["slides"] == [item.to_dict() for item in output.editable_map]
    report_payload = json.loads(output.report_path.read_text(encoding="utf-8"))
    assert report_payload == report.to_dict()
    json.dumps(output.to_dict(), ensure_ascii=False)


def test_all_runs_use_microsoft_yahei_latin_ea_cs(tmp_path: Path) -> None:
    asset = _make_asset(tmp_path / "assets" / "panel.png")
    rich = _rich_blueprint(asset)
    out = build_from_blueprint(rich, tmp_path / "rich")

    table_page = NativePageBlueprint(
        role="content",
        title="指标对比",
        background="#F4F6FA",
        shapes=[
            NativeShape(
                rect=NativeRect(0.05, 0.32, 0.90, 0.55),
                kind="rounded_rect",
                fill="#FFFFFF",
                line_color="#1F6FEB",
            )
        ],
        tables=[
            NativeTable(
                rect=NativeRect(0.08, 0.35, 0.84, 0.45),
                headers=["指标", "现状", "目标"],
                rows=[["周期", "6 周", "3 周"], ["质量", "92%", "99%"]],
                col_ratios=[2.0, 1.0, 1.0],
                source_ref="tbl-main",
            )
        ],
        notes="表格备注",
    )
    table_out = build_from_blueprint(
        NativeDeckBlueprint(title="表格", pages=[table_page]), tmp_path / "table"
    )

    for pptx_path in (out.pptx_path, table_out.pptx_path):
        assert pptx_path is not None
        runs = _scan_slide_xml_runs(pptx_path)
        assert runs, "expected at least one text run"
        for part_name, run in runs:
            rpr = run.find(f"{{{A_NS}}}rPr")
            assert rpr is not None, f"missing rPr in {part_name}"
            for tag in ("latin", "ea", "cs"):
                element = rpr.find(f"{{{A_NS}}}{tag}")
                assert element is not None, f"missing a:{tag} in {part_name}"
                assert element.get("typeface") == "Microsoft YaHei"
        report = (
            out.report if pptx_path == out.pptx_path else table_out.report
        )
        assert report is not None
        assert report.fonts_compliant is True
        assert report.fonts_missing_ea_cs == 0
        assert report.font_runs > 0
        assert report.theme_style_refs == 0

    prs = Presentation(str(table_out.pptx_path))
    table_shape = next(shape for shape in prs.slides[0].shapes if shape.has_table)
    for row in table_shape.table.rows:
        for cell in row.cells:
            for paragraph in cell.text_frame.paragraphs:
                for run in paragraph.runs:
                    assert run.font.name == "Microsoft YaHei"


def test_theme_style_zero_and_xml_clean(tmp_path: Path) -> None:
    asset = _make_asset(tmp_path / "assets" / "panel.png")
    out = build_from_blueprint(_rich_blueprint(asset), tmp_path / "out")
    prs = Presentation(str(out.pptx_path))
    for slide in prs.slides:
        for shape in slide.shapes:
            assert shape._element.findall(qn("p:style")) == []
    assert not _xml_contains(out.pptx_path, "<p:style")
    assert out.report is not None
    assert out.report.theme_style_refs == 0
    assert out.report.external_relationships == 0


def test_editable_map_covers_elements_and_detects_skips(tmp_path: Path) -> None:
    asset = _make_asset(tmp_path / "assets" / "panel.png")
    blueprint = _rich_blueprint(asset)
    output = build_from_blueprint(blueprint, tmp_path / "out")
    elements = output.editable_map[0].elements
    by_ref = {element.source_ref: element for element in elements}
    page = blueprint.pages[0]

    expected_refs = {
        "p1.background",
        "p1.title",
        "p1.subtitle",
        "p1.shape[0]",
        "p1.shape[1]",
        "p1.shape[2]",
        "p1.shape[3]",
        "p1.shape[4]",
        "panel.pill",
        "panel.accent",
        "panel.alpha-dot",
        "panel.circle",
        "divider",
        "rich-image",
        "panel.heading",
        "p1.text[1]",
        "p1.text[2]",
        "p1.text[3]",
        "p1.text[4]",
        "p1.text[5]",
        "rich-chart",
    }
    assert set(by_ref) == expected_refs
    assert len(elements) == len(expected_refs)
    assert by_ref["rich-image"].native_editable is False
    assert by_ref["rich-image"].kind == "image"
    assert by_ref["rich-image"].text_chars == 0
    assert by_ref["rich-chart"].native_editable is False
    assert by_ref["rich-chart"].kind == "chart"
    assert by_ref["rich-chart"].shape_name == ""
    assert by_ref["rich-chart"].shape_type == "skipped"
    assert "skipped" in by_ref["rich-chart"].note
    assert by_ref["rich-chart"].source_ref in {
        entry["source_ref"] for entry in output.report.skipped  # type: ignore[union-attr]
    }
    for ref, element in by_ref.items():
        if ref in ("rich-image", "rich-chart"):
            continue
        assert element.native_editable is True
        assert element.shape_name == ref
        assert element.bbox_in is not None
        assert element.text_chars >= 0
    assert by_ref["panel.heading"].text_chars == len("统一 Agent 编排层")
    assert by_ref["panel.heading"].kind == "text"
    assert by_ref["panel.pill"].kind == "shape"
    assert by_ref["panel.pill"].text_chars == len("架构总览")
    assert by_ref["divider"].kind == "line"
    map_text_chars = sum(element.text_chars for element in elements)
    assert map_text_chars == output.report.editable_text_chars  # type: ignore[union-attr]
    assert 0.0 < output.editable_map[0].native_ratio < 1.0

    prs = Presentation(str(output.pptx_path))
    shape_names = {shape.name for shape in prs.slides[0].shapes}
    for element in by_ref.values():
        if element.shape_type == "skipped":
            continue
        assert element.shape_name in shape_names
    assert page.charts[0].source_ref == "rich-chart"


def test_preview_render_and_static_ooxml_gates(tmp_path: Path) -> None:
    asset = _make_asset(tmp_path / "assets" / "panel.png")
    output = build_from_blueprint(_rich_blueprint(asset), tmp_path / "out")
    assert output.pptx_path is not None
    prs = Presentation(str(output.pptx_path))
    static_report = run_gates(prs)
    assert static_report.ok, static_report.issues
    ooxml_report = validate_pptx_package(output.pptx_path)
    assert ooxml_report.ok, ooxml_report.issues
    assert output.report is not None
    assert output.report.gate_results["static"]["ok"] is True
    assert output.report.gate_results["ooxml"]["ok"] is True

    preview_dir = tmp_path / "preview"
    if shutil.which("soffice") and shutil.which("pdftoppm"):
        pngs = preview_pptx(output.pptx_path, preview_dir, dpi=110)
        assert len(pngs) == 1
        assert pngs[0].is_file()
        with Image.open(pngs[0]) as rendered:
            assert rendered.width > 0 and rendered.height > 0
        visual = run_visual_gates(pngs, roles=[_rich_blueprint(asset).pages[0].role])
        assert visual.ok, visual.issues
        page_visual = visual.pages[0]
        assert page_visual.ink_ratio >= 0.15
        assert page_visual.max_empty_ratio <= 0.28
    else:
        with pytest.raises(PreviewUnavailableError) as exc_info:
            preview_pptx(output.pptx_path, preview_dir, dpi=110)
        message = str(exc_info.value)
        assert "LibreOffice/soffice" in message or "pdftoppm" in message


def test_build_is_deterministic_and_accepts_dict_and_json(tmp_path: Path) -> None:
    asset = _make_asset(tmp_path / "assets" / "panel.png")
    blueprint = _rich_blueprint(asset)
    first = build_from_blueprint(blueprint, tmp_path / "first")
    second = build_from_blueprint(blueprint, tmp_path / "second")
    third = build_from_blueprint(blueprint.to_dict(), tmp_path / "third")
    json_path = blueprint.save(tmp_path / "blueprint.json")
    fourth = build_from_blueprint(json_path, tmp_path / "fourth")

    for other in (second, third, fourth):
        assert first.pptx_path is not None and other.pptx_path is not None
        assert first.pptx_path.read_bytes() == other.pptx_path.read_bytes()
        assert first.editable_map_path is not None and other.editable_map_path is not None
        assert first.editable_map_path.read_text(encoding="utf-8") == (
            other.editable_map_path.read_text(encoding="utf-8")
        )
        assert first.report is not None and other.report is not None
        assert first.report.output_sha256 == other.report.output_sha256
    assert blueprint.to_json() == blueprint.to_json()


def test_build_makes_no_network_calls(tmp_path: Path, monkeypatch: pytest.MonkeyPatch) -> None:
    def blocked_connect(*_args: object, **_kwargs: object) -> None:
        raise AssertionError("network access is forbidden in native adapter")

    monkeypatch.setattr(socket.socket, "connect", blocked_connect)
    asset = _make_asset(tmp_path / "assets" / "panel.png")
    output = build_from_blueprint(_rich_blueprint(asset), tmp_path / "out")
    assert output.success is True


# ---------------------------------------------------------------------------
# Tables / images / charts
# ---------------------------------------------------------------------------


def test_table_is_native_editable_and_image_fits(tmp_path: Path) -> None:
    asset = _make_asset(tmp_path / "assets" / "wide.png", size=(400, 100))
    page = NativePageBlueprint(
        role="content",
        title="指标对比",
        background="#F4F6FA",
        shapes=[
            NativeShape(
                rect=NativeRect(0.05, 0.32, 0.90, 0.55),
                kind="rounded_rect",
                fill="#FFFFFF",
                line_color="#1F6FEB",
            )
        ],
        tables=[
            NativeTable(
                rect=NativeRect(0.08, 0.35, 0.84, 0.45),
                headers=["指标", "现状", "目标"],
                rows=[["周期", "6 周", "3 周"], ["成本", "100%", "72%"]],
                col_ratios=[2.0, 1.0, 1.0],
                source_ref="tbl-main",
            )
        ],
        images=[
            NativeImage(
                path=str(asset),
                rect=NativeRect(0.08, 0.84, 0.26, 0.10),
                fit="contain",
                source_ref="img-contain",
                alt="contain alt",
            ),
            NativeImage(
                path=str(asset),
                rect=NativeRect(0.38, 0.84, 0.26, 0.10),
                fit="stretch",
                source_ref="img-stretch",
            ),
            NativeImage(
                path=str(asset),
                rect=NativeRect(0.68, 0.84, 0.14, 0.10),
                fit="cover",
                source_ref="img-cover",
            ),
        ],
        notes="表格与图片备注",
    )
    output = build_from_blueprint(
        NativeDeckBlueprint(title="表格与图片", pages=[page]), tmp_path / "out"
    )
    assert output.success is True
    assert output.report is not None
    report = output.report
    assert report.table_count == 1
    assert report.picture_count == 3
    assert report.media_count >= 2
    assert report.native_object_count + report.picture_count == report.total_object_count
    assert report.picture_area_ratio > 0
    assert report.editable_text_chars == sum(
        len(cell) for row in page.tables[0].rows for cell in row
    ) + sum(len(header) for header in page.tables[0].headers) + len("指标对比")

    by_ref = {element.source_ref: element for element in output.editable_map[0].elements}
    table_element = by_ref["tbl-main"]
    assert table_element.kind == "table"
    assert table_element.native_editable is True
    assert table_element.text_chars == sum(
        len(cell) for row in page.tables[0].rows for cell in row
    ) + sum(len(header) for header in page.tables[0].headers)
    assert table_element.shape_name == "tbl-main"

    prs = Presentation(str(output.pptx_path))
    table_shape = next(shape for shape in prs.slides[0].shapes if shape.has_table)
    assert str(table_shape.shape_type) == "TABLE (19)"
    assert table_shape.name == "tbl-main"
    assert [[cell.text for cell in row.cells] for row in table_shape.table.rows] == [
        ["指标", "现状", "目标"],
        ["周期", "6 周", "3 周"],
        ["成本", "100%", "72%"],
    ]

    for ref in ("img-contain", "img-stretch", "img-cover"):
        assert by_ref[ref].kind == "image"
        assert by_ref[ref].native_editable is False

    contain = by_ref["img-contain"].bbox_in
    stretch = by_ref["img-stretch"].bbox_in
    cover = by_ref["img-cover"].bbox_in
    assert contain is not None and stretch is not None and cover is not None
    contain_rect = (0.08 * 13.333, 0.84 * 7.5, 0.26 * 13.333, 0.10 * 7.5)
    stretch_rect = (0.38 * 13.333, 0.84 * 7.5, 0.26 * 13.333, 0.10 * 7.5)
    cover_rect = (0.68 * 13.333, 0.84 * 7.5, 0.14 * 13.333, 0.10 * 7.5)
    assert contain[0] == pytest.approx(
        contain_rect[0] + (contain_rect[2] - contain[2]) / 2.0, abs=2e-3
    )
    assert contain[2] / contain[3] == pytest.approx(4.0, rel=0.02)
    assert contain[2] <= contain_rect[2] + 2e-3
    assert contain[3] <= contain_rect[3] + 2e-3
    assert stretch == pytest.approx(stretch_rect, abs=2e-3)
    assert cover == pytest.approx(cover_rect, abs=2e-3)

    mapped_pictures = {
        shape.name: shape
        for shape in prs.slides[0].shapes
        if "PICTURE" in str(shape.shape_type)
    }
    assert set(mapped_pictures) == {"img-contain", "img-stretch", "img-cover"}
    assert mapped_pictures["img-contain"]._element.nvPicPr.cNvPr.get("descr") == "contain alt"
    picture_area = sum(
        (shape.width or 0) * (shape.height or 0) for shape in mapped_pictures.values()
    )
    slide_area = (prs.slide_width or 0) * (prs.slide_height or 0)
    assert report.picture_area_ratio == pytest.approx(picture_area / slide_area, abs=1e-4)
    assert len(output.assets) == 1
    assert output.assets[0].sha256 == hashlib.sha256(asset.read_bytes()).hexdigest()


def test_chart_is_skipped_with_report_warning_and_map_entry(tmp_path: Path) -> None:
    page = NativePageBlueprint(
        role="content",
        title="图表页",
        background="#F4F6FA",
        shapes=[
            NativeShape(
                rect=NativeRect(0.05, 0.35, 0.90, 0.40),
                kind="rounded_rect",
                fill="#DCE6F5",
            )
        ],
        text_blocks=[
            NativeTextBlock(
                text="图表暂以跳过记录，不静默丢弃。",
                rect=NativeRect(0.08, 0.42, 0.84, 0.12),
                font_size_pt=20.0,
                color="#0B1F3A",
            )
        ],
        charts=[
            NativeChart(
                kind="column",
                categories=["Q1", "Q2"],
                series=[NativeChartSeries(label="收入", values=[1.0, 2.0])],
                rect=NativeRect(0.10, 0.60, 0.80, 0.25),
                source_ref="chart-skip",
            )
        ],
        notes="图表缺口已记录在备注。",
    )
    output = build_from_blueprint(
        NativeDeckBlueprint(title="图表", pages=[page]), tmp_path / "out"
    )
    assert output.success is True
    assert output.report is not None
    report = output.report
    assert report.slide_count == 1
    assert len(report.skipped) == 1
    assert report.skipped[0]["source_ref"] == "chart-skip"
    assert report.skipped[0]["kind"] == "chart"
    assert report.skipped[0]["bbox_in"] == pytest.approx(
        [0.10 * 13.333, 0.60 * 7.5, 0.80 * 13.333, 0.25 * 7.5], abs=2e-3
    )
    assert any("chart-skip" in warning for warning in report.warnings)
    chart_entries = [
        element
        for element in output.editable_map[0].elements
        if element.source_ref == "chart-skip"
    ]
    assert len(chart_entries) == 1
    assert chart_entries[0].kind == "chart"
    assert chart_entries[0].native_editable is False
    assert chart_entries[0].shape_type == "skipped"
    assert "skipped" in chart_entries[0].note
    prs = Presentation(str(output.pptx_path))
    assert not any(getattr(shape, "has_chart", False) for shape in prs.slides[0].shapes)
    assert report.gate_results["semantic"]["skipped_count"] == 1


# ---------------------------------------------------------------------------
# Failure semantics / atomic output / convert API
# ---------------------------------------------------------------------------


def test_missing_and_corrupt_images_raise_value_error_without_residue(tmp_path: Path) -> None:
    page = NativePageBlueprint(
        role="content",
        title="缺图",
        background="#F4F6FA",
        text_blocks=[
            NativeTextBlock(
                text="需要本地图片",
                rect=NativeRect(0.1, 0.4, 0.6, 0.1),
                font_size_pt=18.0,
                color="#1F2937",
            )
        ],
        images=[
            NativeImage(
                path="missing.png", rect=NativeRect(0.1, 0.6, 0.2, 0.2), source_ref="missing"
            )
        ],
    )
    blueprint = NativeDeckBlueprint(title="缺图", pages=[page])
    out_dir = tmp_path / "missing_out"
    with pytest.raises(ValueError, match="图片文件不存在"):
        build_from_blueprint(blueprint, out_dir, base_dir=tmp_path)
    assert not out_dir.exists()
    assert [p for p in tmp_path.iterdir() if ".stage-" in p.name] == []

    corrupt = tmp_path / "corrupt.png"
    corrupt.write_bytes(b"not an image")
    page_corrupt = NativePageBlueprint(
        role="content",
        title="坏图",
        background="#F4F6FA",
        text_blocks=[
            NativeTextBlock(
                text="坏图片",
                rect=NativeRect(0.1, 0.4, 0.6, 0.1),
                font_size_pt=18.0,
                color="#1F2937",
            )
        ],
        images=[
            NativeImage(
                path=str(corrupt),
                rect=NativeRect(0.1, 0.6, 0.2, 0.2),
                source_ref="corrupt",
            )
        ],
    )
    out_corrupt = tmp_path / "corrupt_out"
    with pytest.raises(ValueError, match="图片无法读取"):
        build_from_blueprint(
            NativeDeckBlueprint(title="坏图", pages=[page_corrupt]), out_corrupt
        )
    assert not out_corrupt.exists()
    assert [p for p in tmp_path.iterdir() if ".stage-" in p.name] == []


def test_invalid_blueprint_and_unknown_shape_leave_no_artifacts(tmp_path: Path) -> None:
    bad_geometry = NativeDeckBlueprint(
        title="bad",
        pages=[
            NativePageBlueprint(
                shapes=[NativeShape(rect=NativeRect(0.95, 0.1, 0.2, 0.2))]
            )
        ],
    )
    out1 = tmp_path / "bad_geometry"
    with pytest.raises(ValueError, match="越界"):
        build_from_blueprint(bad_geometry, out1)
    assert not out1.exists()

    unknown_shape = NativeDeckBlueprint(
        title="bad",
        pages=[
            NativePageBlueprint(
                shapes=[NativeShape(rect=NativeRect(0.1, 0.1, 0.2, 0.2), kind="star")]
            )
        ],
    )
    out2 = tmp_path / "unknown_shape"
    with pytest.raises(ValueError, match="未知形状"):
        build_from_blueprint(unknown_shape, out2)
    assert not out2.exists()

    out3 = tmp_path / "missing_blueprint"
    with pytest.raises(ValueError, match="Blueprint 文件不存在"):
        build_from_blueprint(tmp_path / "nope.json", out3)
    assert not out3.exists()


def test_existing_output_is_never_overwritten(tmp_path: Path) -> None:
    asset = _make_asset(tmp_path / "assets" / "panel.png")
    blueprint = _rich_blueprint(asset)
    existing_dir = tmp_path / "existing_dir"
    existing_dir.mkdir()
    marker = existing_dir / "keep.txt"
    marker.write_text("keep", encoding="utf-8")
    with pytest.raises(ValueError, match="已存在"):
        build_from_blueprint(blueprint, existing_dir)
    assert marker.read_text(encoding="utf-8") == "keep"
    assert sorted(p.name for p in existing_dir.iterdir()) == ["keep.txt"]

    existing_file = tmp_path / "existing_file"
    existing_file.write_text("file", encoding="utf-8")
    with pytest.raises(ValueError, match="已存在"):
        build_from_blueprint(blueprint, existing_file)
    assert existing_file.read_text(encoding="utf-8") == "file"

    existing_empty = tmp_path / "existing_empty"
    existing_empty.mkdir()
    with pytest.raises(ValueError, match="已存在"):
        build_from_blueprint(blueprint, existing_empty)
    assert list(existing_empty.iterdir()) == []
    assert [p for p in tmp_path.iterdir() if ".stage-" in p.name] == []


def test_mid_build_failure_cleans_stage_and_created_parents(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    def boom(*_args: object, **_kwargs: object) -> None:
        raise RuntimeError("synthetic render failure")

    monkeypatch.setattr(slideforge_native, "_render_deck", boom)
    out_dir = tmp_path / "nested" / "deeper" / "out"
    with pytest.raises(RuntimeError, match="synthetic render failure"):
        build_from_blueprint(
            NativeDeckBlueprint(
                title="cap",
                pages=[
                    NativePageBlueprint(
                        background="#F4F6FA",
                    )
                ],
            ),
            out_dir,
        )
    assert not out_dir.exists()
    assert not (tmp_path / "nested").exists()
    assert [p for p in tmp_path.iterdir() if ".stage-" in p.name] == []


def test_quality_gate_failure_blocks_and_cleans_stage(tmp_path: Path) -> None:
    page = NativePageBlueprint(
        background="#F4F6FA",
        text_blocks=[
            NativeTextBlock(
                text="第一块文本",
                rect=NativeRect(0.10, 0.30, 0.30, 0.20),
                font_size_pt=18.0,
                color="#1F2937",
            ),
            NativeTextBlock(
                text="第二块文本",
                rect=NativeRect(0.15, 0.32, 0.30, 0.20),
                font_size_pt=18.0,
                color="#1F2937",
            ),
        ],
    )
    out_dir = tmp_path / "gate_fail"
    with pytest.raises(AdapterQualityError, match="质量门") as exc_info:
        build_from_blueprint(
            NativeDeckBlueprint(title="重叠", pages=[page]), out_dir
        )
    assert any("重叠" in issue for issue in exc_info.value.issues)
    assert not out_dir.exists()
    assert [p for p in tmp_path.iterdir() if ".stage-" in p.name] == []


def test_convert_api_atomic_outputs_and_errors(tmp_path: Path) -> None:
    asset = _make_asset(tmp_path / "assets" / "panel.png")
    blueprint = _rich_blueprint(asset)
    adapter = SlideForgeNativeAdapter()

    work = tmp_path / "work"
    work.mkdir()
    request = AdapterInput(
        kind=DesignInputKind.NATIVE_BLUEPRINT,
        work_dir=work,
        blueprint=blueprint,
        options={"base_dir": str(tmp_path)},
    )
    encoded_request = json.dumps(request.to_dict(), ensure_ascii=False)
    assert "native_blueprint" in encoded_request
    output = adapter.convert(request)
    assert output.success is True
    assert output.pptx_path == work / "slideforge_native" / "deck.pptx"
    assert output.pptx_path.is_file()
    assert output.report is not None
    assert output.report.output_path == str(output.pptx_path)

    before = output.pptx_path.read_bytes()
    with pytest.raises(ValueError, match="已存在"):
        adapter.convert(request)
    assert output.pptx_path.read_bytes() == before

    explicit = tmp_path / "explicit"
    request_explicit = AdapterInput(
        kind=DesignInputKind.NATIVE_BLUEPRINT,
        work_dir=work,
        blueprint=blueprint,
        options={"base_dir": str(tmp_path)},
        output_dir=explicit,
    )
    output_explicit = adapter.convert(request_explicit)
    assert output_explicit.pptx_path == explicit / "deck.pptx"
    assert output_explicit.pptx_path.is_file()

    fresh_work = tmp_path / "fresh_work"
    request_fresh = AdapterInput(
        kind=DesignInputKind.NATIVE_BLUEPRINT,
        work_dir=fresh_work,
        blueprint=blueprint.to_dict(),
        options={"base_dir": str(tmp_path)},
    )
    output_fresh = adapter.convert(request_fresh)
    assert output_fresh.pptx_path == fresh_work / "deck.pptx"
    assert output_fresh.pptx_path.is_file()

    compat_work = tmp_path / "compat_work"
    compat_request = AdapterInput(
        kind=DesignInputKind.CONTENT_IR,
        work_dir=compat_work,
        content_ir=blueprint.to_dict(),
        options={"base_dir": str(tmp_path)},
    )
    compat_output = adapter.convert(compat_request)
    assert compat_output.success is True
    assert compat_output.pptx_path == compat_work / "deck.pptx"

    with pytest.raises(AdapterInputError, match="native_blueprint"):
        adapter.convert(
            AdapterInput(
                kind=DesignInputKind.HTML_BLUEPRINT,
                work_dir=tmp_path,
                html="<html></html>",
            )
        )
    with pytest.raises(AdapterInputError, match="blueprint"):
        adapter.convert(
            AdapterInput(kind=DesignInputKind.NATIVE_BLUEPRINT, work_dir=tmp_path)
        )
    with pytest.raises(AdapterInputError):
        adapter.convert("not-a-request")  # type: ignore[arg-type]

    adapter.cleanup(request, output)
    assert output.pptx_path.is_file()
    assert output.report_path is not None and output.report_path.is_file()

    invalid_output = tmp_path / "bad_output_name"
    invalid_output.mkdir()
    with pytest.raises(AdapterOutputError, match="已存在"):
        build_from_blueprint(blueprint, invalid_output)
