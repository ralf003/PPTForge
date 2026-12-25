"""骨架库回归测试：每个骨架生成的页面必须通过全部质量门。"""

from __future__ import annotations

import pytest
from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE

from pptforge.engine.renderer import render_deck
from pptforge.engine.skeletons import skeleton_keys
from pptforge.gates.checks import run_gates
from pptforge.models import (
    MAX_TABLE_ROWS,
    SKELETONS,
    ChartSeries,
    ChartSpec,
    Deck,
    Item,
    Page,
)

TRACK_PAGE = Page(
    role="content",
    skeleton="track",
    title="规模化的瓶颈是长程轨迹与治理，不是模型能力",
    items=[
        Item(name="轨迹拉长", desc="单任务步数跨数量级", value="90% → 12%"),
        Item(name="偏差累积", desc="跳步·误引·livelock"),
        Item(name="成本失控", desc="上下文反复重放", value="180万→6万"),
    ],
    claim="治理必须内建在运行时，而不是事后补测。",
    note="完整主张留档在此。",
)

STAT_PAGE = Page(
    role="content",
    skeleton="stat",
    title="三个量化指标界定了问题边界",
    items=[
        Item(name="长程任务成功率", desc="超过 40 步后", value="12%"),
        Item(name="单任务 token", desc="未压缩轨迹", value="180万"),
        Item(name="压缩后 token", desc="加治理后", value="6万"),
    ],
)

TOPO_PAGE = Page(
    role="content",
    skeleton="topology",
    title="四层分工：判断在上，约束在下",
    items=[
        Item(name="接入层", desc="指令解析 / 权限校验 / 人类闸口"),
        Item(name="编排层", desc="Director / Researcher / Designer"),
        Item(name="能力层", desc="检索 / 渲染 / 质量门 / 工具调用"),
        Item(name="底座层", desc="确定性引擎 / 布局计算 / OOXML 修复"),
    ],
)


TABLE_PAGE = Page(
    role="content",
    skeleton="table",
    title="表格骨架：关键指标对比",
    table=[
        ["指标", "改造前", "改造后"],
        ["长程成功率", "12%", "68%"],
        ["单任务 token", "180万", "6万"],
        ["人工介入率", "35%", "8%"],
    ],
    note="表格数据口径留档。",
)

CHART_PAGE = Page(
    role="content",
    skeleton="chart",
    title="图表骨架：趋势对比",
    chart=ChartSpec(
        kind="column",
        categories=["Q1", "Q2", "Q3", "Q4"],
        series=[
            ChartSeries(label="改造前", values=[12, 18, 22, 25]),
            ChartSeries(label="改造后", values=[20, 36, 52, 68]),
        ],
    ),
    note="图表数据与口径留档。",
)

FLOW_PAGE = Page(
    role="content",
    skeleton="flow",
    title="流程图骨架：从素材到交付的四步流水线",
    items=[
        Item(name="素材摄取", desc="解析章节、表格与图片"),
        Item(name="大纲规划", desc="冻结主张与证据映射"),
        Item(name="骨架渲染", desc="确定性引擎生成原生 PPTX"),
        Item(name="质量门验收", desc="静态、OOXML 与视觉门全绿"),
    ],
    claim="把每一步的判定变成可执行门禁，而不是事后补测。",
    note="流程步骤口径与来源留档。",
)

MATRIX_PAGE = Page(
    role="content",
    skeleton="matrix",
    title="矩阵骨架：四类交付风险对照",
    items=[
        Item(name="内容失真", desc="数字、引用或专有名词被静默改写"),
        Item(name="版式崩坏", desc="溢出、重叠与大片留白未被拦截"),
        Item(name="保真缺失", desc="装饰形状、表格与图片在重建中丢失"),
        Item(name="验证缺位", desc="只看结构不渲染，问题留到会上暴露"),
    ],
    claim="四类风险都必须由硬门在交付前拦截。",
    note="矩阵要点与判定口径留档。",
)

COVER_PAGE = Page(
    role="cover",
    skeleton="cover",
    title="2026 Q3 季度经营复盘（草稿版）",
    subtitle="汇报人：运营部 · 内部临时稿 · 请勿外传",
    items=[Item(name="2026-10-08")],
    note="封面元信息留档。",
)

SUMMARY_PAGE = Page(
    role="summary",
    skeleton="summary",
    title="结论（待补充）",
    items=[
        Item(name="整体达成收入目标，但交付与门店体验仍需专项改进。"),
    ],
    note="结论口径留档。",
)


def _deck(page: Page) -> Deck:
    return Deck(title="骨架测试", pages=[page])


def _build(page: Page, tmp_path, name: str) -> Presentation:
    out = render_deck(_deck(page), tmp_path / f"{name}.pptx")
    return Presentation(str(out))


@pytest.mark.parametrize(
    "page,name",
    [
        (TRACK_PAGE, "track"),
        (STAT_PAGE, "stat"),
        (TOPO_PAGE, "topology"),
        (TABLE_PAGE, "table"),
        (CHART_PAGE, "chart"),
        (FLOW_PAGE, "flow"),
        (MATRIX_PAGE, "matrix"),
        (COVER_PAGE, "cover"),
        (SUMMARY_PAGE, "summary"),
    ],
)
def test_each_skeleton_passes_gates(page: Page, name: str, tmp_path) -> None:
    prs = _build(page, tmp_path, name)
    report = run_gates(prs)
    assert report.ok, f"{name} 骨架未通过门禁：{report.issues}"


@pytest.mark.parametrize(
    "skeleton,count",
    [
        ("flow", 3),
        ("flow", 4),
        ("flow", 5),
        ("matrix", 4),
        ("matrix", 5),
        ("matrix", 6),
    ],
)
def test_flow_and_matrix_capacity_range_passes_gates(
    skeleton: str, count: int, tmp_path
) -> None:
    page = Page(
        role="content",
        skeleton=skeleton,
        title=f"{skeleton} 骨架容量 {count} 条",
        items=[
            Item(name=f"步骤{i + 1}", desc=f"第 {i + 1} 条说明文本")
            for i in range(count)
        ],
        claim="结论带与主体内容互不遮挡。",
        note="容量回归留档。",
    )
    assert page.validate() == []
    prs = _build(page, tmp_path, f"{skeleton}_{count}")
    report = run_gates(prs)
    assert report.ok, f"{skeleton}/{count} 未通过门禁：{report.issues}"


def test_registry_matches_model_contract() -> None:
    """模型层声明的骨架必须与引擎注册表一致，避免提示了却不支持。"""
    assert set(skeleton_keys()) == set(SKELETONS)


def test_unknown_skeleton_raises(tmp_path) -> None:
    bad = Page(role="content", skeleton="grid", title="不存在的骨架")
    with pytest.raises(ValueError, match="未知骨架"):
        render_deck(_deck(bad), tmp_path / "bad.pptx")


def test_no_skeleton_falls_back_to_content(tmp_path) -> None:
    """未指定骨架时仍走基础页型，保证向后兼容。"""
    page = Page(role="content", title="基础页型", items=[Item(name="要点", desc="说明")])
    prs = _build(page, tmp_path, "plain")
    assert len(prs.slides) == 1


def test_track_claim_band_is_rendered(tmp_path) -> None:
    """结论带必须落成整幅深色条，而非普通文字框。"""
    prs = _build(TRACK_PAGE, tmp_path, "track_band")
    slide = prs.slides[0]
    full_width_bands = [
        sh
        for sh in slide.shapes
        if sh.width > prs.slide_width * 0.95 and sh.height > 914400
    ]
    assert full_width_bands, "未找到整幅结论带"


# ---- 单 body 项自适应版式 ----


def _single_page(skeleton: str) -> Page:
    return Page(
        role="content",
        skeleton=skeleton,
        title="单条目判断句",
        subtitle="口径句只放判断",
        items=[Item(name="单条机制", desc="单条机制解释", value="12%")],
        claim="结论判断句。",
        note="留档备注",
    )


@pytest.mark.parametrize("skeleton", ["track", "stat", "topology"])
def test_single_item_adaptive_passes_gates(skeleton: str, tmp_path) -> None:
    prs = _build(_single_page(skeleton), tmp_path, f"single_{skeleton}")
    report = run_gates(prs)
    assert report.ok, f"{skeleton} 单条目未通过门禁：{report.issues}"


def test_track_single_hides_multi_node_labels(tmp_path) -> None:
    """单节点不渲染仅多元素才有意义的起点/终局标签。"""
    prs = _build(_single_page("track"), tmp_path, "single_track")
    texts = [
        sh.text_frame.text
        for sh in prs.slides[0].shapes
        if sh.has_text_frame
    ]
    assert not any("起点" in t or "终局" in t for t in texts)


def test_stat_single_item_without_value_passes_gates(tmp_path) -> None:
    """无量化值的 stat 单条目：不出大号占位符，过静态门。"""
    page = Page(
        role="content", skeleton="stat", title="单条目判断句",
        items=[Item(name="核心机制", desc=None, value=None)],
        claim="结论判断句。", note="留档备注",
    )
    prs = _build(page, tmp_path, "stat_no_value")
    report = run_gates(prs)
    assert report.ok, report.issues
    texts = [sh.text_frame.text for sh in prs.slides[0].shapes if sh.has_text_frame]
    assert not any(t.strip() == "—" for t in texts)


def test_topology_single_hides_layer_arrows(tmp_path) -> None:
    """单层级不渲染层间箭头。"""
    prs = _build(_single_page("topology"), tmp_path, "single_topo")

    def _is_arrow(sh) -> bool:
        try:
            return sh.auto_shape_type == MSO_SHAPE.DOWN_ARROW
        except ValueError:
            return False

    arrows = [sh for sh in prs.slides[0].shapes if _is_arrow(sh)]
    assert arrows == []


# ---- 容量硬门：超容量 / 空条目抛错，不静默截断或退化 ----


@pytest.mark.parametrize(
    "skeleton,cap",
    [
        ("track", 4),
        ("stat", 4),
        ("split", 4),
        ("topology", 5),
        ("flow", 5),
        ("matrix", 6),
    ],
)
def test_skeleton_rejects_over_capacity(skeleton: str, cap: int, tmp_path) -> None:
    items = [Item(name=f"要点{i}") for i in range(cap + 1)]
    page = Page(
        role="content", skeleton=skeleton, title="标题", items=items, note="备注"
    )
    with pytest.raises(ValueError, match="容量上限"):
        render_deck(_deck(page), tmp_path / "over.pptx")


@pytest.mark.parametrize(
    "skeleton", ["track", "stat", "topology", "split", "flow", "matrix"]
)
def test_skeleton_rejects_empty_items(skeleton: str, tmp_path) -> None:
    page = Page(
        role="content", skeleton=skeleton, title="标题", items=[], note="备注"
    )
    with pytest.raises(ValueError, match="至少需要一个条目"):
        render_deck(_deck(page), tmp_path / "empty.pptx")


@pytest.mark.parametrize(
    "skeleton,count",
    [("flow", 1), ("flow", 2), ("matrix", 1), ("matrix", 2), ("matrix", 3)],
)
def test_flow_and_matrix_reject_insufficient_items(
    skeleton: str, count: int, tmp_path
) -> None:
    items = [Item(name=f"要点{i}") for i in range(count)]
    page = Page(
        role="content", skeleton=skeleton, title="标题", items=items, note="备注"
    )
    assert any("条目不足" in problem for problem in page.validate())
    with pytest.raises(ValueError, match="条目不足"):
        render_deck(_deck(page), tmp_path / "under.pptx")


def test_table_row_cap_is_enforced(tmp_path) -> None:
    rows = [["列"] for _ in range(MAX_TABLE_ROWS + 1)]
    page = Page(role="content", skeleton="table", title="表格", table=rows, note="n")
    problems = page.validate()
    assert any("总行数上限" in problem for problem in problems)
    with pytest.raises(ValueError, match="总行数上限"):
        render_deck(_deck(page), tmp_path / "too_many_rows.pptx")
