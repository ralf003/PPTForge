"""声明式数据模型：Deck / Page / Item，可从 YAML 加载并校验。

agent 只描述意图（页型、标题、要点、备注），不写坐标；
坐标由确定性渲染引擎计算。
"""

from __future__ import annotations

import math
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any

import yaml

# 受支持的页型
ROLES = ("cover", "section", "content", "summary")

# 受支持的骨架（可复用确定性版式）；具体布局由 engine/skeletons 实现
SKELETONS = (
    "track",
    "stat",
    "topology",
    "hero",
    "split",
    "table",
    "chart",
    "flow",
    "matrix",
    "cover",
    "summary",
)

# 流程/矩阵骨架的条目数量契约：不足或超容量都显式报错，不静默降级/截断
FLOW_MIN_ITEMS = 3
FLOW_MAX_ITEMS = 5
MATRIX_MIN_ITEMS = 4
MATRIX_MAX_ITEMS = 6

# 表格骨架总行数/列数上限（含表头），避免投影可读性崩坏与版面挤压
MAX_TABLE_ROWS = 8
MAX_TABLE_COLS = 6
MAX_TABLE_CELL_CHARS = 48
MAX_CHART_CATEGORIES = 12
MAX_CHART_SERIES = 8
MAX_CHART_LABEL_CHARS = 40


@dataclass
class Item:
    """一条结构化要点：名称 + 描述 + 可选关键量化与短标。"""

    name: str
    desc: str | None = None
    value: str | None = None
    label: str | None = None


@dataclass
class ChartSeries:
    """图表系列：标签 + 数值。"""

    label: str
    values: list[float] = field(default_factory=list)


@dataclass
class ChartSpec:
    """原生图表声明：kind ∈ column/bar/line/pie。"""

    kind: str = "column"
    categories: list[str] = field(default_factory=list)
    series: list[ChartSeries] = field(default_factory=list)
    title: str | None = None


@dataclass
class Page:
    role: str
    title: str
    subtitle: str | None = None
    items: list[Item] = field(default_factory=list)
    note: str | None = None
    # 骨架：为空时按 role 走基础四页型
    skeleton: str | None = None
    # 结论句：track 等骨架用它渲染底部结论带
    claim: str | None = None
    # 配图：hero/split 骨架用本地图片填充图区
    image: str | None = None
    # 表格骨架：二维字符串表（首行建议为表头）
    table: list[list[str]] | None = None
    # 图表骨架：原生可编辑图表声明
    chart: ChartSpec | None = None

    def validate(self) -> list[str]:
        problems: list[str] = []
        if self.role not in ROLES:
            problems.append(f"未知页型 role={self.role!r}，可选 {ROLES}")
        if not self.title.strip():
            problems.append("页面标题不能为空")
        if self.skeleton is not None and self.skeleton not in SKELETONS:
            problems.append(
                f"未知骨架 skeleton={self.skeleton!r}，可选 {SKELETONS}"
            )
        if self.role == "content" and not self.items and self.skeleton is None:
            problems.append("content 页至少需要一个 item")
        if self.skeleton == "table":
            problems.extend(self._validate_table())
        if self.skeleton == "chart":
            problems.extend(self._validate_chart())
        if self.skeleton == "flow":
            problems.extend(
                self._validate_item_count("flow", FLOW_MIN_ITEMS, FLOW_MAX_ITEMS)
            )
        if self.skeleton == "matrix":
            problems.extend(
                self._validate_item_count("matrix", MATRIX_MIN_ITEMS, MATRIX_MAX_ITEMS)
            )
        return problems

    def _validate_item_count(
        self, skeleton: str, min_items: int, max_items: int
    ) -> list[str]:
        problems: list[str] = []
        count = len(self.items)
        if count == 0:
            problems.append(
                f"{skeleton} 骨架至少需要一个条目"
                f"（该骨架至少需要 {min_items} 个条目）"
            )
        elif count < min_items:
            problems.append(
                f"{skeleton} 骨架条目不足：至少需要 {min_items} 个条目，"
                f"收到 {count} 个"
            )
        if count > max_items:
            problems.append(
                f"{skeleton} 骨架容量上限 {max_items} 条，收到 {count} 条；"
                "超出条目不得静默截断"
            )
        return problems

    def _validate_table(self) -> list[str]:
        problems: list[str] = []
        if not self.table or len(self.table) < 2:
            problems.append("table 骨架需要至少两行表格数据（含表头）")
            return problems
        if len(self.table) > MAX_TABLE_ROWS:
            problems.append(
                f"table 骨架总行数上限 {MAX_TABLE_ROWS} 行（含表头），"
                f"收到 {len(self.table)} 行"
            )
        cols = len(self.table[0])
        if cols == 0:
            problems.append("table 至少需要一列")
        if cols > MAX_TABLE_COLS:
            problems.append(
                f"table 骨架列数上限 {MAX_TABLE_COLS} 列，收到 {cols} 列"
            )
        for i, row in enumerate(self.table):
            if len(row) != cols:
                problems.append(f"table 第{i}行列数 {len(row)} 与表头列数 {cols} 不一致")
            if any(not str(cell).strip() for cell in row):
                problems.append(f"table 第{i}行存在空单元格")
            for j, cell in enumerate(row):
                if len(str(cell).strip()) > MAX_TABLE_CELL_CHARS:
                    problems.append(
                        f"table 单元格({i},{j}) 超过 {MAX_TABLE_CELL_CHARS} 字上限，"
                        "易撑高行高破坏版面"
                    )
        return problems

    def _validate_chart(self) -> list[str]:
        problems: list[str] = []
        chart = self.chart
        if chart is None:
            return ["chart 骨架缺少 chart 声明"]
        if chart.kind not in ("column", "bar", "line", "pie"):
            problems.append(f"chart kind={chart.kind!r} 不受支持（column/bar/line/pie）")
        if not chart.categories:
            problems.append("chart 需要 categories")
        if len(chart.categories) > MAX_CHART_CATEGORIES:
            problems.append(
                f"chart categories 数量上限 {MAX_CHART_CATEGORIES} 个，"
                f"收到 {len(chart.categories)} 个"
            )
        for i, category in enumerate(chart.categories):
            text = str(category).strip()
            if not text:
                problems.append(f"chart categories[{i}] 不能为空")
            elif len(text) > MAX_CHART_LABEL_CHARS:
                problems.append(
                    f"chart categories[{i}] 超过 {MAX_CHART_LABEL_CHARS} 字上限"
                )
        if not chart.series:
            problems.append("chart 至少需要一个 series")
        if len(chart.series) > MAX_CHART_SERIES:
            problems.append(
                f"chart series 数量上限 {MAX_CHART_SERIES} 个，收到 {len(chart.series)} 个"
            )
        if chart.kind == "pie" and chart.series and len(chart.series) != 1:
            problems.append("chart kind='pie' 只支持单个 series（多系列会静默丢数据）")
        for i, series in enumerate(chart.series):
            if not series.label.strip():
                problems.append(f"chart series[{i}].label 不能为空")
            elif len(series.label.strip()) > MAX_CHART_LABEL_CHARS:
                problems.append(
                    f"chart series[{i}].label 超过 {MAX_CHART_LABEL_CHARS} 字上限"
                )
            if len(series.values) != len(chart.categories):
                problems.append(
                    f"chart series[{i}] 数值个数 {len(series.values)} 与 categories 数 "
                    f"{len(chart.categories)} 不一致"
                )
            if any(not math.isfinite(value) for value in series.values):
                problems.append(f"chart series[{i}] 数值必须为有限数（禁止 NaN/Inf）")
            if chart.kind == "pie" and any(value < 0 for value in series.values):
                problems.append(f"chart series[{i}] 饼图不接受负值")
        return problems


@dataclass
class Deck:
    title: str
    pages: list[Page] = field(default_factory=list)
    author: str | None = None

    def validate(self) -> list[str]:
        problems: list[str] = []
        if not self.title.strip():
            problems.append("Deck 标题不能为空")
        if not self.pages:
            problems.append("Deck 至少需要一页")
        for i, page in enumerate(self.pages, start=1):
            for p in page.validate():
                problems.append(f"第{i}页：{p}")
        return problems

    # ---- 构造 ----
    @classmethod
    def from_dict(cls, data: dict[str, Any]) -> Deck:
        pages: list[Page] = []
        for raw in data.get("pages", []):
            items = [
                Item(
                    name=str(it["name"]),
                    desc=it.get("desc"),
                    value=it.get("value"),
                    label=it.get("label"),
                )
                for it in raw.get("items", [])
            ]
            pages.append(
                Page(
                    role=raw.get("role", "content"),
                    title=str(raw["title"]),
                    subtitle=raw.get("subtitle"),
                    items=items,
                    note=raw.get("note"),
                    skeleton=raw.get("skeleton"),
                    claim=raw.get("claim"),
                    image=raw.get("image"),
                    table=_parse_table(raw.get("table")),
                    chart=_parse_chart(raw.get("chart")),
                )
            )
        return cls(
            title=str(data["title"]),
            pages=pages,
            author=data.get("author"),
        )

    @classmethod
    def from_yaml(cls, text: str) -> Deck:
        data = yaml.safe_load(text)
        if not isinstance(data, dict):
            raise ValueError("YAML 顶层必须是映射结构")
        return cls.from_dict(data)

    @classmethod
    def load(cls, path: str | Path) -> Deck:
        return cls.from_yaml(Path(path).read_text(encoding="utf-8"))


def _parse_table(raw: Any) -> list[list[str]] | None:
    if raw is None:
        return None
    if not isinstance(raw, list):
        raise ValueError("YAML table 必须是二维数组")
    rows: list[list[str]] = []
    for row in raw:
        if not isinstance(row, list):
            raise ValueError("YAML table 每一行必须是数组")
        rows.append([str(cell) for cell in row])
    return rows


def _parse_chart(raw: Any) -> ChartSpec | None:
    if raw is None:
        return None
    if not isinstance(raw, dict):
        raise ValueError("YAML chart 必须是映射")
    raw_series = raw.get("series", [])
    if not isinstance(raw_series, list):
        raise ValueError("YAML chart.series 必须是数组")
    series: list[ChartSeries] = []
    for entry in raw_series:
        if not isinstance(entry, dict):
            raise ValueError("YAML chart.series 每项必须是映射")
        values_raw = entry.get("values", [])
        if not isinstance(values_raw, list):
            raise ValueError("YAML chart.series.values 必须是数组")
        try:
            values = [float(v) for v in values_raw]
        except (TypeError, ValueError) as exc:
            raise ValueError("YAML chart.series.values 必须是数值") from exc
        series.append(ChartSeries(label=str(entry.get("label", "")), values=values))
    categories_raw = raw.get("categories", [])
    if not isinstance(categories_raw, list):
        raise ValueError("YAML chart.categories 必须是数组")
    return ChartSpec(
        kind=str(raw.get("kind", "column")),
        categories=[str(c) for c in categories_raw],
        series=series,
        title=None if raw.get("title") is None else str(raw.get("title")),
    )
